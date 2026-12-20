"""Lossless macro-safe Excel exporter for `.xlsm` templates.

Why surgical OOXML patching instead of `openpyxl.save()`?
`openpyxl.load_workbook(..., keep_vba=True).save(...)` rewrites the entire archive
and silently strips `<mc:AlternateContent><controls>` button bindings in `sheet1.xml`,
`xl/drawings/drawing1.xml`, `xl/ctrlProps/*` relationships in `sheet1.xml.rels`,
`xl/connections.xml`, `xl/queryTables/*`, `xl/printerSettings/*`, and `customXml/*` —
which breaks Excel VBA macros and Form Control buttons in templates like
`AP - Template.xlsm`.

This exporter instead:
1. Reads the original `.xlsm` zip archive as-is.
2. Resolves the target sheet XML path (`Basic Invoice`) and plain existing cell style
   indices from `xl/styles.xml` (`m/d/yyyy`, `0.00`, `General`).
3. Patches ONLY the target `<row>`/`<c>` elements inside `<sheetData>` (and updates
   `<dimension ref="..."/>`), respecting existing `<f>` formula cells.
4. Copies every single other zip member — including `xl/vbaProject.bin`, drawings,
   VML, ctrlProps, sheet rels, connections, queryTables, sharedStrings, styles,
   and `[Content_Types].xml` — byte-for-byte identical.

Never modifies or overwrites any source template on disk.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date, datetime
import io
from pathlib import Path
import re
from typing import Any, Optional
import xml.etree.ElementTree as ET
from xml.sax.saxutils import escape as xml_escape
import zipfile

from openpyxl.utils import column_index_from_string, get_column_letter

from mapping_config import (
    DATA_START_ROW,
    DEFAULT_TEMPLATE_PATH,
    FIELD_MAPPINGS,
    FieldMapping,
    TARGET_SHEET,
)

_SS_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"


@dataclass
class ExportReport:
    """Summary of cells written, warnings raised, and VBA preservation status."""

    rows_written: int = 0
    cells_written: list[str] = field(default_factory=list)
    formula_warnings: list[str] = field(default_factory=list)
    truncated_warnings: list[str] = field(default_factory=list)
    source_has_vba: bool = False
    output_has_vba: bool = False


def has_vba_project(xlsm_source: Path | bytes | io.BytesIO) -> bool:
    """Return True if the .xlsm zip archive contains xl/vbaProject.bin."""
    try:
        if isinstance(xlsm_source, Path):
            zf = zipfile.ZipFile(xlsm_source, "r")
        elif isinstance(xlsm_source, bytes):
            zf = zipfile.ZipFile(io.BytesIO(xlsm_source), "r")
        else:
            xlsm_source.seek(0)
            zf = zipfile.ZipFile(xlsm_source, "r")
        with zf:
            return "xl/vbaProject.bin" in zf.namelist()
    except zipfile.BadZipFile:
        return False


def _prepare_value(mapping: FieldMapping, value: Any, row_num: int, report: ExportReport) -> Any:
    """Ensure proper Python type and apply template max_length truncation with warning."""
    if value is None:
        return None
    if isinstance(value, str) and value.strip() == "":
        return None

    if mapping.data_type == "string":
        text = str(value).strip()
        if mapping.max_length is not None and len(text) > mapping.max_length:
            report.truncated_warnings.append(
                f"{mapping.cell_ref(row_num)} ({mapping.label}) truncated from {len(text)} to {mapping.max_length} chars."
            )
            text = text[: mapping.max_length]
        return text

    if mapping.data_type == "int":
        return int(value)

    if mapping.data_type == "float":
        num = float(value)
        return round(num, mapping.decimals) if mapping.decimals is not None else num

    if mapping.data_type == "date":
        if isinstance(value, datetime):
            return value.date()
        if isinstance(value, date):
            return value
        return value

    return value


def _date_to_excel_serial(d: date, use_1904: bool = False) -> int:
    """Convert a Python date to an Excel serial date integer."""
    if use_1904:
        return (d - date(1904, 1, 1)).days
    if d < date(1900, 3, 1):
        return (d - date(1899, 12, 31)).days
    return (d - date(1899, 12, 30)).days


def _resolve_sheet_xml_path(zf: zipfile.ZipFile, sheet_name: str) -> tuple[str, bool]:
    """Return `(zip_member_path, is_date_1904)` for `sheet_name` inside the .xlsm archive."""
    wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
    rels_root = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))

    wb_pr = wb_root.find(f"{{{_SS_NS}}}workbookPr")
    use_1904 = wb_pr is not None and wb_pr.attrib.get("date1904") in ("1", "true")

    rid_map: dict[str, str] = {}
    for rel in rels_root.findall(f"{{{_PKG_REL_NS}}}Relationship"):
        rid_map[rel.attrib["Id"]] = rel.attrib["Target"]

    available: list[str] = []
    target_rid: Optional[str] = None
    for sheet in wb_root.findall(f".//{{{_SS_NS}}}sheets/{{{_SS_NS}}}sheet"):
        name = sheet.attrib.get("name", "")
        available.append(name)
        if name == sheet_name:
            target_rid = sheet.attrib.get(f"{{{_REL_NS}}}id")

    if target_rid is None:
        raise ValueError(
            f"Target sheet '{sheet_name}' not found in template. Available sheets: {', '.join(available)}"
        )

    target = rid_map.get(target_rid, "").lstrip("/")
    if not target.startswith("xl/"):
        target = f"xl/{target}"
    return target, use_1904


def _find_plain_styles(zf: zipfile.ZipFile) -> dict[str, Optional[int]]:
    """Find plain (no fill, no border) existing `cellXf` style indices in `xl/styles.xml`."""
    styles: dict[str, Optional[int]] = {"string": None, "int": None, "float_2": None, "float_3": None, "date": None}
    if "xl/styles.xml" not in zf.namelist():
        return styles

    root = ET.fromstring(zf.read("xl/styles.xml"))
    num_fmts: dict[int, str] = {}
    for nf in root.findall(f".//{{{_SS_NS}}}numFmts/{{{_SS_NS}}}numFmt"):
        try:
            num_fmts[int(nf.attrib["numFmtId"])] = nf.attrib.get("formatCode", "")
        except (KeyError, ValueError):
            continue

    xfs = root.findall(f".//{{{_SS_NS}}}cellXfs/{{{_SS_NS}}}xf")
    for idx, xf in enumerate(xfs):
        if xf.attrib.get("fillId", "0") != "0" or xf.attrib.get("borderId", "0") != "0":
            continue
        if xf.attrib.get("fontId", "0") != "0":
            continue
        try:
            nid = int(xf.attrib.get("numFmtId", "0"))
        except ValueError:
            continue
        code = num_fmts.get(nid, "")

        # Prefer bare General (0), 0.00 (2), and short date m/d/yyyy (14) with no extra alignment overrides
        has_align = xf.attrib.get("applyAlignment") == "1"
        if nid == 0 and (styles["string"] is None or not has_align):
            styles["string"] = idx
            styles["int"] = idx
        elif nid == 2 and (styles["float_2"] is None or not has_align):
            styles["float_2"] = idx
        elif nid == 14 and (styles["date"] is None or not has_align):
            styles["date"] = idx
        elif code and "m" in code.lower() and "d" in code.lower() and "y" in code.lower() and styles["date"] is None:
            styles["date"] = idx
        elif code == "0.###" and styles["float_3"] is None:
            styles["float_3"] = idx

    return styles


def _build_cell_xml(
    coord: str,
    mapping: FieldMapping,
    value: Any,
    plain_styles: dict[str, Optional[int]],
    use_1904: bool,
) -> str:
    """Serialize one OOXML `<c>` element with the proper type and existing style index."""
    style_idx: Optional[int]
    if mapping.data_type == "date":
        style_idx = plain_styles.get("date")
        s_attr = f' s="{style_idx}"' if style_idx is not None else ""
        if isinstance(value, date):
            serial = _date_to_excel_serial(value, use_1904=use_1904)
            return f'<c r="{coord}"{s_attr}><v>{serial}</v></c>'
        # Override fallback if a non-date string was forced through warning override
        escaped = xml_escape(str(value))
        return f'<c r="{coord}"{s_attr} t="inlineStr"><is><t>{escaped}</t></is></c>'

    if mapping.data_type == "int":
        style_idx = plain_styles.get("int")
        s_attr = f' s="{style_idx}"' if style_idx is not None else ""
        if isinstance(value, bool):
            return f'<c r="{coord}"{s_attr} t="b"><v>{1 if value else 0}</v></c>'
        if isinstance(value, (int, float)):
            return f'<c r="{coord}"{s_attr}><v>{int(value)}</v></c>'
        escaped = xml_escape(str(value))
        return f'<c r="{coord}"{s_attr} t="inlineStr"><is><t>{escaped}</t></is></c>'

    if mapping.data_type == "float":
        style_idx = plain_styles.get("float_3") if mapping.decimals == 3 else plain_styles.get("float_2")
        s_attr = f' s="{style_idx}"' if style_idx is not None else ""
        if isinstance(value, (int, float)) and not isinstance(value, bool):
            return f'<c r="{coord}"{s_attr}><v>{repr(float(value))}</v></c>'
        escaped = xml_escape(str(value))
        return f'<c r="{coord}"{s_attr} t="inlineStr"><is><t>{escaped}</t></is></c>'

    # String (inlineStr avoids shifting xl/sharedStrings.xml indices used by existing cells/tables)
    style_idx = plain_styles.get("string")
    s_attr = f' s="{style_idx}"' if style_idx is not None else ""
    text = str(value)
    escaped = xml_escape(text)
    preserve = ' xml:space="preserve"' if (text.startswith(" ") or text.endswith(" ") or "\n" in text) else ""
    return f'<c r="{coord}"{s_attr} t="inlineStr"><is><t{preserve}>{escaped}</t></is></c>'


_ROW_BLOCK_RE = re.compile(
    r'<row\b([^>]*?)\br="(\d+)"([^>]*?)(?:/>|>(.*?)</row>)',
    re.DOTALL,
)
_CELL_BLOCK_RE = re.compile(
    r'<c\b[^>]*?\br="([A-Z]+)(\d+)"[^>]*(?:/>|>.*?</c>)',
    re.DOTALL,
)
_FORMULA_TAG_RE = re.compile(r"<f(?:\s|>|/)")
_DIM_RE = re.compile(r'<dimension\s+ref="([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?"\s*/>')


def _patch_worksheet_xml(
    sheet_xml_bytes: bytes,
    row_cell_updates: dict[int, dict[int, tuple[FieldMapping, Any]]],
    plain_styles: dict[str, Optional[int]],
    use_1904: bool,
    sheet_name: str,
    allow_formula_overwrite: bool,
    report: ExportReport,
) -> bytes:
    """Surgically update only target `<row>`/`<c>` elements inside `<sheetData>`.

    Every XML element outside `<sheetData>` (including `<sheetPr codeName=...>`,
    `<mc:AlternateContent><controls>`, `<drawing>`, `<legacyDrawing>`, `<mergeCells>`,
    `<conditionalFormatting>`, and `<pageSetup>`) is preserved untouched.
    """
    xml_text = sheet_xml_bytes.decode("utf-8")

    sd_open = xml_text.find("<sheetData>")
    if sd_open != -1:
        sd_body_start = sd_open + len("<sheetData>")
        sd_close = xml_text.find("</sheetData>", sd_body_start)
        if sd_close == -1:
            raise ValueError("Malformed worksheet XML: missing </sheetData>.")
        sd_body = xml_text[sd_body_start:sd_close]
        sd_tag_end = sd_close + len("</sheetData>")
    else:
        sd_empty = re.search(r"<sheetData\s*/>", xml_text)
        if not sd_empty:
            raise ValueError("Malformed worksheet XML: missing <sheetData>.")
        sd_open = sd_empty.start()
        sd_tag_end = sd_empty.end()
        sd_body = ""

    # Parse existing rows inside <sheetData> verbatim (keeping non-target rows untouched)
    existing_rows: dict[int, tuple[str, str, str]] = {}  # row_num -> (raw_xml, attrs, inner_xml)
    for m in _ROW_BLOCK_RE.finditer(sd_body):
        rnum = int(m.group(2))
        attrs = f'{m.group(1)}r="{rnum}"{m.group(3)}'.strip()
        inner = m.group(4) or ""
        existing_rows[rnum] = (m.group(0), attrs, inner)

    max_row_seen = max(existing_rows.keys(), default=1)
    max_col_seen = 1

    # Build/merge target rows
    final_row_xml: dict[int, str] = {r: data[0] for r, data in existing_rows.items()}

    for rnum, updates_by_col in sorted(row_cell_updates.items()):
        if not updates_by_col:
            continue
        max_row_seen = max(max_row_seen, rnum)

        # Preserve any existing cells in this row (including untouched formula cells!)
        cell_map: dict[int, str] = {}
        row_attrs = f'r="{rnum}"'
        if rnum in existing_rows:
            _, row_attrs, inner = existing_rows[rnum]
            for cm in _CELL_BLOCK_RE.finditer(inner):
                c_idx = column_index_from_string(cm.group(1))
                cell_map[c_idx] = cm.group(0)
                max_col_seen = max(max_col_seen, c_idx)

        for c_idx, (mapping, prepared_val) in sorted(updates_by_col.items()):
            col_letter = mapping.column
            coord = f"{col_letter}{rnum}"
            full_coord = f"{sheet_name}!{coord}"
            existing_cell = cell_map.get(c_idx, "")

            if existing_cell and _FORMULA_TAG_RE.search(existing_cell) and not allow_formula_overwrite:
                f_match = re.search(r"<f[^>]*>(.*?)</f>", existing_cell, re.DOTALL)
                f_text = f"={f_match.group(1)}" if f_match else "=(formula)"
                report.formula_warnings.append(
                    f"Skipped {full_coord} ({mapping.label}) because it contains an existing formula: {f_text}"
                )
                continue

            cell_map[c_idx] = _build_cell_xml(coord, mapping, prepared_val, plain_styles, use_1904)
            report.cells_written.append(full_coord)
            max_col_seen = max(max_col_seen, c_idx)

        cells_xml = "".join(cell_map[c] for c in sorted(cell_map.keys()))
        final_row_xml[rnum] = f"<row {row_attrs}>{cells_xml}</row>"

    new_sd_body = "".join(final_row_xml[r] for r in sorted(final_row_xml.keys()))
    new_xml = xml_text[:sd_open] + f"<sheetData>{new_sd_body}</sheetData>" + xml_text[sd_tag_end:]

    # Expand <dimension ref="..."/> if written rows/columns extend beyond existing bounds
    dim_m = _DIM_RE.search(new_xml)
    if dim_m:
        start_col, start_row_s, end_col, end_row_s = dim_m.groups()
        cur_end_col = column_index_from_string(end_col or start_col)
        cur_end_row = int(end_row_s or start_row_s)
        new_end_col = get_column_letter(max(cur_end_col, max_col_seen))
        new_end_row = max(cur_end_row, max_row_seen)
        new_dim = f'<dimension ref="{start_col}{start_row_s}:{new_end_col}{new_end_row}"/>'
        new_xml = new_xml[: dim_m.start()] + new_dim + new_xml[dim_m.end() :]

    return new_xml.encode("utf-8")


def export_invoices_to_xlsm_bytes(
    invoices: list[tuple[dict[str, Any], list[dict[str, Any]]]],
    template_path: Optional[Path] = None,
    template_bytes: Optional[bytes] = None,
    start_row: int = DATA_START_ROW,
    allow_formula_overwrite: bool = False,
) -> tuple[bytes, ExportReport]:
    """Populate one or more unique invoices into a lossless copy of the `.xlsm` template.

    Writes contiguous rows on `Basic Invoice` starting at `start_row`:
    - When an invoice has `multi_line == 'Y'` and non-empty `line_items`, writes one row
      per line item with header columns repeated and `AE`/`AF`/`AI` populated.
    - Otherwise writes a single summary row with `AE`/`AF`/`AI` left blank.
    - Column C (`voucher_ref_id`) is always left blank per project policy.
    """
    report = ExportReport()

    if template_bytes is not None:
        raw_template = template_bytes
    else:
        src_path = Path(template_path) if template_path else DEFAULT_TEMPLATE_PATH
        if not src_path.is_file():
            raise FileNotFoundError(f"Template file not found: {src_path}")
        raw_template = src_path.read_bytes()

    report.source_has_vba = has_vba_project(raw_template)

    # Never populate Voucher Reference ID (column C)
    header_mappings = [
        m for m in FIELD_MAPPINGS if m.scope in ("header", "both") and m.field_name != "voucher_ref_id"
    ]
    line_mappings = [m for m in FIELD_MAPPINGS if m.scope == "line_item"]

    # Collect prepared typed cell updates keyed by row_num -> col_index -> (mapping, value)
    row_cell_updates: dict[int, dict[int, tuple[FieldMapping, Any]]] = {}
    current_row = start_row

    def _queue_cell(row_num: int, mapping: FieldMapping, raw_val: Any) -> None:
        prepared = _prepare_value(mapping, raw_val, row_num, report)
        if prepared is None:
            return
        col_idx = column_index_from_string(mapping.column)
        row_cell_updates.setdefault(row_num, {})[col_idx] = (mapping, prepared)

    for header_values, line_items in invoices:
        multi_line = str(header_values.get("multi_line") or "N").strip().upper()
        rows_to_write: list[dict[str, Any]] = line_items or [] if multi_line == "Y" else []

        if multi_line == "Y" and rows_to_write:
            for idx, line in enumerate(rows_to_write):
                row_num = current_row + idx
                for mapping in header_mappings:
                    _queue_cell(row_num, mapping, header_values.get(mapping.field_name))
                for mapping in line_mappings:
                    _queue_cell(row_num, mapping, line.get(mapping.field_name))
                report.rows_written += 1
            current_row += len(rows_to_write)
        else:
            for mapping in header_mappings:
                _queue_cell(current_row, mapping, header_values.get(mapping.field_name))
            report.rows_written += 1
            current_row += 1

    out_buf = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(raw_template), "r") as z_in:
        sheet_xml_path, use_1904 = _resolve_sheet_xml_path(z_in, TARGET_SHEET)
        plain_styles = _find_plain_styles(z_in)
        patched_sheet = _patch_worksheet_xml(
            sheet_xml_bytes=z_in.read(sheet_xml_path),
            row_cell_updates=row_cell_updates,
            plain_styles=plain_styles,
            use_1904=use_1904,
            sheet_name=TARGET_SHEET,
            allow_formula_overwrite=allow_formula_overwrite,
            report=report,
        )

        # Copy EVERY archive entry byte-for-byte, replacing only the target worksheet XML
        with zipfile.ZipFile(out_buf, "w") as z_out:
            for info in z_in.infolist():
                payload = patched_sheet if info.filename == sheet_xml_path else z_in.read(info.filename)
                new_info = zipfile.ZipInfo(filename=info.filename, date_time=info.date_time)
                new_info.compress_type = info.compress_type
                new_info.external_attr = info.external_attr
                new_info.comment = info.comment
                new_info.extra = info.extra
                new_info.create_system = info.create_system
                new_info.internal_attr = info.internal_attr
                z_out.writestr(new_info, payload)

    xlsm_bytes = out_buf.getvalue()
    report.output_has_vba = has_vba_project(xlsm_bytes)
    return xlsm_bytes, report


def export_to_xlsm_bytes(
    header_values: dict[str, Any],
    line_items: Optional[list[dict[str, Any]]] = None,
    template_path: Optional[Path] = None,
    template_bytes: Optional[bytes] = None,
    start_row: int = DATA_START_ROW,
    allow_formula_overwrite: bool = False,
) -> tuple[bytes, ExportReport]:
    """Single-invoice convenience wrapper around export_invoices_to_xlsm_bytes()."""
    return export_invoices_to_xlsm_bytes(
        invoices=[(header_values, line_items or [])],
        template_path=template_path,
        template_bytes=template_bytes,
        start_row=start_row,
        allow_formula_overwrite=allow_formula_overwrite,
    )
