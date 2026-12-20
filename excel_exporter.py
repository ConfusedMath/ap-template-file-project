"""Macro-safe Excel exporter using openpyxl(keep_vba=True) exclusively.

Writes validated, properly typed Python values into the 'Basic Invoice' sheet
starting at DATA_START_ROW (Row 15), preserves VBA macros (xl/vbaProject.bin),
never modifies the source template on disk, and guards against overwriting cells
that contain Excel formulas.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date, datetime
import io
from pathlib import Path
from typing import Any, Optional
import zipfile

import openpyxl

from mapping_config import (
    DATA_START_ROW,
    DEFAULT_TEMPLATE_PATH,
    EXCEL_CURRENCY_FORMAT,
    EXCEL_DATE_FORMAT,
    EXCEL_UNITS_FORMAT,
    FIELD_MAPPINGS,
    FieldMapping,
    TARGET_SHEET,
)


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


def _write_cell_safe(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    mapping: FieldMapping,
    row_num: int,
    raw_value: Any,
    report: ExportReport,
    allow_formula_overwrite: bool = False,
) -> None:
    """Write a typed value to a cell while protecting existing formulas."""
    prepared = _prepare_value(mapping, raw_value, row_num, report)
    if prepared is None:
        return

    cell = ws[f"{mapping.column}{row_num}"]
    coord = f"{ws.title}!{mapping.column}{row_num}"

    if isinstance(cell.value, str) and cell.value.startswith("=") and not allow_formula_overwrite:
        report.formula_warnings.append(
            f"Skipped {coord} ({mapping.label}) because it contains an existing formula: {cell.value}"
        )
        return

    cell.value = prepared

    # Apply display format on data-entry cells (which default to 'General' on Row 15+)
    if mapping.data_type == "date":
        cell.number_format = EXCEL_DATE_FORMAT
    elif mapping.data_type == "float":
        if mapping.decimals == 3:
            cell.number_format = EXCEL_UNITS_FORMAT
        else:
            cell.number_format = EXCEL_CURRENCY_FORMAT

    report.cells_written.append(coord)


def export_invoices_to_xlsm_bytes(
    invoices: list[tuple[dict[str, Any], list[dict[str, Any]]]],
    template_path: Optional[Path] = None,
    template_bytes: Optional[bytes] = None,
    start_row: int = DATA_START_ROW,
    allow_formula_overwrite: bool = False,
) -> tuple[bytes, ExportReport]:
    """Populate one or more unique invoices into a copy of the .xlsm template in memory.

    Writes contiguous rows on `Basic Invoice` starting at `start_row`:
    - When an invoice has `multi_line == 'Y'` and non-empty `line_items`, writes one row
      per line item with header columns repeated and `AE`/`AF`/`AI` populated.
    - Otherwise writes a single summary row with `AE`/`AF`/`AI` left blank.
    - Column C (`voucher_ref_id`) is always left blank per project policy.
    """
    report = ExportReport()

    if template_bytes is not None:
        report.source_has_vba = has_vba_project(template_bytes)
        source_obj: Path | io.BytesIO = io.BytesIO(template_bytes)
    else:
        src_path = Path(template_path) if template_path else DEFAULT_TEMPLATE_PATH
        if not src_path.is_file():
            raise FileNotFoundError(f"Template file not found: {src_path}")
        report.source_has_vba = has_vba_project(src_path)
        source_obj = src_path

    # Load exclusively with openpyxl keep_vba=True (never pandas.ExcelWriter)
    wb = openpyxl.load_workbook(source_obj, keep_vba=True)
    if TARGET_SHEET not in wb.sheetnames:
        available = ", ".join(wb.sheetnames)
        raise ValueError(f"Target sheet '{TARGET_SHEET}' not found in template. Available sheets: {available}")

    ws = wb[TARGET_SHEET]

    # Never populate Voucher Reference ID (column C)
    header_mappings = [
        m for m in FIELD_MAPPINGS if m.scope in ("header", "both") and m.field_name != "voucher_ref_id"
    ]
    line_mappings = [m for m in FIELD_MAPPINGS if m.scope == "line_item"]

    current_row = start_row
    for header_values, line_items in invoices:
        multi_line = str(header_values.get("multi_line") or "N").strip().upper()
        rows_to_write: list[dict[str, Any]] = line_items or [] if multi_line == "Y" else []

        if multi_line == "Y" and rows_to_write:
            for idx, line in enumerate(rows_to_write):
                row_num = current_row + idx
                for mapping in header_mappings:
                    val = header_values.get(mapping.field_name)
                    _write_cell_safe(ws, mapping, row_num, val, report, allow_formula_overwrite)
                for mapping in line_mappings:
                    val = line.get(mapping.field_name)
                    _write_cell_safe(ws, mapping, row_num, val, report, allow_formula_overwrite)
                report.rows_written += 1
            current_row += len(rows_to_write)
        else:
            for mapping in header_mappings:
                val = header_values.get(mapping.field_name)
                _write_cell_safe(ws, mapping, current_row, val, report, allow_formula_overwrite)
            report.rows_written += 1
            current_row += 1

    buffer = io.BytesIO()
    wb.save(buffer)
    wb.close()

    xlsm_bytes = buffer.getvalue()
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
