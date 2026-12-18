"""Invoice PDF extraction and structured parsing using pdfplumber.

Handles varying invoice layouts with:
1. Layout-aware monospace/text extraction (tuned for Rodda Paint & similar AP invoices)
2. Table extraction fallback via pdfplumber.extract_tables()
3. Generic regex / key-value fallbacks for invoice headers & totals
4. Graceful partial/empty results if a PDF has missing fields or an unfamiliar layout
5. Multi-line heuristic prediction based on item descriptions & accounting categories
"""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
import io
from pathlib import Path
import re
from typing import BinaryIO, Optional, Union

import pdfplumber

from vendor_lookup import VendorMatch, VendorRecord, load_vendors, match_vendor

PdfSource = Union[str, Path, bytes, BinaryIO]


@dataclass
class LineItem:
    """Extracted or user-edited invoice line item."""

    sku: str = ""
    description: str = ""
    qty: Optional[float] = 1.0
    uom: str = ""
    unit_price: Optional[float] = None
    ext_amount: Optional[float] = None
    equipment_no: str = ""
    service_code: str = ""


@dataclass
class ParsedInvoice:
    """Structured invoice payload extracted from a PDF."""

    vendor_name: str = ""
    vendor_phone: str = ""
    customer_account: str = ""
    invoice_no: str = ""
    invoice_date: Optional[date] = None
    due_date: Optional[date] = None
    due_date_is_default: bool = False
    order_date: Optional[date] = None
    po_no: str = ""  # Maps to template 'Job No' (AA); SHIP TO is intentionally ignored.
    terms: str = ""
    subtotal: Optional[float] = None
    tax: Optional[float] = None
    total_amount: Optional[float] = None
    voucher_type: str = "R"
    invoice_description: str = ""
    line_items: list[LineItem] = field(default_factory=list)
    predicted_multi_line: str = "N"
    multi_line_reason: str = "Defaulting to single total row (N)."
    matched_vendor_no: str = ""
    vendor_matches: list[VendorMatch] = field(default_factory=list)
    raw_text: str = ""
    extraction_notes: list[str] = field(default_factory=list)
    page_count: int = 0


_DATE_PATTERNS = (
    ("%m/%d/%Y", r"\b(\d{1,2}/\d{1,2}/\d{4})\b"),
    ("%m/%d/%y", r"\b(\d{1,2}/\d{1,2}/\d{2})\b"),
    ("%Y-%m-%d", r"\b(\d{4}-\d{2}-\d{2})\b"),
    ("%m-%d-%Y", r"\b(\d{1,2}-\d{1,2}-\d{4})\b"),
    ("%b %d, %Y", r"\b([A-Za-z]{3}\s+\d{1,2},\s+\d{4})\b"),
    ("%B %d, %Y", r"\b([A-Za-z]{3,9}\s+\d{1,2},\s+\d{4})\b"),
)

_SKIP_VENDOR_LINE_RE = re.compile(
    r"^(invoice|page\s+\d|date\b|bill\s+to|ship\s+to|sold\s+to|customer\b|remit\s+to:?$|\d|-{3,}|={3,}|_{3,})",
    re.IGNORECASE,
)

# Distinct accounting category keywords used to predict when multi-line ('Y') may be appropriate.
_CATEGORY_KEYWORDS: dict[str, tuple[str, ...]] = {
    "labor": ("labor", "installation", "install svc", "service call", "technician", "hourly"),
    "rental": ("rental", "rent ", "scaffold", "lift ", "boom ", "scissor"),
    "equipment": ("sprayer", "graco", "machine", "equipment", "pump repair"),
    "freight": ("freight", "shipping", "delivery fee", "haul"),
    "permit": ("permit", "license", "inspection", "bond "),
    "subcontract": ("subcontract", "sub-contract", "sub work"),
    "paint_material": ("paint", "primer", "stain", "coating", "polyurethane", "enamel", "latex", "caulk", "tape", "brush", "roller", "sundries"),
    "fuel": ("fuel", "gasoline", "diesel", "propane"),
}

_JOB_REF_RE = re.compile(r"\b(?:job|po|p\.o\.)\s*#?\s*([A-Za-z0-9]+-[A-Za-z0-9]+|[A-Za-z]?\d{3,})\b", re.IGNORECASE)

_FOOTER_STOP_RE = re.compile(
    r"^\s*(?:sub\s*total|subtotal|tax\b|sales\s*tax|total\b|amount\s*due|balance\s*due|msds\s+available|thank\s+you|remittance|page\s+\d|-{5,}|={5,}|_{5,})",
    re.IGNORECASE,
)

_HEADER_TABLE_RE = re.compile(
    r"(?:sku|item|part|code|qty|quantity|description).*(?:price|amount|total|ext)",
    re.IGNORECASE,
)

# Fixed-width invoice row: e.g.
#   24648   W/B CLEAR POLYURETHANE TOPCOAT   1  1G   88.15   88.15
#   PCA     PAINTCARE FEE                    1  EA    1.45    1.45
_LINE_ITEM_SKU_RE = re.compile(
    r"^\s*(?P<sku>[A-Za-z0-9][A-Za-z0-9\-/\.]{0,19})\s{2,}"
    r"(?P<desc>.+?)\s+"
    r"(?P<qty>-?\d+(?:,\d{3})*(?:\.\d+)?)\s+"
    r"(?:(?P<uom>[A-Za-z0-9]{1,5})\s+)?"
    r"(?P<price>\$?\(?-?\d+(?:,\d{3})*\.\d{2,4}\)?)\s+"
    r"(?P<ext>\$?\(?-?\d+(?:,\d{3})*\.\d{2}\)?)\s*$"
)

# Fallback invoice row without SKU column:
#   Interior Latex Paint   2  GAL   45.00   90.00
_LINE_ITEM_NO_SKU_RE = re.compile(
    r"^\s*(?P<desc>[A-Za-z].{2,}?)\s{2,}"
    r"(?P<qty>-?\d+(?:,\d{3})*(?:\.\d+)?)\s+"
    r"(?:(?P<uom>[A-Za-z]{1,5})\s+)?"
    r"(?P<price>\$?\(?-?\d+(?:,\d{3})*\.\d{2,4}\)?)\s+"
    r"(?P<ext>\$?\(?-?\d+(?:,\d{3})*\.\d{2}\)?)\s*$"
)


def parse_money(raw: str) -> Optional[float]:
    """Parse currency strings like '$1,234.56', '-89.60', '(89.60)', '89.60-' into float."""
    if raw is None:
        return None
    s = str(raw).strip()
    if not s:
        return None
    negative = False
    if s.startswith("(") and s.endswith(")"):
        negative = True
        s = s[1:-1]
    elif s.endswith("-") and not s.startswith("-"):
        negative = True
        s = s[:-1]
    elif s.startswith("-"):
        negative = True
        s = s[1:]
    s = s.replace("$", "").replace(",", "").strip()
    try:
        val = float(s)
        return -val if negative else val
    except ValueError:
        return None


def parse_date_string(raw: str) -> Optional[date]:
    """Parse common date formats into a datetime.date object."""
    if not raw:
        return None
    s = raw.strip()
    # Remove trailing timestamp (e.g. '12/17/2026 9:20:26')
    s = re.sub(r"\s+\d{1,2}:\d{2}(?::\d{2})?(?:\s*[APap][Mm])?$", "", s).strip()
    for fmt, pattern in _DATE_PATTERNS:
        m = re.search(pattern, s)
        if m:
            candidate = m.group(1)
            try:
                return datetime.strptime(candidate, fmt).date()
            except ValueError:
                continue
    return None


def _clean_spacing(text: str) -> str:
    return re.sub(r"\s+", " ", (text or "").strip())


def _extract_after_label(text: str, labels: tuple[str, ...]) -> str:
    """Extract the value immediately following any label on the same line.

    Stops before a large gap (2+ spaces followed by another ALL-CAPS label) so
    two-column monospace headers do not bleed together.
    """
    for label in labels:
        # Match label with optional colon and capture until 2+ spaces before next label or end of line.
        pattern = rf"(?:^|[\s{{2,}}]){label}\s*:?\s*(.+?)(?=\s{{2,}}[A-Z][A-Z0-9\s/\.\-#]{{2,}}\s*:|\s*$)"
        for line in text.splitlines():
            m = re.search(pattern, line, re.IGNORECASE)
            if m:
                val = m.group(1).strip().lstrip(":").strip()
                if val:
                    return val
    return ""


def _extract_amount_after_label(text: str, labels: tuple[str, ...]) -> Optional[float]:
    for label in labels:
        # Require colon or whitespace after label; ensure value looks like a number.
        pattern = rf"\b{label}\s*:?\s*\$?\s*(\(?-?\d{{1,3}}(?:,\d{{3}})*\.\d{{2}}\)?-?|\(?-?\d+\.\d{{2}}\)?-?)"
        matches = re.findall(pattern, text, re.IGNORECASE)
        if matches:
            parsed = parse_money(matches[-1])
            if parsed is not None:
                return parsed
    return None


def _extract_vendor_name(text: str) -> str:
    """Extract vendor name from REMIT TO / VENDOR / FROM labels, or first header line."""
    # Priority 1: explicit REMIT TO / VENDOR / FROM / PAY TO
    remit = _extract_after_label(text, (r"REMIT\s+TO", r"VENDOR(?:\s+NAME)?", r"PAY\s+TO", r"SUPPLIER"))
    if remit:
        # Stop before PO Box or address if glued
        remit = re.split(r"\s{2,}", remit)[0].strip()
        if remit and not _SKIP_VENDOR_LINE_RE.match(remit):
            return remit

    # Priority 2: line immediately after a standalone "REMIT TO:"
    lines = [ln.strip() for ln in text.splitlines()]
    for i, ln in enumerate(lines):
        if re.match(r"^remit\s+to\s*:?$", ln, re.IGNORECASE):
            for nxt in lines[i + 1 : i + 4]:
                if nxt and not _SKIP_VENDOR_LINE_RE.match(nxt):
                    return re.split(r"\s{2,}", nxt)[0].strip()

    # Priority 3: top meaningful header line
    for ln in lines[:12]:
        if not ln:
            continue
        candidate = re.split(r"\s{2,}", ln)[0].strip()
        if len(candidate) >= 3 and not _SKIP_VENDOR_LINE_RE.match(candidate):
            if not re.search(r"invoice\s*(number|no|#)|po\s*box|\b\d{5}\b", candidate, re.IGNORECASE):
                return candidate
    return ""


def _extract_vendor_phone(text: str) -> str:
    """Extract a phone number from the top header/remit block, skipping customer phone lines."""
    lines = text.splitlines()[:14]
    phone_re = re.compile(r"(?:\+?1[-.\s]?)?\(?\d{3}\)?[-.\s]?\d{3}[-.\s]?\d{4}")
    for ln in lines:
        if re.search(r"customer\s+phone|bill\s+to|salesperson|fax", ln, re.IGNORECASE):
            continue
        m = phone_re.search(ln)
        if m:
            return m.group(0)
    return ""


def _extract_line_items_from_text(text: str) -> list[LineItem]:
    """Parse line items from layout-preserved text, attaching continuation description lines."""
    lines = text.splitlines()
    start_idx = 0
    found_header = False
    for i, ln in enumerate(lines):
        if _HEADER_TABLE_RE.search(ln):
            start_idx = i + 1
            found_header = True
            break

    if not found_header:
        return []

    # Skip immediate dashed separator under header
    while start_idx < len(lines) and re.match(r"^\s*[-=_*]{4,}\s*$", lines[start_idx]):
        start_idx += 1

    items: list[LineItem] = []
    for ln in lines[start_idx:]:
        stripped = ln.strip()
        if not stripped:
            continue
        if _FOOTER_STOP_RE.match(ln):
            break

        m = _LINE_ITEM_SKU_RE.match(ln)
        if m:
            items.append(
                LineItem(
                    sku=m.group("sku").strip(),
                    description=_clean_spacing(m.group("desc")),
                    qty=parse_money(m.group("qty")),
                    uom=(m.group("uom") or "").strip(),
                    unit_price=parse_money(m.group("price")),
                    ext_amount=parse_money(m.group("ext")),
                )
            )
            continue

        m2 = _LINE_ITEM_NO_SKU_RE.match(ln)
        if m2 and not re.search(r"sub\s*total|sales\s*tax|\btotal\b", m2.group("desc"), re.IGNORECASE):
            items.append(
                LineItem(
                    sku="",
                    description=_clean_spacing(m2.group("desc")),
                    qty=parse_money(m2.group("qty")),
                    uom=(m2.group("uom") or "").strip(),
                    unit_price=parse_money(m2.group("price")),
                    ext_amount=parse_money(m2.group("ext")),
                )
            )
            continue

        # Continuation line belonging to the previous line item's description
        if items and not re.match(r"^\s*(?:note|terms|page|msds)\b", ln, re.IGNORECASE):
            # Ignore pure separator or standalone price/address lines
            if re.search(r"[A-Za-z]", stripped):
                items[-1].description = _clean_spacing(f"{items[-1].description} | {stripped}")

    return items


def _extract_line_items_from_tables(tables: list[list[list[Optional[str]]]]) -> list[LineItem]:
    """Fallback line-item extractor using pdfplumber's extracted grid tables."""
    items: list[LineItem] = []
    for table in tables:
        if not table or len(table) < 2:
            continue
        header_row = [str(c or "").strip().lower() for c in table[0]]
        joined = " ".join(header_row)
        if not any(k in joined for k in ("desc", "item", "qty", "quantity", "amount", "price", "total")):
            continue

        def _find_col(*keywords: str) -> Optional[int]:
            for idx, col_text in enumerate(header_row):
                if any(kw in col_text for kw in keywords):
                    return idx
            return None

        sku_i = _find_col("sku", "item#", "item no", "part", "code")
        desc_i = _find_col("description", "desc", "item")
        qty_i = _find_col("quantity", "qty", "units")
        uom_i = _find_col("u/m", "uom", "unit")
        price_i = _find_col("unit price", "price", "rate")
        ext_i = _find_col("ext amount", "extended", "amount", "line total", "total")

        for row in table[1:]:
            cells = [str(c or "").strip() for c in row]
            if not any(cells):
                continue
            desc_val = cells[desc_i] if desc_i is not None and desc_i < len(cells) else ""
            ext_val = parse_money(cells[ext_i]) if ext_i is not None and ext_i < len(cells) else None
            price_val = parse_money(cells[price_i]) if price_i is not None and price_i < len(cells) else None
            qty_val = parse_money(cells[qty_i]) if qty_i is not None and qty_i < len(cells) else None

            if ext_val is None and price_val is None:
                continue
            if re.search(r"^(?:sub\s*total|subtotal|tax|total)$", desc_val.strip(), re.IGNORECASE):
                continue

            items.append(
                LineItem(
                    sku=cells[sku_i] if sku_i is not None and sku_i < len(cells) and sku_i != desc_i else "",
                    description=_clean_spacing(desc_val),
                    qty=qty_val if qty_val is not None else 1.0,
                    uom=cells[uom_i] if uom_i is not None and uom_i < len(cells) and uom_i != qty_i else "",
                    unit_price=price_val,
                    ext_amount=ext_val if ext_val is not None else (
                        round(qty_val * price_val, 2) if qty_val is not None and price_val is not None else None
                    ),
                )
            )
    return items


def predict_multi_line(
    line_items: list[LineItem],
    invoice_description: str = "",
) -> tuple[str, str]:
    """Predict whether to enter the invoice as single total ('N') or line-by-line ('Y').

    Per business convention, defaults to 'N' (total row) in most cases. Suggests 'Y'
    only when line descriptions or amounts strongly indicate multiple distinct cost
    categories, mixed charges/credits, or multiple job references.
    """
    if len(line_items) <= 1:
        return "N", "Single line or summary invoice — defaulting to single total row (N)."

    # 1. Mixed positive/negative lines (charge + credit/return on same invoice)
    amounts = [it.ext_amount for it in line_items if it.ext_amount is not None]
    if any(a < 0 for a in amounts) and any(a > 0 for a in amounts):
        return "Y", "Mixed positive charges and negative credit lines detected — multi-line (Y) suggested."

    # 2. Multiple distinct job/PO references embedded in item descriptions
    job_refs: set[str] = set()
    for it in line_items:
        for m in _JOB_REF_RE.findall(it.description or ""):
            job_refs.add(m.upper())
    if len(job_refs) >= 2:
        refs = ", ".join(sorted(job_refs))
        return "Y", f"Multiple job/PO references found in line descriptions ({refs}) — multi-line (Y) suggested."

    # 3. Distinct accounting cost categories across substantial line items
    # (Ignore tiny regulatory/environmental surcharges like PaintCare Fee when predicting.)
    substantive_cats: set[str] = set()
    for it in line_items:
        desc_low = f"{it.description} {invoice_description}".lower()
        if "paintcare" in desc_low or ("fee" in desc_low and (it.ext_amount or 0) < 10):
            continue
        for cat, keywords in _CATEGORY_KEYWORDS.items():
            if any(kw in desc_low for kw in keywords):
                substantive_cats.add(cat)
                break

    if len(substantive_cats) >= 2:
        cats_str = ", ".join(sorted(substantive_cats))
        return "Y", f"Line descriptions span distinct cost categories ({cats_str}) — multi-line (Y) suggested."

    return "N", "Invoice appears to be one primary category — defaulting to single total row (N)."


def build_invoice_description(vendor_name: str, line_items: list[LineItem]) -> str:
    """Build a concise default Invoice Description (template column H, max 30 chars warned later)."""
    if line_items:
        first_desc = line_items[0].description.split("|")[0].strip()
        if first_desc:
            return first_desc
    return vendor_name.strip()


def _parse_terms_days(terms: str) -> Optional[int]:
    if not terms:
        return None
    m = re.search(r"net\s*(\d{1,3})\b", terms, re.IGNORECASE)
    if m:
        return int(m.group(1))
    if re.search(r"due\s+on\s+receipt", terms, re.IGNORECASE):
        return 0
    return None


def _open_pdf(source: PdfSource) -> pdfplumber.PDF:
    if isinstance(source, (str, Path)):
        return pdfplumber.open(str(source))
    if isinstance(source, bytes):
        return pdfplumber.open(io.BytesIO(source))
    if hasattr(source, "seek"):
        source.seek(0)
    return pdfplumber.open(source)


def parse_invoice_pdf(
    source: PdfSource,
    vendors: Optional[list[VendorRecord]] = None,
) -> ParsedInvoice:
    """Extract structured invoice data from a PDF file path, bytes, or file-like object."""
    result = ParsedInvoice()

    try:
        with _open_pdf(source) as pdf:
            result.page_count = len(pdf.pages)
            layout_pages: list[str] = []
            tables: list[list[list[Optional[str]]]] = []
            for page in pdf.pages:
                layout_text = page.extract_text(layout=True) or ""
                if not layout_text.strip():
                    layout_text = page.extract_text() or ""
                layout_pages.append(layout_text)
                page_tables = page.extract_tables() or []
                tables.extend(page_tables)
            result.raw_text = "\n\n".join(layout_pages)
    except Exception as exc:
        result.extraction_notes.append(f"Could not read PDF cleanly: {exc}")
        return result

    text = result.raw_text
    if not text.strip():
        result.extraction_notes.append("No selectable text found in PDF (it may be a scanned image).")
        return result

    # --- Header fields ---
    result.vendor_name = _extract_vendor_name(text)
    result.vendor_phone = _extract_vendor_phone(text)

    result.customer_account = _extract_after_label(
        text,
        (r"CUSTOMER\s+ACCOUNT", r"ACCOUNT\s+(?:NUMBER|NO\.?|#)", r"ACCT\.?\s*(?:NO\.?|#)"),
    )
    if result.customer_account:
        result.customer_account = result.customer_account.split()[0].strip()

    result.invoice_no = _extract_after_label(
        text,
        (r"INVOICE\s+NUMBER", r"INVOICE\s+NO\.?", r"INVOICE\s*#", r"INV\.?\s+(?:NO\.?|NUMBER|#)"),
    )
    if result.invoice_no:
        result.invoice_no = result.invoice_no.split()[0].strip()

    # Purchase Order maps to template Job No (AA); SHIP TO is intentionally ignored.
    result.po_no = _extract_after_label(
        text,
        (r"PURCHASE\s+ORDER", r"P\.?O\.?\s+NUMBER", r"P\.?O\.?\s+NO\.?", r"P\.?O\.?\s*#"),
    )
    if result.po_no:
        result.po_no = result.po_no.split()[0].strip()

    result.terms = _extract_after_label(
        text,
        (r"INVOICE\s+TERMS", r"PAYMENT\s+TERMS", r"TERMS"),
    )

    inv_date_raw = _extract_after_label(text, (r"INVOICE\s+DATE", r"INV\.?\s+DATE", r"BILL\s+DATE"))
    if not inv_date_raw:
        # Generic fallback: standalone DATE label (avoiding ORDER DATE / DUE DATE)
        m_generic = re.search(r"(?<!ORDER\s)(?<!DUE\s)(?<!SHIP\s)\bDATE\s*:\s*([^\n]+)", text, re.IGNORECASE)
        if m_generic:
            inv_date_raw = m_generic.group(1).strip()
    result.invoice_date = parse_date_string(inv_date_raw)

    order_date_raw = _extract_after_label(text, (r"ORDER\s+DATE",))
    result.order_date = parse_date_string(order_date_raw)

    due_date_raw = _extract_after_label(text, (r"DUE\s+DATE", r"PAYMENT\s+DUE", r"PAY\s+BY"))
    result.due_date = parse_date_string(due_date_raw)
    if result.due_date is None and result.invoice_date is not None:
        # User rule: default to 30 days only if no due date value is found/entered.
        result.due_date = result.invoice_date + timedelta(days=30)
        result.due_date_is_default = True
        terms_days = _parse_terms_days(result.terms)
        if terms_days is not None and terms_days != 30:
            result.extraction_notes.append(
                f"No explicit Due Date found; defaulted to Invoice Date + 30 days (terms text says '{result.terms}')."
            )
        else:
            result.extraction_notes.append(
                "No explicit Due Date found; defaulted to Invoice Date + 30 days."
            )

    # --- Totals ---
    result.subtotal = _extract_amount_after_label(text, (r"SUB\s*TOTAL", r"SUBTOTAL"))
    result.tax = _extract_amount_after_label(text, (r"SALES\s+TAX", r"TAX"))
    result.total_amount = _extract_amount_after_label(
        text,
        (r"INVOICE\s+TOTAL", r"AMOUNT\s+DUE", r"BALANCE\s+DUE", r"GRAND\s+TOTAL", r"TOTAL\s+DUE", r"(?<!SUB\s)(?<!SUB)TOTAL"),
    )

    # --- Line items ---
    items = _extract_line_items_from_text(text)
    if not items and tables:
        items = _extract_line_items_from_tables(tables)
    result.line_items = items

    # If total wasn't parsed directly, fall back to sum of line items
    if result.total_amount is None and items:
        valid_exts = [it.ext_amount for it in items if it.ext_amount is not None]
        if valid_exts:
            result.total_amount = round(sum(valid_exts), 2)
            result.extraction_notes.append("Total Amount inferred from sum of extracted line items.")

    # --- Voucher type rule: 'R' by default, 'C' when negative or credit memo ---
    if (result.total_amount is not None and result.total_amount < 0) or re.search(
        r"\bcredit\s+(?:memo|invoice)\b", text, re.IGNORECASE
    ):
        result.voucher_type = "C"
    else:
        result.voucher_type = "R"

    # --- Invoice Description & Multi-Line Prediction ---
    result.invoice_description = build_invoice_description(result.vendor_name, result.line_items)
    result.predicted_multi_line, result.multi_line_reason = predict_multi_line(
        result.line_items, result.invoice_description
    )

    # --- Vendor No lookup via PM Vendor Number List.xlsx ---
    vendor_catalog = vendors if vendors is not None else load_vendors()
    if vendor_catalog and (result.vendor_name or result.customer_account):
        matches = match_vendor(
            vendor_name=result.vendor_name,
            vendors=vendor_catalog,
            customer_account=result.customer_account,
            vendor_phone=result.vendor_phone,
        )
        result.vendor_matches = matches
        if matches and matches[0].confidence in ("high", "medium"):
            result.matched_vendor_no = matches[0].vendor.vendor_no
            if matches[0].confidence == "medium":
                result.extraction_notes.append(
                    f"Vendor No '{result.matched_vendor_no}' ({matches[0].vendor.name}) matched with medium confidence — please verify."
                )
        elif matches:
            result.extraction_notes.append(
                f"Low-confidence vendor match found for '{result.vendor_name}' — please select Vendor No manually."
            )
    elif not vendor_catalog:
        result.extraction_notes.append("PM Vendor Number List.xlsx not found or empty; enter Vendor No manually.")

    return result
