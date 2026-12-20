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

from mapping_config import format_date_mdy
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
    vendor_job_ref: str = ""  # e.g., "1" from "JOB 1 PAINTMASTER" for vendor disambiguation
    customer_account: str = ""
    invoice_no: str = ""
    invoice_date: Optional[date] = None
    due_date: Optional[date] = None
    due_date_is_default: bool = False
    order_date: Optional[date] = None
    po_no: str = ""  # Maps to both 'PO/Sub No' (L) and 'Job No' (AA); SHIP TO is intentionally ignored.
    div_1: str = ""  # Derived from PO No prefix: C->1, R->2, O->3, S->4.
    cost_code_no: str = "1"  # Defaults to '1'.
    terms: str = ""
    terms_no: str = ""  # Resolved due date / term date formatted as (m)m/(d)d/yyyy for template 'Terms No' (R).
    retainage_amount: Optional[float] = None
    discount_date: Optional[date] = None
    discount_amount: Optional[float] = None
    payment_type: str = ""  # CHK / CRC / EFT when invoice explicitly shows prepaid payment.
    check_no: str = ""
    check_amount: Optional[float] = None
    check_date: Optional[date] = None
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
    page_numbers: list[int] = field(default_factory=list)


_DATE_PATTERNS = (
    ("%m/%d/%Y", r"\b(\d{1,2}/\d{1,2}/\d{4})\b"),
    ("%m/%d/%y", r"\b(\d{1,2}/\d{1,2}/\d{2})\b"),
    ("%Y-%m-%d", r"\b(\d{4}-\d{2}-\d{2})\b"),
    ("%m-%d-%Y", r"\b(\d{1,2}-\d{1,2}-\d{4})\b"),
    ("%b %d, %Y", r"\b([A-Za-z]{3}\.?\s+\d{1,2},\s+\d{4})\b"),
    ("%B %d, %Y", r"\b([A-Za-z]{3,9}\s+\d{1,2},\s+\d{4})\b"),
)

_MONTH_DAY_RE = re.compile(
    r"\b(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|jun(?:e)?|jul(?:y)?|aug(?:ust)?|"
    r"sep(?:t(?:ember)?)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)\.?\s+(\d{1,2})(?:st|nd|rd|th)?\b",
    re.IGNORECASE,
)

_SKIP_VENDOR_LINE_RE = re.compile(
    r"^(invoice|charge\b|page\s+\d|date\b|bill\s+to|ship\s+to|sold\s+to|customer\b|account\b|terms\b|remit\s+to:?$|\d|-{3,}|={3,}|_{3,})",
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
    "paint_material": ("paint", "primer", "stain", "coating", "polyurethane", "enamel", "latex", "caulk", "tape", "brush", "roller", "sundries", "sher-cryl", "pm 200", "dtm"),
    "fuel": ("fuel", "gasoline", "diesel", "propane"),
}

_JOB_REF_RE = re.compile(r"\b(?:job|po|p\.o\.)\s*#?\s*([A-Za-z0-9]+-[A-Za-z0-9]+|[A-Za-z]?\d{3,})\b", re.IGNORECASE)

_FOOTER_STOP_RE = re.compile(
    r"^\s*(?:sub\s*total|subtotal(?:\s+before\s+tax)?|tax\b|sales\s*tax|[\d\.]+%\s*sales\s*tax|"
    r"total\b|amount\s*due|balance\s*due|charge\s+\$?[\d,]+\.\d{2}|"
    r"msds\s+available|thank\s+you|receipt\s+required|store\s+hours|merchandise\s+received|"
    r"signed\s+packing\s+slip|customer\s+signature|remittance|page\s+\d|"
    r"\.\s*thank\s+you|-{5,}|={5,}|_{5,})",
    re.IGNORECASE,
)

# Continuation noise lines (e.g., Sherwin-Williams tint/colorant formula sub-tables)
_COLORANT_NOISE_RE = re.compile(
    r"^\s*(?:cce\*?color\s+cast|oz\s+32\s+64\s+128|sher-color\s+formula|location\s*:|"
    r"[a-z]\d\s+[a-z]+\s+[a-z\s]*[\d\-]+\s+[\d\-]+)",
    re.IGNORECASE,
)

_HEADER_TABLE_RE = re.compile(
    r"(?:sku|item|part|code|sales\s*number|product|prod\b|material|description|desc)"
    r".*"
    r"(?:qty|quantity|units|price|rate|unit\s*cost|amount|total|ext|value|extended)",
    re.IGNORECASE,
)

# Multi-column Sherwin-Williams style row with Size + Product code before Description:
#   6513-96194  5 GAL  B20W22651  PM 200 0 EG EW   15   27.40   411.00N
_LINE_ITEM_MULTI_COL_RE = re.compile(
    r"^\s*(?P<sku>\d{3,}-\d{3,}|[A-Za-z0-9][A-Za-z0-9\-/\.]{3,19})\s+"
    r"(?P<uom>\d*\s*(?:GAL(?:LON)?|QT|QUART|PT|EA|EACH|1G|5G|OZ|LB|FT|ROLL|BOX|CASE|PK|CS))\s+"
    r"(?P<prod>[A-Z0-9]{5,15})\s+"
    r"(?P<desc>.+?)\s+"
    r"(?P<qty>-?\d+(?:,\d{3})*(?:\.\d+)?)\s+"
    r"(?P<price>\$?\(?-?\d+(?:,\d{3})*\.\d{2,4}\)?[NT]?)\s+"
    r"(?P<ext>\$?\(?-?\d+(?:,\d{3})*\.\d{2}\)?[NT]?)\s*$",
    re.IGNORECASE,
)

# Fixed-width invoice row (Rodda Paint, Sherwin-Williams sparse fee row, general AP invoices):
#   24648   W/B CLEAR POLYURETHANE TOPCOAT   1  1G   88.15   88.15
#   10      GOVT IMPOSED PAINT FEE           3       2.75    8.25N
_LINE_ITEM_SKU_RE = re.compile(
    r"^\s*(?P<sku>[A-Za-z0-9][A-Za-z0-9\-/\.]{0,19})\s{2,}"
    r"(?P<desc>.+?)\s+"
    r"(?P<qty>-?\d+(?:,\d{3})*(?:\.\d+)?)\s+"
    r"(?:(?P<uom>[A-Za-z0-9]{1,5})\s+)?"
    r"(?P<price>\$?\(?-?\d+(?:,\d{3})*\.\d{2,4}\)?[NT]?)\s+"
    r"(?P<ext>\$?\(?-?\d+(?:,\d{3})*\.\d{2}\)?[NT]?)\s*$"
)

# Fallback invoice row without SKU column (or single-space separated):
#   Interior Latex Paint   2  GAL   45.00   90.00
_LINE_ITEM_NO_SKU_RE = re.compile(
    r"^\s*(?P<desc>[A-Za-z].{2,}?)\s+"
    r"(?P<qty>-?\d+(?:,\d{3})*(?:\.\d+)?)\s+"
    r"(?:(?P<uom>[A-Za-z0-9]{1,6})\s+)?"
    r"(?P<price>\$?\(?-?\d+(?:,\d{3})*\.\d{2,4}\)?[NT]?)\s+"
    r"(?P<ext>\$?\(?-?\d+(?:,\d{3})*\.\d{2}\)?[NT]?)\s*$"
)


def parse_money(raw: str) -> Optional[float]:
    """Parse currency strings like '$1,234.56', '411.00N', '-89.60', '(89.60)', '89.60-' into float."""
    if raw is None:
        return None
    s = str(raw).strip()
    if not s:
        return None
    # Strip trailing tax/non-tax flag (e.g., Sherwin-Williams '411.00N' or '8.25T')
    s = re.sub(r"(?<=\d)[NTnt]$", "", s).strip()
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


def parse_date_string(raw: str, reference_date: Optional[date] = None) -> Optional[date]:
    """Parse common date formats into a datetime.date object.

    When `reference_date` is provided, also parses yearless month/day phrases such as
    'JAN. 20' (advancing to the next year if the month/day precedes `reference_date`).
    """
    if not raw:
        return None
    s = raw.strip()
    # Remove trailing timestamp (e.g. '12/17/2026 9:20:26')
    s = re.sub(r"\s+\d{1,2}:\d{2}(?::\d{2})?(?:\s*[APap][Mm])?$", "", s).strip()
    for fmt, pattern in _DATE_PATTERNS:
        m = re.search(pattern, s)
        if m:
            candidate = m.group(1).replace(".", "")
            try:
                return datetime.strptime(candidate, fmt).date()
            except ValueError:
                continue

    if reference_date is not None:
        m_md = _MONTH_DAY_RE.search(s)
        if m_md:
            mon_abbr = m_md.group(1)[:3].title()
            day_num = int(m_md.group(2))
            try:
                parsed = datetime.strptime(f"{mon_abbr} {day_num} {reference_date.year}", "%b %d %Y").date()
                if parsed < reference_date:
                    parsed = parsed.replace(year=reference_date.year + 1)
                return parsed
            except ValueError:
                return None
    return None


def _clean_spacing(text: str) -> str:
    return re.sub(r"\s+", " ", (text or "").strip())


def _extract_after_label(text: str, labels: tuple[str, ...]) -> str:
    """Extract the value immediately following any label on the same line.

    Handles both `LABEL : value` and compact `PO# value` / `No. value` forms while
    stopping before a large gap followed by another label.
    """
    for label in labels:
        pattern = rf"(?:^|\s){label}\s*:?\s*(.+?)(?=\s{{2,}}[A-Z][A-Z0-9\s/\.\-#]{{1,}}\s*[:#]|\s*$)"
        for line in text.splitlines():
            m = re.search(pattern, line, re.IGNORECASE)
            if m:
                val = m.group(1).strip().lstrip(":").strip()
                if val:
                    return val
    return ""


def _extract_amount_after_label(text: str, labels: tuple[str, ...]) -> Optional[float]:
    for label in labels:
        # Allow optional hyphenated tax registration ID like 'SALES TAX:1-489933600   0.00'
        # without ever eating the leading digit of ': 89.60'.
        pattern = (
            rf"\b{label}(?:\s*:\s*[A-Za-z0-9]+-[A-Za-z0-9\-]+)?\s*:?\s*\$?\s*"
            rf"(\(?-?\d{{1,3}}(?:,\d{{3}})*\.\d{{2}}\)?-?[NTnt]?|\(?-?\d+\.\d{{2}}\)?-?[NTnt]?)"
        )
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
    lines = text.splitlines()[:22]
    phone_re = re.compile(r"(?:\+?1[-.\s]?)?\(?\d{3}\)?[-.\s]?\d{3}[-.\s]?\d{4}")
    for ln in lines:
        if re.search(r"customer\s+phone|bill\s+to|salesperson|fax\s*:", ln, re.IGNORECASE):
            continue
        m = phone_re.search(ln)
        if m:
            return m.group(0)
    return ""


def _extract_line_items_from_text(text: str) -> list[LineItem]:
    """Parse line items from layout-preserved text, attaching concise continuation description lines."""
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
    in_colorant_block = False
    for ln in lines[start_idx:]:
        stripped = ln.strip()
        if not stripped:
            continue
        if _FOOTER_STOP_RE.match(ln):
            break

        # 1. Sherwin-Williams multi-column row (Sales Number + Size + Product + Desc + Qty + Price + Value[N/T])
        m_mc = _LINE_ITEM_MULTI_COL_RE.match(ln)
        if m_mc:
            in_colorant_block = False
            items.append(
                LineItem(
                    sku=m_mc.group("sku").strip(),
                    description=_clean_spacing(m_mc.group("desc")),
                    qty=parse_money(m_mc.group("qty")),
                    uom=_clean_spacing(m_mc.group("uom")),
                    unit_price=parse_money(m_mc.group("price")),
                    ext_amount=parse_money(m_mc.group("ext")),
                )
            )
            continue

        # 2. Fixed-width SKU + Desc + Qty + [UOM] + Price + Ext[N/T]
        m = _LINE_ITEM_SKU_RE.match(ln)
        if m:
            in_colorant_block = False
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

        # 3. Fallback without SKU column
        m2 = _LINE_ITEM_NO_SKU_RE.match(ln)
        if m2 and not re.search(
            r"sub\s*total|sales\s*tax|\btotal\b|charge\b|color\s+cast|sher-color",
            m2.group("desc"),
            re.IGNORECASE,
        ):
            in_colorant_block = False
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
            if _COLORANT_NOISE_RE.match(ln):
                in_colorant_block = True
                continue
            if in_colorant_block:
                # Skip single-word colorant formula echo right after 'Sher-Color Formula'
                if re.match(r"^[A-Z0-9\s\-/]+$", stripped) and not re.search(r"color\s*:", stripped, re.IGNORECASE):
                    continue
                in_colorant_block = False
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
        if not any(
            k in joined
            for k in ("desc", "item", "qty", "quantity", "units", "amount", "price", "rate", "total", "value", "sales number")
        ):
            continue

        def _find_col(*keywords: str) -> Optional[int]:
            for idx, col_text in enumerate(header_row):
                if any(kw in col_text for kw in keywords):
                    return idx
            return None

        sku_i = _find_col("sku", "sales number", "sales no", "item#", "item no", "product", "part", "code")
        desc_i = _find_col("description", "desc", "item")
        qty_i = _find_col("quantity", "qty", "units")
        uom_i = _find_col("size", "u/m", "uom", "unit")
        price_i = _find_col("unit price", "unit cost", "price", "rate")
        ext_i = _find_col("ext amount", "extended", "value", "amount", "line total", "total")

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
        desc_low = (it.description or "").lower()
        if (
            "paintcare" in desc_low
            or "govt imposed paint fee" in desc_low
            or ("fee" in desc_low and (it.ext_amount or 0) < 10)
        ):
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


def derive_div_1_from_po(po_no: str) -> str:
    """Map leading letter of PO No to Foundation Div 1 code: C->1, R->2, O->3, S->4."""
    s = (po_no or "").strip().upper()
    if not s:
        return ""
    return {"C": "1", "R": "2", "O": "3", "S": "4"}.get(s[0], "")


def _parse_terms_days(terms: str) -> Optional[int]:
    if not terms:
        return None
    m = re.search(r"net\s*(\d{1,3})\b", terms, re.IGNORECASE)
    if m:
        return int(m.group(1))
    if re.search(r"due\s+on\s+receipt", terms, re.IGNORECASE):
        return 0
    return None


def _resolve_terms_date(
    due_date: Optional[date],
    due_date_is_default: bool,
    terms: str,
    invoice_date: Optional[date],
) -> Optional[date]:
    """Find the effective due date / payment term date for 'Terms No' (m/d/yyyy).

    Priority:
    1. Explicit due date parsed from invoice or TERMS line (e.g. 'DUE ON JAN. 20').
    2. Computed from numeric NET terms + invoice_date (e.g. 'NET 30 DAYS', 'NET 15', 'Due on Receipt').
    3. Fallback due_date (e.g. defaulted invoice_date + 30 days) if available.
    """
    if due_date is not None and not due_date_is_default:
        return due_date
    if terms and invoice_date is not None:
        days = _parse_terms_days(terms)
        if days is not None:
            return invoice_date + timedelta(days=days)
        term_date = parse_date_string(terms, reference_date=invoice_date)
        if term_date is not None:
            return term_date
    return due_date


def _normalize_terms_code(terms: str) -> str:
    """Convert free-text invoice terms into a compact <=5-char Foundation Terms No code."""
    if not terms:
        return ""
    cleaned = terms.strip().upper()
    m_disc = re.search(r"(\d+(?:\.\d+)?%)\s*(\d{1,3})\s*(?:DAYS?|D\b)", cleaned)
    if m_disc:
        code = f"{m_disc.group(1)}{m_disc.group(2)}"
        if len(code) <= 5:
            return code
    m_net = re.search(r"NET\s*(\d{1,3})\b", cleaned)
    if m_net:
        code = f"NET{m_net.group(1)}"
        return code if len(code) <= 5 else f"N{m_net.group(1)}"[:5]
    if "DUE ON RECEIPT" in cleaned:
        return "DOR"
    if re.search(r"\bC\.?O\.?D\.?\b", cleaned):
        return "COD"
    alnum = re.sub(r"[^A-Z0-9]", "", cleaned)
    return alnum[:5]


def _open_pdf(source: PdfSource) -> pdfplumber.PDF:
    if isinstance(source, (str, Path)):
        return pdfplumber.open(str(source))
    if isinstance(source, bytes):
        return pdfplumber.open(io.BytesIO(source))
    if hasattr(source, "seek"):
        source.seek(0)
    return pdfplumber.open(source)


def _is_plausible_invoice_no(value: str) -> bool:
    """Reject accidental label words; invoice numbers should have >=3 chars and a digit."""
    if not value:
        return False
    token = value.strip().split()[0]
    if len(token) < 3 or len(token) > 30:
        return False
    if not re.search(r"\d", token):
        return False
    if token.upper() in {"PAGE", "DATE", "TIME", "TERMS", "ORDER", "NUMBER", "ACCOUNT"}:
        return False
    return True


def _extract_invoice_no(text: str) -> str:
    """Extract an Invoice Number across single-line, stacked, and multi-column PDF layouts."""
    # 1. Same-line label: value
    same_line = _extract_after_label(
        text,
        (
            r"INVOICE\s+NUMBER",
            r"INVOICE\s+NO\.?",
            r"INVOICE\s*#",
            r"INV\.?\s+(?:NO\.?|NUMBER|#)",
            r"DOCUMENT\s+(?:NO\.?|NUMBER|#)",
            r"BILL\s+(?:NO\.?|NUMBER|#)",
            r"REFERENCE\s*#",
        ),
    )
    if _is_plausible_invoice_no(same_line):
        return same_line.split()[0].strip()

    # 2. Stacked / line-break header: INVOICE ... (0-4 lines later, non-greedy) ... No./Number <num>
    #    Also handles a line break between 'No.' and the number itself.
    m_stacked_no = re.search(
        r"\bINVOICE\b(?:[^\n]*\n){1,4}?[^\n]*?\b(?:NO\.?|NUMBER)\s*[:#]?\s*(?:\n[^\n]*?)?([A-Za-z0-9][A-Za-z0-9\-/]{2,})",
        text,
        re.IGNORECASE,
    )
    if m_stacked_no and _is_plausible_invoice_no(m_stacked_no.group(1)):
        return m_stacked_no.group(1).strip()

    # 3. Stacked / line-break header: INVOICE followed directly by a 5-20 digit number (no 'No.' label)
    m_stacked_bare = re.search(
        r"\bINVOICE\b(?:[^\n]*\n){1,3}?[^\n]*?(?<![\d\-/])(\d{5,20})(?![\d\-/])",
        text,
        re.IGNORECASE,
    )
    if m_stacked_bare and _is_plausible_invoice_no(m_stacked_bare.group(1)):
        return m_stacked_bare.group(1).strip()

    # 4. Header-block fallback: standalone 'No. 17012138421226' (8-20 chars with digits) in first 25 lines
    header_block = "\n".join(text.splitlines()[:25])
    m_header_no = re.search(r"\b(?:NO\.?|NUMBER)\s*[:#]?\s*([0-9]{8,20})\b", header_block, re.IGNORECASE)
    if m_header_no:
        return m_header_no.group(1).strip()

    # 5. Sherwin-Williams barcode / document identifier fallback (e.g. 'CW46_17012138421226')
    m_sw = re.search(r"\bCW\d+_(\d{10,20})\b", text, re.IGNORECASE)
    if m_sw:
        return m_sw.group(1).strip()

    return ""


def _parse_single_invoice_text(
    text: str,
    tables: list[list[list[Optional[str]]]],
    page_numbers: list[int],
    vendors: Optional[list[VendorRecord]] = None,
) -> ParsedInvoice:
    """Parse one invoice's extracted text & tables into a ParsedInvoice."""
    result = ParsedInvoice(
        raw_text=text,
        page_count=len(page_numbers),
        page_numbers=list(page_numbers),
    )

    if not text.strip():
        pg_label = ", ".join(str(p) for p in page_numbers) or "?"
        result.extraction_notes.append(f"No selectable text found on page {pg_label} (it may be a scanned image).")
        return result

    # --- Header fields ---
    result.vendor_name = _extract_vendor_name(text)
    result.vendor_phone = _extract_vendor_phone(text)

    m_vjob = re.search(r"(?:^|\s)JOB\s+#?(\d{1,4})\b", text, re.IGNORECASE | re.MULTILINE)
    if m_vjob:
        result.vendor_job_ref = m_vjob.group(1)

    result.customer_account = _extract_after_label(
        text,
        (
            r"CUSTOMER\s+ACCOUNT",
            r"ACCOUNT\s+(?:NUMBER|NO\.?|#)",
            r"ACCOUNT",
            r"ACCT\.?\s*(?:NO\.?|#)",
            r"CUSTOMER\s*#",
            r"CUST\.?\s*NO\.?",
        ),
    )
    if result.customer_account:
        result.customer_account = result.customer_account.split()[0].strip()

    result.invoice_no = _extract_invoice_no(text)

    # Purchase Order maps to template PO/Sub No (L); SHIP TO is intentionally ignored.
    result.po_no = _extract_after_label(
        text,
        (
            r"PURCHASE\s+ORDER",
            r"CUSTOMER\s+P\.?O\.?",
            r"CUST\.?\s+P\.?O\.?",
            r"P\.?O\.?\s+NUMBER",
            r"P\.?O\.?\s+NO\.?",
            r"P\.?O\.?\s*#",
        ),
    )
    if result.po_no:
        result.po_no = result.po_no.split()[0].strip()
    result.div_1 = derive_div_1_from_po(result.po_no)
    result.cost_code_no = "1"

    result.terms = _extract_after_label(
        text,
        (r"INVOICE\s+TERMS", r"PAYMENT\s+TERMS", r"TERMS"),
    )

    inv_date_raw = _extract_after_label(
        text,
        (r"INVOICE\s+DATE", r"INV\.?\s+DATE", r"BILL\s+DATE", r"TRANSACTION\s+DATE", r"TRAN\s+DATE", r"SALE\s+DATE"),
    )
    if not inv_date_raw:
        # Generic fallback: standalone DATE label (avoiding ORDER / DUE / SHIP / CHECK / PRINT DATE)
        m_generic = re.search(
            r"(?<!ORDER\s)(?<!DUE\s)(?<!SHIP\s)(?<!CHECK\s)(?<!PRINT\s)\bDATE\s*:\s*([^\n]+)",
            text,
            re.IGNORECASE,
        )
        if m_generic:
            inv_date_raw = m_generic.group(1).strip()
    result.invoice_date = parse_date_string(inv_date_raw)

    order_date_raw = _extract_after_label(text, (r"ORDER\s+DATE",))
    result.order_date = parse_date_string(order_date_raw, reference_date=result.invoice_date)

    due_date_raw = _extract_after_label(
        text,
        (
            r"PAYMENT\s+DUE\s+DATE",
            r"DUE\s+DATE",
            r"NET\s+PAYMENT\s+DUE\s+ON",
            r"PAYMENT\s+DUE\s+ON",
            r"NET\s+DUE\s+ON",
            r"DUE\s+ON",
            r"PAYMENT\s+DUE",
            r"PAY\s+BY",
        ),
    )
    result.due_date = parse_date_string(due_date_raw, reference_date=result.invoice_date)
    if result.due_date is None and result.terms:
        result.due_date = parse_date_string(result.terms, reference_date=result.invoice_date)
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

    # Resolve Terms No (column R) as a m/d/yyyy date from due date or terms
    terms_date = _resolve_terms_date(
        result.due_date,
        result.due_date_is_default,
        result.terms,
        result.invoice_date,
    )
    result.terms_no = format_date_mdy(terms_date)

    # --- Totals (alternate words: CHARGE, SUBTOTAL BEFORE TAX, etc.) ---
    result.subtotal = _extract_amount_after_label(
        text,
        (r"SUBTOTAL\s+BEFORE\s+TAX", r"SUB\s*TOTAL", r"SUBTOTAL", r"NET\s+AMOUNT", r"MERCHANDISE\s+TOTAL"),
    )
    result.tax = _extract_amount_after_label(text, (r"SALES\s+TAX", r"TAX", r"HST", r"GST", r"VAT"))
    result.total_amount = _extract_amount_after_label(
        text,
        (
            r"INVOICE\s+TOTAL",
            r"AMOUNT\s+DUE",
            r"BALANCE\s+DUE",
            r"GRAND\s+TOTAL",
            r"TOTAL\s+DUE",
            r"TOTAL\s+AMOUNT",
            r"TOTAL\s+CHARGE",
            r"(?<!SUB\s)(?<!SUB)TOTAL",
            r"^\s*CHARGE",
        ),
    )
    if result.total_amount is None:
        # Fallback for 'CHARGE   $419.25' anywhere at line start (case-insensitive, multiline)
        m_chg = re.findall(r"(?im)^\s*CHARGE\s+\$?\s*(\(?-?\d{1,3}(?:,\d{3})*\.\d{2}\)?-?)", text)
        if m_chg:
            result.total_amount = parse_money(m_chg[-1])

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

    # --- Optional header amounts/dates (fill as much Header info as available) ---
    result.retainage_amount = _extract_amount_after_label(
        text,
        (r"RETAINAGE\s+AMOUNT", r"RETAINAGE"),
    )
    disc_date_raw = _extract_after_label(text, (r"DISCOUNT\s+DATE",))
    result.discount_date = parse_date_string(disc_date_raw, reference_date=result.invoice_date)
    result.discount_amount = _extract_amount_after_label(
        text,
        (r"DISCOUNT\s+AMOUNT", r"EARLY\s+PAY\s+DISCOUNT", r"DISCOUNT"),
    )

    chk_no_raw = _extract_after_label(text, (r"CHECK\s+NUMBER", r"CHECK\s+NO\.?", r"CHECK\s*#", r"CHK\s*#"))
    if chk_no_raw:
        m_chk = re.match(r"(\d{1,10})\b", chk_no_raw.strip())
        if m_chk:
            result.check_no = m_chk.group(1)

    chk_date_raw = _extract_after_label(text, (r"CHECK\s+DATE", r"PAYMENT\s+DATE", r"DATE\s+PAID"))
    result.check_date = parse_date_string(chk_date_raw, reference_date=result.invoice_date)
    result.check_amount = _extract_amount_after_label(
        text,
        (r"CHECK\s+AMOUNT", r"PAYMENT\s+AMOUNT", r"AMOUNT\s+PAID"),
    )

    if re.search(r"\b(?:paid\s+by\s+check|check\s+payment|prepaid\s+check)\b", text, re.IGNORECASE) or result.check_no:
        result.payment_type = "CHK"
    elif re.search(r"\b(?:paid\s+by\s+(?:credit\s+)?card|prepaid\s+card|visa|mastercard|amex)\b", text, re.IGNORECASE):
        result.payment_type = "CRC"
    elif re.search(r"\b(?:paid\s+by\s+(?:eft|ach)|prepaid\s+(?:eft|ach))\b", text, re.IGNORECASE):
        result.payment_type = "EFT"

    # --- Voucher type rule: 'R' by default, 'C' when negative/credit memo, 'P' when explicitly prepaid ---
    if (result.total_amount is not None and result.total_amount < 0) or re.search(
        r"\bcredit\s+(?:memo|invoice)\b", text, re.IGNORECASE
    ):
        result.voucher_type = "C"
    elif re.search(r"\bprepaid\b", text, re.IGNORECASE) or (result.payment_type and result.check_amount is not None):
        result.voucher_type = "P"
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
            vendor_job_ref=result.vendor_job_ref,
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


def _merge_consecutive_invoices(
    first: ParsedInvoice,
    next_page: ParsedInvoice,
    vendors: Optional[list[VendorRecord]] = None,
) -> ParsedInvoice:
    """Merge a continuation page sharing the same Invoice Number into `first`."""
    merged_pages = first.page_numbers + next_page.page_numbers
    merged = ParsedInvoice(
        vendor_name=first.vendor_name or next_page.vendor_name,
        vendor_phone=first.vendor_phone or next_page.vendor_phone,
        vendor_job_ref=first.vendor_job_ref or next_page.vendor_job_ref,
        customer_account=first.customer_account or next_page.customer_account,
        invoice_no=first.invoice_no or next_page.invoice_no,
        invoice_date=first.invoice_date or next_page.invoice_date,
        due_date=(
            first.due_date
            if (first.due_date is not None and not first.due_date_is_default)
            else (
                next_page.due_date
                if (next_page.due_date is not None and not next_page.due_date_is_default)
                else (first.due_date or next_page.due_date)
            )
        ),
        due_date_is_default=(
            first.due_date_is_default and next_page.due_date_is_default
            if (first.due_date is not None and next_page.due_date is not None)
            else (first.due_date_is_default if first.due_date is not None else next_page.due_date_is_default)
        ),
        order_date=first.order_date or next_page.order_date,
        po_no=first.po_no or next_page.po_no,
        div_1=derive_div_1_from_po(first.po_no or next_page.po_no),
        cost_code_no="1",
        terms=first.terms or next_page.terms,
        terms_no=first.terms_no or next_page.terms_no,
        retainage_amount=next_page.retainage_amount if next_page.retainage_amount is not None else first.retainage_amount,
        discount_date=next_page.discount_date or first.discount_date,
        discount_amount=next_page.discount_amount if next_page.discount_amount is not None else first.discount_amount,
        payment_type=next_page.payment_type or first.payment_type,
        check_no=next_page.check_no or first.check_no,
        check_amount=next_page.check_amount if next_page.check_amount is not None else first.check_amount,
        check_date=next_page.check_date or first.check_date,
        # Prefer totals from the later/final page of a multi-page invoice
        subtotal=next_page.subtotal if next_page.subtotal is not None else first.subtotal,
        tax=next_page.tax if next_page.tax is not None else first.tax,
        total_amount=next_page.total_amount if next_page.total_amount is not None else first.total_amount,
        line_items=list(first.line_items) + list(next_page.line_items),
        raw_text=f"{first.raw_text}\n\n--- Page {next_page.page_numbers[0]} ---\n\n{next_page.raw_text}",
        page_count=len(merged_pages),
        page_numbers=merged_pages,
    )

    merged.terms_no = format_date_mdy(
        _resolve_terms_date(
            merged.due_date,
            merged.due_date_is_default,
            merged.terms,
            merged.invoice_date,
        )
    )

    if merged.total_amount is None and merged.line_items:
        valid_exts = [it.ext_amount for it in merged.line_items if it.ext_amount is not None]
        if valid_exts:
            merged.total_amount = round(sum(valid_exts), 2)

    combined_text = merged.raw_text
    if (merged.total_amount is not None and merged.total_amount < 0) or re.search(
        r"\bcredit\s+(?:memo|invoice)\b", combined_text, re.IGNORECASE
    ):
        merged.voucher_type = "C"
    elif re.search(r"\bprepaid\b", combined_text, re.IGNORECASE) or (
        merged.payment_type and merged.check_amount is not None
    ):
        merged.voucher_type = "P"
    else:
        merged.voucher_type = "R"

    merged.invoice_description = build_invoice_description(merged.vendor_name, merged.line_items)
    merged.predicted_multi_line, merged.multi_line_reason = predict_multi_line(
        merged.line_items, merged.invoice_description
    )

    # Carry forward vendor match (or re-match if first page had no vendor)
    if first.matched_vendor_no:
        merged.matched_vendor_no = first.matched_vendor_no
        merged.vendor_matches = list(first.vendor_matches)
    else:
        vendor_catalog = vendors if vendors is not None else load_vendors()
        if vendor_catalog and (merged.vendor_name or merged.customer_account):
            matches = match_vendor(
                vendor_name=merged.vendor_name,
                vendors=vendor_catalog,
                customer_account=merged.customer_account,
                vendor_phone=merged.vendor_phone,
                vendor_job_ref=merged.vendor_job_ref,
            )
            merged.vendor_matches = matches
            if matches and matches[0].confidence in ("high", "medium"):
                merged.matched_vendor_no = matches[0].vendor.vendor_no

    merged.extraction_notes = [
        f"Merged pages {', '.join(str(p) for p in merged_pages)} sharing Invoice No '{merged.invoice_no}'."
    ]
    for n in first.extraction_notes + next_page.extraction_notes:
        if n not in merged.extraction_notes and "Merged pages" not in n:
            merged.extraction_notes.append(n)
    return merged


def parse_invoices_pdf(
    source: PdfSource,
    vendors: Optional[list[VendorRecord]] = None,
) -> list[ParsedInvoice]:
    """Extract all unique invoices from a single- or multi-page PDF.

    - Consecutive pages sharing the same non-empty Invoice Number are merged into one invoice.
    - Pages with no Invoice Number are kept as separate editable entries with a warning note.
    """
    try:
        with _open_pdf(source) as pdf:
            page_payloads: list[tuple[int, str, list[list[list[Optional[str]]]]]] = []
            for idx, page in enumerate(pdf.pages, start=1):
                layout_text = page.extract_text(layout=True) or ""
                if not layout_text.strip():
                    layout_text = page.extract_text() or ""
                page_tables = page.extract_tables() or []
                page_payloads.append((idx, layout_text, page_tables))
    except Exception as exc:
        err = ParsedInvoice()
        err.extraction_notes.append(f"Could not read PDF cleanly: {exc}")
        return [err]

    if not page_payloads:
        empty = ParsedInvoice()
        empty.extraction_notes.append("PDF contains no pages.")
        return [empty]

    vendor_catalog = vendors if vendors is not None else load_vendors()
    grouped: list[ParsedInvoice] = []

    for page_num, text, tables in page_payloads:
        parsed_page = _parse_single_invoice_text(text, tables, [page_num], vendors=vendor_catalog)
        if not parsed_page.invoice_no:
            parsed_page.extraction_notes.append(
                f"No Invoice Number found on page {page_num} — treated as a separate entry; please verify."
            )
            grouped.append(parsed_page)
            continue

        if (
            grouped
            and grouped[-1].invoice_no
            and grouped[-1].invoice_no.strip().upper() == parsed_page.invoice_no.strip().upper()
        ):
            grouped[-1] = _merge_consecutive_invoices(grouped[-1], parsed_page, vendors=vendor_catalog)
        else:
            grouped.append(parsed_page)

    return grouped


def parse_invoice_pdf(
    source: PdfSource,
    vendors: Optional[list[VendorRecord]] = None,
) -> ParsedInvoice:
    """Backwards-compatible single-invoice wrapper returning the first parsed invoice."""
    return parse_invoices_pdf(source, vendors=vendors)[0]
