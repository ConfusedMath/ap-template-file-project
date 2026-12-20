"""Validation and type coercion against mapping_config.py.

Returns grouped warnings for:
- missing_required: empty required or conditionally required cells
- type_mismatches: values that cannot be coerced to the column's expected type or allowed set
- length_warnings: strings exceeding the Excel template's max character length (truncated on export)
- business_warnings: helpful cross-checks (line sum vs header total, negative R voucher, etc.)
"""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date, datetime
import re
from typing import Any, Optional

from mapping_config import (
    DATA_START_ROW,
    FIELD_MAPPINGS,
    FieldMapping,
    MAPPINGS_BY_NAME,
    format_date_mdy,
)


@dataclass(frozen=True)
class ValidationIssue:
    """Single validation finding tied to an Excel sheet/cell coordinate."""

    category: str  # "missing_required" | "type_mismatch" | "max_length" | "business"
    cell_ref: str
    field_name: str
    label: str
    message: str
    current_value: Any = None
    expected_type: str = ""


@dataclass
class ValidationResult:
    """Grouped validation results plus coerced, export-ready values."""

    missing_required: list[ValidationIssue] = field(default_factory=list)
    type_mismatches: list[ValidationIssue] = field(default_factory=list)
    length_warnings: list[ValidationIssue] = field(default_factory=list)
    business_warnings: list[ValidationIssue] = field(default_factory=list)
    coerced_header: dict[str, Any] = field(default_factory=dict)
    coerced_lines: list[dict[str, Any]] = field(default_factory=list)
    invoice_label: str = ""
    start_row: int = DATA_START_ROW

    @property
    def has_blocking_issues(self) -> bool:
        return bool(self.missing_required or self.type_mismatches)

    @property
    def has_any_warnings(self) -> bool:
        return bool(
            self.missing_required
            or self.type_mismatches
            or self.length_warnings
            or self.business_warnings
        )

    @property
    def total_count(self) -> int:
        return (
            len(self.missing_required)
            + len(self.type_mismatches)
            + len(self.length_warnings)
            + len(self.business_warnings)
        )


@dataclass
class BatchValidationResult:
    """Aggregated validation results for all unique invoices inside one PDF."""

    results: list[ValidationResult] = field(default_factory=list)
    missing_required: list[ValidationIssue] = field(default_factory=list)
    type_mismatches: list[ValidationIssue] = field(default_factory=list)
    length_warnings: list[ValidationIssue] = field(default_factory=list)
    business_warnings: list[ValidationIssue] = field(default_factory=list)

    @property
    def has_blocking_issues(self) -> bool:
        return bool(self.missing_required or self.type_mismatches)

    @property
    def has_any_warnings(self) -> bool:
        return bool(
            self.missing_required
            or self.type_mismatches
            or self.length_warnings
            or self.business_warnings
        )

    @property
    def total_count(self) -> int:
        return (
            len(self.missing_required)
            + len(self.type_mismatches)
            + len(self.length_warnings)
            + len(self.business_warnings)
        )


_DATE_FORMATS = (
    "%m/%d/%Y",
    "%m/%d/%y",
    "%Y-%m-%d",
    "%m-%d-%Y",
    "%m-%d-%y",
    "%b %d, %Y",
    "%B %d, %Y",
)


def _is_empty(value: Any) -> bool:
    if value is None:
        return True
    if isinstance(value, str):
        return value.strip() == ""
    try:
        # Handle pandas NaN / NaT safely without importing pandas at module level
        if value != value:
            return True
    except Exception:
        pass
    return False


def coerce_value(value: Any, data_type: str, decimals: Optional[int] = None) -> tuple[Any, Optional[str]]:
    """Coerce `value` to the target Python type (`str`, `int`, `float`, `date`).

    Returns (coerced_value, error_message). If error_message is not None, coercion failed.
    """
    if _is_empty(value):
        return None, None

    if data_type == "string":
        if isinstance(value, (date, datetime)):
            return format_date_mdy(value), None
        return str(value).strip(), None

    if data_type == "int":
        if isinstance(value, bool):
            return None, "Expected integer, got boolean."
        if isinstance(value, int):
            return value, None
        if isinstance(value, float):
            if value.is_integer():
                return int(value), None
            return None, f"Expected whole integer, got decimal {value}."
        raw = str(value).strip().replace(",", "")
        if re.fullmatch(r"-?\d+", raw):
            return int(raw), None
        return None, f"Cannot parse '{value}' as an integer."

    if data_type == "float":
        if isinstance(value, bool):
            return None, "Expected numeric amount, got boolean."
        if isinstance(value, (int, float)):
            num = float(value)
            return round(num, decimals) if decimals is not None else num, None
        raw = str(value).strip()
        negative = False
        if raw.startswith("(") and raw.endswith(")"):
            negative = True
            raw = raw[1:-1]
        elif raw.endswith("-") and not raw.startswith("-"):
            negative = True
            raw = raw[:-1]
        raw = raw.replace("$", "").replace(",", "").strip()
        try:
            num = float(raw)
            if negative:
                num = -num
            return round(num, decimals) if decimals is not None else num, None
        except ValueError:
            return None, f"Cannot parse '{value}' as a decimal number."

    if data_type == "date":
        if isinstance(value, datetime):
            return value.date(), None
        if isinstance(value, date):
            return value, None
        raw = str(value).strip()
        raw = re.sub(r"\s+\d{1,2}:\d{2}(?::\d{2})?(?:\s*[APap][Mm])?$", "", raw).strip()
        for fmt in _DATE_FORMATS:
            try:
                return datetime.strptime(raw, fmt).date(), None
            except ValueError:
                continue
        return None, f"Cannot parse '{value}' as a date (expected m/d/yyyy)."

    return value, f"Unsupported data type '{data_type}'."


def _is_conditionally_required(mapping: FieldMapping, header_raw: dict[str, Any]) -> bool:
    cond = mapping.conditional_required
    if not cond:
        return False
    multi_line = str(header_raw.get("multi_line") or "N").strip().upper()
    voucher_type = str(header_raw.get("voucher_type") or "R").strip().upper()
    payment_type = str(header_raw.get("payment_type") or "").strip().upper()

    if cond == "multi_line":
        return multi_line == "Y"
    if cond == "prepaid":
        return voucher_type == "P"
    if cond == "prepaid_check":
        return voucher_type == "P" and payment_type == "CHK"
    if cond == "discount_date_present":
        return not _is_empty(header_raw.get("discount_date"))
    if cond == "discount_amount_present":
        return not _is_empty(header_raw.get("discount_amount"))
    return False


def _validate_single_value(
    mapping: FieldMapping,
    raw_value: Any,
    row: int,
    header_raw: dict[str, Any],
    result: ValidationResult,
) -> Any:
    cell_ref = mapping.cell_ref(row)
    required_now = mapping.required or _is_conditionally_required(mapping, header_raw)

    if _is_empty(raw_value):
        if required_now:
            reason = (
                f"{cell_ref} — {mapping.label} is required when Multi-Line is 'Y'"
                if mapping.conditional_required == "multi_line"
                else f"{cell_ref} — {mapping.label} is empty"
            )
            result.missing_required.append(
                ValidationIssue(
                    category="missing_required",
                    cell_ref=cell_ref,
                    field_name=mapping.field_name,
                    label=mapping.label,
                    message=reason,
                    current_value=raw_value,
                    expected_type=mapping.data_type,
                )
            )
        return None

    coerced, err = coerce_value(raw_value, mapping.data_type, mapping.decimals)
    if err is not None:
        result.type_mismatches.append(
            ValidationIssue(
                category="type_mismatch",
                cell_ref=cell_ref,
                field_name=mapping.field_name,
                label=mapping.label,
                message=f"{cell_ref} — {mapping.label}: value {raw_value!r} cannot be converted to {mapping.data_type} ({err})",
                current_value=raw_value,
                expected_type=mapping.data_type,
            )
        )
        return None

    # Normalize allowed enum codes (e.g. 'y' -> 'Y', 'r' -> 'R')
    if mapping.allowed_values and isinstance(coerced, str):
        upper_val = coerced.upper()
        if upper_val not in mapping.allowed_values:
            allowed_str = ", ".join(mapping.allowed_values)
            result.type_mismatches.append(
                ValidationIssue(
                    category="type_mismatch",
                    cell_ref=cell_ref,
                    field_name=mapping.field_name,
                    label=mapping.label,
                    message=f"{cell_ref} — {mapping.label}: '{coerced}' must be one of ({allowed_str})",
                    current_value=raw_value,
                    expected_type=f"one of {allowed_str}",
                )
            )
        else:
            coerced = upper_val

    # Max-length check (strings and integer digit length)
    if mapping.max_length is not None and coerced is not None:
        if mapping.data_type == "string" and isinstance(coerced, str) and len(coerced) > mapping.max_length:
            result.length_warnings.append(
                ValidationIssue(
                    category="max_length",
                    cell_ref=cell_ref,
                    field_name=mapping.field_name,
                    label=mapping.label,
                    message=(
                        f"{cell_ref} — {mapping.label} is {len(coerced)} chars (max {mapping.max_length}); "
                        f"will be truncated to '{coerced[:mapping.max_length]}'."
                    ),
                    current_value=coerced,
                    expected_type=f"max {mapping.max_length} chars",
                )
            )
        elif mapping.data_type == "int" and isinstance(coerced, int) and len(str(abs(coerced))) > mapping.max_length:
            result.length_warnings.append(
                ValidationIssue(
                    category="max_length",
                    cell_ref=cell_ref,
                    field_name=mapping.field_name,
                    label=mapping.label,
                    message=f"{cell_ref} — {mapping.label} exceeds max {mapping.max_length} digits.",
                    current_value=coerced,
                    expected_type=f"max {mapping.max_length} digits",
                )
            )

    return coerced


def validate_invoice(
    header_data: dict[str, Any],
    line_items: Optional[list[dict[str, Any]]] = None,
    start_row: int = DATA_START_ROW,
    invoice_label: str = "",
) -> ValidationResult:
    """Validate header values and line items against mapping_config.FIELD_MAPPINGS."""
    result = ValidationResult(invoice_label=invoice_label, start_row=start_row)
    lines = line_items or []
    multi_line = str(header_data.get("multi_line") or "N").strip().upper()

    # Validate header / shared fields against start_row
    header_mappings = [m for m in FIELD_MAPPINGS if m.scope in ("header", "both")]
    for mapping in header_mappings:
        coerced = _validate_single_value(mapping, header_data.get(mapping.field_name), start_row, header_data, result)
        result.coerced_header[mapping.field_name] = coerced

    # Business check: negative amount with Voucher Type 'R'
    header_amount = result.coerced_header.get("header_amount")
    voucher_type = result.coerced_header.get("voucher_type")
    if isinstance(header_amount, (int, float)) and header_amount < 0 and voucher_type == "R":
        vtype_map = MAPPINGS_BY_NAME["voucher_type"]
        result.business_warnings.append(
            ValidationIssue(
                category="business",
                cell_ref=vtype_map.cell_ref(start_row),
                field_name="voucher_type",
                label=vtype_map.label,
                message=(
                    f"{vtype_map.cell_ref(start_row)} — Header Amount ({header_amount:.2f}) is negative, "
                    "but Voucher Type is 'R'. Consider changing to 'C' (Credit)."
                ),
                current_value=voucher_type,
                expected_type="'C' for credits",
            )
        )

    # Validate line items when Multi-Line ('Y') is active
    line_mappings = [m for m in FIELD_MAPPINGS if m.scope == "line_item"]
    if multi_line == "Y":
        if not lines:
            dist_map = MAPPINGS_BY_NAME["distribution_amount"]
            result.missing_required.append(
                ValidationIssue(
                    category="missing_required",
                    cell_ref=dist_map.cell_ref(start_row),
                    field_name="line_items",
                    label="Line Items",
                    message=f"{dist_map.cell_ref(start_row)} — Multi-Line is 'Y' but no line items were provided.",
                    current_value=[],
                    expected_type="at least 1 line item",
                )
            )
        else:
            dist_sum = 0.0
            valid_dist_count = 0
            for idx, line in enumerate(lines):
                row_num = start_row + idx
                coerced_row: dict[str, Any] = {}
                for mapping in line_mappings:
                    coerced_val = _validate_single_value(
                        mapping, line.get(mapping.field_name), row_num, header_data, result
                    )
                    coerced_row[mapping.field_name] = coerced_val
                if isinstance(coerced_row.get("distribution_amount"), (int, float)):
                    dist_sum += float(coerced_row["distribution_amount"])
                    valid_dist_count += 1
                result.coerced_lines.append(coerced_row)

            # Check distribution sum vs Header Amount
            if (
                valid_dist_count > 0
                and isinstance(header_amount, (int, float))
                and abs(round(dist_sum, 2) - round(float(header_amount), 2)) > 0.01
            ):
                dist_map = MAPPINGS_BY_NAME["distribution_amount"]
                hdr_map = MAPPINGS_BY_NAME["header_amount"]
                result.business_warnings.append(
                    ValidationIssue(
                        category="business",
                        cell_ref=dist_map.cell_ref(start_row),
                        field_name="distribution_amount",
                        label="Distribution Total",
                        message=(
                            f"{hdr_map.cell_ref(start_row)} vs {dist_map.column}{start_row}:"
                            f"{dist_map.column}{start_row + len(lines) - 1} — "
                            f"Line items sum to {dist_sum:.2f}, which differs from Header Amount {float(header_amount):.2f}."
                        ),
                        current_value=round(dist_sum, 2),
                        expected_type=f"{float(header_amount):.2f}",
                    )
                )

    return result


def validate_invoice_batch(
    invoices: list[tuple[str, dict[str, Any], list[dict[str, Any]]]],
    start_row: int = DATA_START_ROW,
) -> BatchValidationResult:
    """Validate all unique invoices in a PDF document using contiguous Excel rows.

    Each tuple in `invoices` is `(invoice_label, header_data, line_items)`.
    """
    batch = BatchValidationResult()
    current_row = start_row
    seen_invoice_nos: dict[str, str] = {}
    is_multi_invoice = len(invoices) > 1
    inv_no_map = MAPPINGS_BY_NAME["invoice_no"]

    for label, header_data, line_items in invoices:
        res = validate_invoice(
            header_data,
            line_items,
            start_row=current_row,
            invoice_label=label,
        )

        # Cross-invoice checks within the same PDF
        inv_no_val = str(res.coerced_header.get("invoice_no") or "").strip()
        if is_multi_invoice and not inv_no_val:
            issue = ValidationIssue(
                category="business",
                cell_ref=inv_no_map.cell_ref(current_row),
                field_name="invoice_no",
                label=inv_no_map.label,
                message=(
                    f"{inv_no_map.cell_ref(current_row)} — {label} has no Invoice No. "
                    "Verify it is a separate invoice and enter the Invoice No if applicable."
                ),
                current_value="",
                expected_type="unique invoice number",
            )
            res.business_warnings.append(issue)
        elif inv_no_val:
            norm_no = inv_no_val.upper()
            if norm_no in seen_invoice_nos:
                issue = ValidationIssue(
                    category="business",
                    cell_ref=inv_no_map.cell_ref(current_row),
                    field_name="invoice_no",
                    label=inv_no_map.label,
                    message=(
                        f"{inv_no_map.cell_ref(current_row)} — Duplicate Invoice No '{inv_no_val}' "
                        f"(also used by {seen_invoice_nos[norm_no]})."
                    ),
                    current_value=inv_no_val,
                    expected_type="unique invoice number",
                )
                res.business_warnings.append(issue)
            else:
                seen_invoice_nos[norm_no] = label

        batch.results.append(res)
        batch.missing_required.extend(res.missing_required)
        batch.type_mismatches.extend(res.type_mismatches)
        batch.length_warnings.extend(res.length_warnings)
        batch.business_warnings.extend(res.business_warnings)

        multi_line = str(header_data.get("multi_line") or "N").strip().upper()
        row_span = max(1, len(line_items)) if multi_line == "Y" else 1
        current_row += row_span

    return batch
