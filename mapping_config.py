"""Centralized template and field-to-cell mapping schema for AP - Template.xlsm.

All file paths are resolved relative to PROJECT_ROOT (no hardcoded absolute paths).
To adapt this app to a future template revision, update TARGET_SHEET, DATA_START_ROW,
or the FieldMapping entries in FIELD_MAPPINGS below.
"""

from __future__ import annotations

from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path
from typing import Literal, Optional

PROJECT_ROOT: Path = Path(__file__).resolve().parent

DEFAULT_TEMPLATE_FILENAME: str = "AP - Template.xlsm"
DEFAULT_VENDOR_LIST_FILENAME: str = "PM Vendor Number List.xlsx"

DEFAULT_TEMPLATE_PATH: Path = PROJECT_ROOT / DEFAULT_TEMPLATE_FILENAME
DEFAULT_VENDOR_LIST_PATH: Path = PROJECT_ROOT / DEFAULT_VENDOR_LIST_FILENAME

TARGET_SHEET: str = "Basic Invoice"
DATA_START_ROW: int = 15

# Display and Excel formats for dates: (m)m/(d)d/yyyy (e.g., 12/17/2026 or 1/5/2026)
EXCEL_DATE_FORMAT: str = "m/d/yyyy"
EXCEL_CURRENCY_FORMAT: str = "0.00"
EXCEL_UNITS_FORMAT: str = "0.###"

# MIME type for macro-enabled Excel workbooks (.xlsm)
XLSM_MIME_TYPE: str = "application/vnd.ms-excel.sheet.macroEnabled.12"

DataType = Literal["string", "int", "float", "date"]
Scope = Literal["header", "line_item", "both"]
UIGroup = Literal["core", "optional", "line_item"]


def format_date_mdy(value: Optional[date]) -> str:
    """Format a date/datetime as (m)m/(d)d/yyyy cross-platform."""
    if value is None:
        return ""
    if isinstance(value, datetime):
        value = value.date()
    return f"{value.month}/{value.day}/{value.year}"


@dataclass(frozen=True)
class FieldMapping:
    """Mapping definition for a single column/field in the target Excel template."""

    field_name: str
    label: str
    sheet: str
    column: str
    start_row: int
    data_type: DataType
    required: bool = False
    conditional_required: Optional[str] = None
    max_length: Optional[int] = None
    decimals: Optional[int] = None
    allowed_values: Optional[tuple[str, ...]] = None
    scope: Scope = "both"
    ui_group: UIGroup = "core"
    notes: str = ""

    def cell_ref(self, row: Optional[int] = None) -> str:
        """Return 'Sheet!ColRow' coordinate string."""
        target_row = self.start_row if row is None else row
        return f"{self.sheet}!{self.column}{target_row}"


# Note: Column A on 'Basic Invoice' is marked "Special Instructions DO NOT Enter in this column."
# Data entry strictly uses columns B through AI starting at Row 15.
FIELD_MAPPINGS: tuple[FieldMapping, ...] = (
    # --- Core header / per-row fields ---
    FieldMapping(
        field_name="multi_line",
        label="Single or Multiple Distribution Lines (Y/N)",
        sheet=TARGET_SHEET,
        column="B",
        start_row=DATA_START_ROW,
        data_type="string",
        required=True,
        max_length=1,
        allowed_values=("Y", "N"),
        scope="both",
        ui_group="core",
        notes="'N' for single total row, 'Y' for multi-line distribution.",
    ),
    FieldMapping(
        field_name="voucher_ref_id",
        label="Voucher Reference ID",
        sheet=TARGET_SHEET,
        column="C",
        start_row=DATA_START_ROW,
        data_type="string",
        required=False,
        conditional_required=None,
        max_length=20,
        scope="both",
        ui_group="optional",
        notes="Disabled — left blank on export.",
    ),
    FieldMapping(
        field_name="vendor_no",
        label="Vendor No",
        sheet=TARGET_SHEET,
        column="D",
        start_row=DATA_START_ROW,
        data_type="string",
        required=True,
        max_length=10,
        scope="both",
        ui_group="core",
        notes="Matched from PM Vendor Number List.xlsx.",
    ),
    FieldMapping(
        field_name="invoice_date",
        label="Invoice Date",
        sheet=TARGET_SHEET,
        column="E",
        start_row=DATA_START_ROW,
        data_type="date",
        required=True,
        scope="both",
        ui_group="core",
        notes="Format: (m)m/(d)d/yyyy.",
    ),
    FieldMapping(
        field_name="transaction_date",
        label="Transaction Date",
        sheet=TARGET_SHEET,
        column="F",
        start_row=DATA_START_ROW,
        data_type="date",
        required=True,
        scope="both",
        ui_group="core",
        notes="Defaults to Invoice Date. Format: (m)m/(d)d/yyyy.",
    ),
    FieldMapping(
        field_name="header_amount",
        label="$ Header Amount",
        sheet=TARGET_SHEET,
        column="G",
        start_row=DATA_START_ROW,
        data_type="float",
        required=True,
        decimals=2,
        scope="both",
        ui_group="core",
        notes="Invoice total amount (use negative value for credits).",
    ),
    FieldMapping(
        field_name="invoice_description",
        label="Invoice Description",
        sheet=TARGET_SHEET,
        column="H",
        start_row=DATA_START_ROW,
        data_type="string",
        required=False,
        max_length=30,
        scope="both",
        ui_group="core",
        notes="Max 30 characters.",
    ),
    FieldMapping(
        field_name="invoice_no",
        label="Invoice No",
        sheet=TARGET_SHEET,
        column="I",
        start_row=DATA_START_ROW,
        data_type="string",
        required=False,
        max_length=30,
        scope="both",
        ui_group="core",
        notes="Max 30 characters.",
    ),
    FieldMapping(
        field_name="due_date",
        label="Due Date",
        sheet=TARGET_SHEET,
        column="J",
        start_row=DATA_START_ROW,
        data_type="date",
        required=False,
        scope="both",
        ui_group="core",
        notes="Defaults to Invoice Date + 30 days if no due date is entered/found.",
    ),
    FieldMapping(
        field_name="po_sub_no",
        label="PO/Sub No",
        sheet=TARGET_SHEET,
        column="L",
        start_row=DATA_START_ROW,
        data_type="string",
        required=False,
        max_length=10,
        scope="both",
        ui_group="core",
        notes="Populated from PDF Purchase Order (PO No). Ship To is NOT copied.",
    ),
    FieldMapping(
        field_name="voucher_type",
        label="Voucher Type",
        sheet=TARGET_SHEET,
        column="M",
        start_row=DATA_START_ROW,
        data_type="string",
        required=False,
        max_length=1,
        allowed_values=("R", "C", "P"),
        scope="both",
        ui_group="core",
        notes="'R' Regular, 'C' Credit (auto when amount < 0), 'P' Prepaid.",
    ),
    FieldMapping(
        field_name="gl_expense",
        label="G/L Expense",
        sheet=TARGET_SHEET,
        column="V",
        start_row=DATA_START_ROW,
        data_type="int",
        required=False,
        max_length=10,
        scope="both",
        ui_group="core",
        notes="Optional numeric G/L account code (max 10 digits).",
    ),
    FieldMapping(
        field_name="job_no",
        label="Job No",
        sheet=TARGET_SHEET,
        column="AA",
        start_row=DATA_START_ROW,
        data_type="string",
        required=False,
        max_length=10,
        scope="both",
        ui_group="core",
        notes="Copied from PDF Purchase Order (PO No).",
    ),
    # --- Additional optional template columns ---
    FieldMapping(
        field_name="retainage_amount",
        label="Retainage Amount",
        sheet=TARGET_SHEET,
        column="K",
        start_row=DATA_START_ROW,
        data_type="float",
        decimals=2,
        scope="both",
        ui_group="optional",
    ),
    FieldMapping(
        field_name="payment_type",
        label="Payment Type",
        sheet=TARGET_SHEET,
        column="N",
        start_row=DATA_START_ROW,
        data_type="string",
        conditional_required="prepaid",
        max_length=10,
        allowed_values=("CHK", "CRC", "EFT"),
        scope="both",
        ui_group="optional",
        notes="Required only if Voucher Type is 'P'.",
    ),
    FieldMapping(
        field_name="check_no",
        label="Check No",
        sheet=TARGET_SHEET,
        column="O",
        start_row=DATA_START_ROW,
        data_type="int",
        conditional_required="prepaid_check",
        max_length=10,
        scope="both",
        ui_group="optional",
        notes="Required for Prepaid Check ('P' + 'CHK').",
    ),
    FieldMapping(
        field_name="check_amount",
        label="Check / Payment Amount",
        sheet=TARGET_SHEET,
        column="P",
        start_row=DATA_START_ROW,
        data_type="float",
        conditional_required="prepaid",
        decimals=2,
        scope="both",
        ui_group="optional",
        notes="Required for Prepaid vouchers ('P').",
    ),
    FieldMapping(
        field_name="check_date",
        label="Check / Payment Date",
        sheet=TARGET_SHEET,
        column="Q",
        start_row=DATA_START_ROW,
        data_type="date",
        conditional_required="prepaid",
        scope="both",
        ui_group="optional",
        notes="Required for Prepaid vouchers ('P'). Format: (m)m/(d)d/yyyy.",
    ),
    FieldMapping(
        field_name="terms_no",
        label="Terms No",
        sheet=TARGET_SHEET,
        column="R",
        start_row=DATA_START_ROW,
        data_type="date",
        scope="both",
        ui_group="core",
        notes="Resolved due date or payment term formatted as (m)m/(d)d/yyyy.",
    ),
    FieldMapping(
        field_name="discount_date",
        label="Discount Date",
        sheet=TARGET_SHEET,
        column="S",
        start_row=DATA_START_ROW,
        data_type="date",
        conditional_required="discount_amount_present",
        scope="both",
        ui_group="optional",
    ),
    FieldMapping(
        field_name="discount_amount",
        label="Discount Amount",
        sheet=TARGET_SHEET,
        column="T",
        start_row=DATA_START_ROW,
        data_type="float",
        conditional_required="discount_date_present",
        decimals=2,
        scope="both",
        ui_group="optional",
    ),
    FieldMapping(
        field_name="scanned_invoice_link",
        label="Scanned Invoice Link",
        sheet=TARGET_SHEET,
        column="U",
        start_row=DATA_START_ROW,
        data_type="string",
        max_length=1000,
        scope="both",
        ui_group="optional",
    ),
    FieldMapping(
        field_name="div_1",
        label="Div 1",
        sheet=TARGET_SHEET,
        column="W",
        start_row=DATA_START_ROW,
        data_type="int",
        max_length=8,
        scope="both",
        ui_group="core",
        notes="Auto-derived from PO No prefix: C->1, R->2, O->3, S->4.",
    ),
    FieldMapping(
        field_name="div_2",
        label="Div 2",
        sheet=TARGET_SHEET,
        column="X",
        start_row=DATA_START_ROW,
        data_type="int",
        max_length=8,
        scope="both",
        ui_group="optional",
    ),
    FieldMapping(
        field_name="div_3",
        label="Div 3",
        sheet=TARGET_SHEET,
        column="Y",
        start_row=DATA_START_ROW,
        data_type="int",
        max_length=8,
        scope="both",
        ui_group="optional",
    ),
    FieldMapping(
        field_name="div_4",
        label="Div 4",
        sheet=TARGET_SHEET,
        column="Z",
        start_row=DATA_START_ROW,
        data_type="int",
        max_length=8,
        scope="both",
        ui_group="optional",
    ),
    FieldMapping(
        field_name="phase_no",
        label="Phase No",
        sheet=TARGET_SHEET,
        column="AB",
        start_row=DATA_START_ROW,
        data_type="string",
        max_length=10,
        scope="both",
        ui_group="optional",
    ),
    FieldMapping(
        field_name="cost_code_no",
        label="Cost Code No",
        sheet=TARGET_SHEET,
        column="AC",
        start_row=DATA_START_ROW,
        data_type="string",
        max_length=10,
        scope="both",
        ui_group="core",
        notes="Defaults to 1.",
    ),
    FieldMapping(
        field_name="cost_class_no",
        label="Cost Class No",
        sheet=TARGET_SHEET,
        column="AD",
        start_row=DATA_START_ROW,
        data_type="string",
        max_length=5,
        scope="both",
        ui_group="optional",
    ),
    # --- Line-item distribution fields ---
    FieldMapping(
        field_name="distribution_amount",
        label="$ Distribution Amount",
        sheet=TARGET_SHEET,
        column="AE",
        start_row=DATA_START_ROW,
        data_type="float",
        conditional_required="multi_line",
        decimals=2,
        scope="line_item",
        ui_group="line_item",
        notes="Used when Multi-Line is 'Y'. Note: template instruction G13 mistakenly says AD; AE is the real amount column.",
    ),
    FieldMapping(
        field_name="line_description",
        label="Description",
        sheet=TARGET_SHEET,
        column="AF",
        start_row=DATA_START_ROW,
        data_type="string",
        max_length=30,
        scope="line_item",
        ui_group="line_item",
        notes="Line-item description (max 30 characters).",
    ),
    FieldMapping(
        field_name="equipment_no",
        label="Equipment No",
        sheet=TARGET_SHEET,
        column="AG",
        start_row=DATA_START_ROW,
        data_type="string",
        max_length=10,
        scope="line_item",
        ui_group="optional",
    ),
    FieldMapping(
        field_name="service_code",
        label="Service Code",
        sheet=TARGET_SHEET,
        column="AH",
        start_row=DATA_START_ROW,
        data_type="string",
        max_length=10,
        scope="line_item",
        ui_group="optional",
    ),
    FieldMapping(
        field_name="units",
        label="Units",
        sheet=TARGET_SHEET,
        column="AI",
        start_row=DATA_START_ROW,
        data_type="float",
        decimals=3,
        scope="line_item",
        ui_group="line_item",
        notes="Quantity / units for the line item.",
    ),
)

MAPPINGS_BY_NAME: dict[str, FieldMapping] = {m.field_name: m for m in FIELD_MAPPINGS}
MAPPINGS_BY_COLUMN: dict[str, FieldMapping] = {m.column: m for m in FIELD_MAPPINGS}

# Convenient ordered subsets
HEADER_CORE_FIELDS: tuple[FieldMapping, ...] = tuple(
    m for m in FIELD_MAPPINGS if m.ui_group == "core"
)
OPTIONAL_FIELDS: tuple[FieldMapping, ...] = tuple(
    m for m in FIELD_MAPPINGS if m.ui_group == "optional"
)
LINE_ITEM_FIELDS: tuple[FieldMapping, ...] = tuple(
    m for m in FIELD_MAPPINGS if m.ui_group == "line_item"
)
