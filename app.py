"""Streamlit web application: Invoice PDF -> AP - Template.xlsm (Foundation Software AP Import).

Features:
- Username & password login portal configured via `.streamlit/secrets.toml`
- Supabase database (vendors) + Storage bucket (AP - Template.xlsm) with local fallback
- Main-page PDF uploader (no left sidebar) + validation warnings at end of Section 1
- Basic mode (shows only fields that still need attention) & Advanced mode (full editing)
- Section 3 (Line Items) hidden unless Multi-Line ('Y') is active
- Filled template preview inside the Export section + macro-safe .xlsm download

Run with:
    conda activate ap-template
    streamlit run app.py
"""

from __future__ import annotations

from datetime import date, timedelta
import hashlib
import hmac
import re
from typing import Any, Optional

import pandas as pd
import streamlit as st

from excel_exporter import export_to_xlsm_bytes, has_vba_project
from mapping_config import (
    DATA_START_ROW,
    DEFAULT_TEMPLATE_PATH,
    DEFAULT_VENDOR_LIST_PATH,
    FIELD_MAPPINGS,
    MAPPINGS_BY_NAME,
    OPTIONAL_FIELDS,
    TARGET_SHEET,
    XLSM_MIME_TYPE,
    format_date_mdy,
)
from pdf_parser import ParsedInvoice, parse_invoice_pdf
from supabase_store import (
    LoadResult,
    load_template_with_fallback,
    load_vendors_with_fallback,
)
from validator import ValidationResult, coerce_value, validate_invoice
from vendor_lookup import VendorRecord

st.set_page_config(
    page_title="AP Invoice PDF → Excel (.xlsm)",
    page_icon="🧾",
    layout="wide",
    initial_sidebar_state="collapsed",
)

# --- Auth Helpers (Simple Username & Password) ---

def _load_app_users() -> dict[str, str]:
    """Load configured username -> password (or pbkdf2_sha256 hash) from st.secrets."""
    try:
        if not hasattr(st, "secrets") or "app_auth" not in st.secrets:
            return {}
        cfg = st.secrets["app_auth"]
        users: dict[str, str] = {}
        if "users" in cfg:
            for uname, secret_val in dict(cfg["users"]).items():
                u = str(uname).strip()
                s = str(secret_val or "").strip()
                if u and s and not s.startswith("replace-with-"):
                    users[u] = s
        if not users and cfg.get("username") and (cfg.get("password_hash") or cfg.get("password")):
            u = str(cfg.get("username")).strip()
            s = str(cfg.get("password_hash") or cfg.get("password") or "").strip()
            if u and s and not s.startswith("replace-with-"):
                users[u] = s
        return users
    except Exception:
        return {}


def _verify_password(plain_password: str, stored_secret: str) -> bool:
    """Verify a password against either a pbkdf2_sha256$salt$hex hash or a plain secret."""
    if not plain_password or not stored_secret:
        return False
    if stored_secret.startswith("pbkdf2_sha256$"):
        parts = stored_secret.split("$")
        if len(parts) != 3:
            return False
        _, salt_hex, expected_hex = parts
        try:
            salt = bytes.fromhex(salt_hex)
        except ValueError:
            return False
        derived = hashlib.pbkdf2_hmac("sha256", plain_password.encode("utf-8"), salt, 260_000).hex()
        return hmac.compare_digest(derived, expected_hex)
    return hmac.compare_digest(plain_password, stored_secret)


def _logout_user() -> None:
    st.session_state.pop("authenticated_user", None)


def _enforce_login_portal() -> Optional[str]:
    """Gate access behind a simple username & password login form."""
    current_user = st.session_state.get("authenticated_user")
    if current_user:
        return str(current_user)

    users = _load_app_users()
    left, center, right = st.columns([1, 1.6, 1])
    with center:
        st.title("🔐 AP Invoice Portal")
        st.write("Enter your username and password to access the app.")

        if not users:
            st.warning(
                "No login accounts are configured yet. Add `[app_auth.users]` entries to "
                "`.streamlit/secrets.toml` (see `.streamlit/secrets.toml.example`) and refresh this page."
            )
            st.stop()
            return None

        with st.form("login_form", clear_on_submit=False):
            username = st.text_input("Username", autocomplete="username")
            password = st.text_input("Password", type="password", autocomplete="current-password")
            submitted = st.form_submit_button("Log in", type="primary", width="stretch")

        if submitted:
            u_clean = username.strip()
            expected = users.get(u_clean)
            if expected is not None and _verify_password(password, expected):
                st.session_state.authenticated_user = u_clean
                st.rerun()
            else:
                st.error("Invalid username or password.")

    st.stop()
    return None


# --- Cached Supabase / Fallback Data Loading ---

@st.cache_data(ttl=300, show_spinner=False)
def _cached_load_vendors(cache_buster: int, local_mtime: float) -> tuple[list[VendorRecord], LoadResult]:
    _ = (cache_buster, local_mtime)
    return load_vendors_with_fallback(local_path=DEFAULT_VENDOR_LIST_PATH)


@st.cache_data(ttl=300, show_spinner=False)
def _cached_load_template(cache_buster: int, local_mtime: float) -> tuple[Optional[bytes], str, LoadResult]:
    _ = (cache_buster, local_mtime)
    return load_template_with_fallback(local_path=DEFAULT_TEMPLATE_PATH)


# --- Session State Helpers ---

_HEADER_KEYS = [m.field_name for m in FIELD_MAPPINGS if m.scope in ("header", "both")]


def _empty_header_state() -> dict[str, str]:
    state = {k: "" for k in _HEADER_KEYS}
    state["multi_line"] = "N"
    state["voucher_type"] = "R"
    return state


def _blank_lines_df() -> pd.DataFrame:
    return pd.DataFrame(
        columns=[
            "SKU",
            "Description",
            "Qty",
            "UOM",
            "Unit Price",
            "Ext Amount",
            "Equipment No",
            "Service Code",
        ]
    )


def _init_session_state() -> None:
    if "source_sig" not in st.session_state:
        st.session_state.source_sig = None
    if "parsed_meta" not in st.session_state:
        st.session_state.parsed_meta = {
            "vendor_name": "",
            "customer_account": "",
            "vendor_phone": "",
            "terms": "",
            "raw_text": "",
            "extraction_notes": [],
            "vendor_matches": [],
            "due_date_is_default": False,
        }
    if "header" not in st.session_state:
        st.session_state.header = _empty_header_state()
    if "line_items_df" not in st.session_state:
        st.session_state.line_items_df = _blank_lines_df()
    if "widget_nonce" not in st.session_state:
        st.session_state.widget_nonce = 0
    if "last_amount_sign" not in st.session_state:
        st.session_state.last_amount_sign = 1
    if "app_mode" not in st.session_state:
        st.session_state.app_mode = "Basic"
    if "supabase_cache_buster" not in st.session_state:
        st.session_state.supabase_cache_buster = 0


def _format_num_str(value: Any, decimals: int = 2) -> str:
    if value is None:
        return ""
    if decimals == 2:
        return f"{float(value):.2f}"
    return f"{float(value):.{decimals}f}".rstrip("0").rstrip(".")


def _apply_parsed_invoice(parsed: ParsedInvoice, sig: str) -> None:
    hdr = _empty_header_state()
    hdr["multi_line"] = parsed.predicted_multi_line
    hdr["voucher_ref_id"] = parsed.invoice_no if parsed.predicted_multi_line == "Y" else ""
    hdr["vendor_no"] = parsed.matched_vendor_no
    hdr["invoice_date"] = format_date_mdy(parsed.invoice_date)
    hdr["transaction_date"] = format_date_mdy(parsed.invoice_date)
    hdr["header_amount"] = _format_num_str(parsed.total_amount, 2)
    hdr["invoice_description"] = parsed.invoice_description
    hdr["invoice_no"] = parsed.invoice_no
    hdr["due_date"] = format_date_mdy(parsed.due_date)
    hdr["voucher_type"] = parsed.voucher_type
    # PDF Purchase Order maps to Job No; Ship To is NOT copied.
    hdr["job_no"] = parsed.po_no

    rows = [
        {
            "SKU": it.sku,
            "Description": it.description,
            "Qty": _format_num_str(it.qty, 3) if it.qty is not None else "",
            "UOM": it.uom,
            "Unit Price": _format_num_str(it.unit_price, 4) if it.unit_price is not None else "",
            "Ext Amount": _format_num_str(it.ext_amount, 2) if it.ext_amount is not None else "",
            "Equipment No": it.equipment_no,
            "Service Code": it.service_code,
        }
        for it in parsed.line_items
    ]

    st.session_state.source_sig = sig
    st.session_state.header = hdr
    st.session_state.line_items_df = pd.DataFrame(rows) if rows else _blank_lines_df()
    st.session_state.parsed_meta = {
        "vendor_name": parsed.vendor_name,
        "customer_account": parsed.customer_account,
        "vendor_phone": parsed.vendor_phone,
        "terms": parsed.terms,
        "raw_text": parsed.raw_text,
        "extraction_notes": list(parsed.extraction_notes),
        "vendor_matches": list(parsed.vendor_matches),
        "due_date_is_default": parsed.due_date_is_default,
    }
    st.session_state.last_amount_sign = -1 if (parsed.total_amount is not None and parsed.total_amount < 0) else 1
    st.session_state.widget_nonce += 1


def _reset_to_blank() -> None:
    st.session_state.source_sig = "blank"
    st.session_state.header = _empty_header_state()
    st.session_state.line_items_df = _blank_lines_df()
    st.session_state.parsed_meta = {
        "vendor_name": "",
        "customer_account": "",
        "vendor_phone": "",
        "terms": "",
        "raw_text": "",
        "extraction_notes": [],
        "vendor_matches": [],
        "due_date_is_default": False,
    }
    st.session_state.last_amount_sign = 1
    st.session_state.widget_nonce += 1


def _safe_filename(raw: str) -> str:
    cleaned = re.sub(r"[^A-Za-z0-9._-]+", "_", (raw or "").strip()).strip("_")
    return cleaned or "invoice"


def _df_to_line_dicts(df: pd.DataFrame) -> list[dict[str, Any]]:
    records: list[dict[str, Any]] = []
    for _, row in df.iterrows():
        def _val(col: str) -> str:
            v = row.get(col)
            if v is None or (isinstance(v, float) and pd.isna(v)):
                return ""
            return str(v).strip()

        item = {
            "sku": _val("SKU"),
            "line_description": _val("Description"),
            "units": _val("Qty"),
            "uom": _val("UOM"),
            "unit_price": _val("Unit Price"),
            "distribution_amount": _val("Ext Amount"),
            "equipment_no": _val("Equipment No"),
            "service_code": _val("Service Code"),
        }
        if any(item.values()):
            records.append(item)
    return records


def _compute_effective_header(hdr: dict[str, Any]) -> tuple[dict[str, Any], bool]:
    """Apply default Due Date (+30 days) when blank and Invoice Date is valid."""
    effective = dict(hdr)
    auto_due = False
    if not str(effective.get("due_date") or "").strip() and effective.get("invoice_date"):
        inv_d, inv_err = coerce_value(effective["invoice_date"], "date")
        if inv_err is None and isinstance(inv_d, date):
            effective["due_date"] = format_date_mdy(inv_d + timedelta(days=30))
            auto_due = True
    return effective, auto_due


def _needs_attention_fields(validation: ValidationResult) -> tuple[set[str], bool]:
    """Return (header_field_names_needing_attention, line_items_need_attention)."""
    header_names: set[str] = set()
    line_needs = False
    line_field_keys = {m.field_name for m in FIELD_MAPPINGS if m.scope == "line_item"}

    all_issues = (
        validation.missing_required
        + validation.type_mismatches
        + validation.length_warnings
        + validation.business_warnings
    )
    for issue in all_issues:
        if issue.field_name == "line_items" or issue.field_name in line_field_keys:
            line_needs = True
        else:
            header_names.add(issue.field_name)
    return header_names, line_needs


def _build_template_preview_df(
    hdr: dict[str, Any],
    effective_header: dict[str, Any],
    validation: ValidationResult,
    only_populated: bool = True,
) -> pd.DataFrame:
    """Build a DataFrame previewing the exact Basic Invoice rows to be exported."""
    multi_line = hdr.get("multi_line", "N") == "Y"
    all_cols = list(FIELD_MAPPINGS)

    rows: list[dict[str, Any]] = []
    if multi_line and validation.coerced_lines:
        for idx, lrow in enumerate(validation.coerced_lines):
            rec: dict[str, Any] = {"Row": DATA_START_ROW + idx}
            for m in all_cols:
                val = lrow.get(m.field_name) if m.scope == "line_item" else validation.coerced_header.get(m.field_name)
                if val is None and effective_header.get(m.field_name) and m.scope != "line_item":
                    val = effective_header.get(m.field_name)
                rec[f"{m.column} | {m.label}"] = _format_preview_value(m.data_type, val, m.max_length, m.decimals)
            rows.append(rec)
    else:
        rec = {"Row": DATA_START_ROW}
        for m in all_cols:
            if m.scope == "line_item":
                rec[f"{m.column} | {m.label}"] = ""
                continue
            if m.field_name == "voucher_ref_id" and not multi_line:
                rec[f"{m.column} | {m.label}"] = ""
                continue
            val = validation.coerced_header.get(m.field_name)
            if val is None and effective_header.get(m.field_name):
                val = effective_header.get(m.field_name)
            rec[f"{m.column} | {m.label}"] = _format_preview_value(m.data_type, val, m.max_length, m.decimals)
        rows.append(rec)

    df = pd.DataFrame(rows)
    if only_populated and not df.empty:
        keep_cols = ["Row"] + [c for c in df.columns if c != "Row" and any(str(v).strip() != "" for v in df[c])]
        df = df[keep_cols]
    return df


def _format_preview_value(data_type: str, val: Any, max_len: Optional[int], decimals: Optional[int]) -> str:
    if val is None:
        return ""
    if data_type == "date" and isinstance(val, date):
        return format_date_mdy(val)
    if data_type == "float" and isinstance(val, (int, float)):
        if decimals == 3:
            return f"{float(val):.3f}".rstrip("0").rstrip(".")
        return f"{float(val):.2f}"
    text = str(val).strip()
    if data_type == "string" and max_len and len(text) > max_len:
        return text[:max_len]
    return text


def _render_warnings_panel(validation: ValidationResult, auto_due_applied: bool, due_date_val: str) -> None:
    """Render grouped real-time validation warnings at the end of Section 1."""
    st.markdown("#### Validation Warnings")
    if auto_due_applied:
        st.info(
            f"Due Date is blank; defaulting to Invoice Date + 30 days (`{due_date_val}`) on export."
        )

    if not validation.has_any_warnings:
        st.success("All required fields, formats, and length limits passed validation.")
        return

    if validation.missing_required:
        st.error(f"**Missing required fields ({len(validation.missing_required)})**")
        for issue in validation.missing_required:
            st.markdown(f"- `{issue.message}`")

    if validation.type_mismatches:
        st.error(f"**Format / data type mismatches ({len(validation.type_mismatches)})**")
        for issue in validation.type_mismatches:
            st.markdown(
                f"- **`{issue.cell_ref}`** ({issue.label}): current value `{issue.current_value}` — "
                f"expected `{issue.expected_type}`"
            )

    if validation.length_warnings:
        st.warning(f"**Max-length warnings ({len(validation.length_warnings)})**")
        for issue in validation.length_warnings:
            st.markdown(f"- {issue.message}")

    if validation.business_warnings:
        st.warning(f"**Cross-check warnings ({len(validation.business_warnings)})**")
        for issue in validation.business_warnings:
            st.markdown(f"- {issue.message}")


def _render_header_field(
    field_name: str,
    hdr: dict[str, str],
    nonce: int,
    vendors: list[VendorRecord],
    meta: dict[str, Any],
    show_vendor_picker: bool = True,
) -> None:
    """Render a single header field without Excel cell refs, keeping format/regex requirements."""
    if field_name == "vendor_no":
        hdr["vendor_no"] = st.text_input(
            "* Vendor No (1–10 chars, required)",
            value=hdr.get("vendor_no", ""),
            key=f"vendor_no_{nonce}",
            help="Matched from vendor database (max 10 characters).",
        )
        if show_vendor_picker and vendors:
            vendor_options = ["— Select from vendor list —"] + [v.display_label for v in vendors]
            picked = st.selectbox(
                "Lookup Vendor",
                options=vendor_options,
                index=0,
                key=f"vendor_picker_{nonce}",
            )
            if picked != vendor_options[0]:
                chosen_no = picked.split(" — ", 1)[0].strip()
                if chosen_no != hdr.get("vendor_no"):
                    hdr["vendor_no"] = chosen_no
                    st.session_state.widget_nonce += 1
                    st.rerun()
        if meta.get("vendor_name") or meta.get("customer_account"):
            acct = f" | Acct: `{meta['customer_account']}`" if meta.get("customer_account") else ""
            st.caption(f"**PDF Vendor:** {meta.get('vendor_name') or '(not found)'}{acct}")
        if meta.get("vendor_matches"):
            top = meta["vendor_matches"][0]
            st.caption(f"**Best Match:** `{top.vendor.vendor_no}` — {top.vendor.name} (*{top.confidence}*: {top.reason})")
        return

    if field_name == "multi_line":
        cur = hdr.get("multi_line", "N")
        choice = st.radio(
            "Entry Mode (Y/N)",
            options=["N", "Y"],
            format_func=lambda x: "Single total row (N)" if x == "N" else "Line by line (Y)",
            index=0 if cur != "Y" else 1,
            horizontal=True,
            key=f"multi_line_{nonce}",
        )
        if choice != hdr.get("multi_line"):
            hdr["multi_line"] = choice
            if choice == "Y" and not hdr.get("voucher_ref_id") and hdr.get("invoice_no"):
                hdr["voucher_ref_id"] = hdr["invoice_no"]
            st.rerun()
        return

    if field_name == "invoice_no":
        hdr["invoice_no"] = st.text_input(
            "Invoice No (max 30 chars)",
            value=hdr.get("invoice_no", ""),
            key=f"invoice_no_{nonce}",
        )
        return

    if field_name == "invoice_date":
        hdr["invoice_date"] = st.text_input(
            "* Invoice Date (m/d/yyyy, required)",
            value=hdr.get("invoice_date", ""),
            placeholder="12/17/2026",
            key=f"invoice_date_{nonce}",
            help="Regex format: ^(0?[1-9]|1[0-2])/(0?[1-9]|[12]\\d|3[01])/\\d{4}$",
        )
        return

    if field_name == "transaction_date":
        hdr["transaction_date"] = st.text_input(
            "* Transaction Date (m/d/yyyy, required)",
            value=hdr.get("transaction_date", ""),
            placeholder="12/17/2026",
            key=f"transaction_date_{nonce}",
            help="Defaults to Invoice Date. Format: m/d/yyyy.",
        )
        return

    if field_name == "due_date":
        due_hint = " (defaulted +30d)" if meta.get("due_date_is_default") else ""
        hdr["due_date"] = st.text_input(
            f"Due Date (m/d/yyyy){due_hint}",
            value=hdr.get("due_date", ""),
            placeholder="1/16/2027",
            key=f"due_date_{nonce}",
            help="Format: m/d/yyyy. Defaults to Invoice Date + 30 days if blank.",
        )
        return

    if field_name == "header_amount":
        hdr["header_amount"] = st.text_input(
            "* $ Header Amount (numeric, e.g. 89.60, required)",
            value=hdr.get("header_amount", ""),
            placeholder="89.60",
            key=f"header_amount_{nonce}",
            help="Decimal currency value; negative amounts auto-select Voucher Type 'C'.",
        )
        parsed_amt, amt_err = coerce_value(hdr["header_amount"], "float", 2)
        if amt_err is None and parsed_amt is not None:
            new_sign = -1 if parsed_amt < 0 else 1
            if new_sign != st.session_state.last_amount_sign:
                st.session_state.last_amount_sign = new_sign
                if new_sign < 0 and hdr.get("voucher_type", "R") == "R":
                    hdr["voucher_type"] = "C"
                    st.session_state.widget_nonce += 1
                    st.rerun()
                elif new_sign > 0 and hdr.get("voucher_type") == "C":
                    hdr["voucher_type"] = "R"
                    st.session_state.widget_nonce += 1
                    st.rerun()
        return

    if field_name == "voucher_type":
        vt_opts = ["R", "C", "P"]
        vt_cur = hdr.get("voucher_type", "R").upper()
        vt_idx = vt_opts.index(vt_cur) if vt_cur in vt_opts else 0
        hdr["voucher_type"] = st.selectbox(
            "Voucher Type (R / C / P)",
            options=vt_opts,
            index=vt_idx,
            format_func=lambda x: {"R": "R — Regular", "C": "C — Credit", "P": "P — Prepaid"}[x],
            key=f"voucher_type_{nonce}",
            help="Allowed values: R, C, or P. Defaults to R (C when negative).",
        )
        return

    if field_name == "gl_expense":
        hdr["gl_expense"] = st.text_input(
            "* G/L Expense (digits only, max 10, required)",
            value=hdr.get("gl_expense", ""),
            placeholder="e.g. 5010",
            key=f"gl_expense_{nonce}",
            help="Integer digits only (regex: ^\\d{1,10}$).",
        )
        return

    if field_name == "job_no":
        hdr["job_no"] = st.text_input(
            "Job No / PO No (max 10 chars)",
            value=hdr.get("job_no", ""),
            placeholder="e.g. R26-144",
            key=f"job_no_{nonce}",
            help="Mapped from PDF Purchase Order (PO No). Ship To is not copied.",
        )
        return

    if field_name == "invoice_description":
        hdr["invoice_description"] = st.text_input(
            "Invoice Description (max 30 chars)",
            value=hdr.get("invoice_description", ""),
            key=f"invoice_description_{nonce}",
        )
        desc_len = len(hdr["invoice_description"].strip())
        if desc_len > 30:
            st.caption(f":orange[Length {desc_len}/30 — truncated to `{hdr['invoice_description'].strip()[:30]}` on export.]")
        else:
            st.caption(f"Length: {desc_len}/30")
        return

    if field_name == "voucher_ref_id":
        req_mark = "* " if hdr.get("multi_line") == "Y" else ""
        hdr["voucher_ref_id"] = st.text_input(
            f"{req_mark}Voucher Reference ID (max 20 chars)",
            value=hdr.get("voucher_ref_id", ""),
            disabled=(hdr.get("multi_line") == "N"),
            key=f"voucher_ref_id_{nonce}",
            help="Required when Entry Mode is Line by line (Y).",
        )
        return

    # Fallback renderer for any optional template field
    mapping = MAPPINGS_BY_NAME.get(field_name)
    if mapping is None:
        return
    constraint_bits = [mapping.data_type]
    if mapping.max_length:
        constraint_bits.append(f"max {mapping.max_length}")
    if mapping.allowed_values:
        constraint_bits.append("/".join(mapping.allowed_values))
    label = f"{mapping.label} ({', '.join(constraint_bits)})"
    if mapping.allowed_values:
        opts = [""] + list(mapping.allowed_values)
        cur_v = str(hdr.get(field_name, "")).upper()
        o_idx = opts.index(cur_v) if cur_v in opts else 0
        hdr[field_name] = st.selectbox(label, options=opts, index=o_idx, key=f"opt_{field_name}_{nonce}")
    else:
        hdr[field_name] = st.text_input(
            label,
            value=str(hdr.get(field_name, "")),
            key=f"opt_{field_name}_{nonce}",
            help=mapping.notes or None,
        )


def _sync_widget_values_into_header(hdr: dict[str, Any], nonce: int) -> None:
    """Pull current widget state into `hdr` before Section 1 validation runs.

    Ensures warnings at the end of Section 1 update instantaneously on the
    same rerun after the user edits any Section 2 input.
    """
    for mapping in FIELD_MAPPINGS:
        if mapping.scope == "line_item":
            continue
        for key in (f"{mapping.field_name}_{nonce}", f"opt_{mapping.field_name}_{nonce}"):
            if key in st.session_state:
                hdr[mapping.field_name] = st.session_state[key]


def main() -> None:
    # 0. Login portal via st.login()
    display_user = _enforce_login_portal()
    _init_session_state()

    # Sync any just-edited Section 2 widgets before Section 1 validates
    _sync_widget_values_into_header(st.session_state.header, st.session_state.widget_nonce)

    # Load vendors & AP template from Supabase (with graceful local fallback)
    local_v_mtime = DEFAULT_VENDOR_LIST_PATH.stat().st_mtime if DEFAULT_VENDOR_LIST_PATH.is_file() else 0.0
    local_t_mtime = DEFAULT_TEMPLATE_PATH.stat().st_mtime if DEFAULT_TEMPLATE_PATH.is_file() else 0.0
    cb = st.session_state.supabase_cache_buster

    vendors, vendor_source = _cached_load_vendors(cb, local_v_mtime)
    template_bytes, template_name, template_source = _cached_load_template(cb, local_t_mtime)
    template_has_vba = has_vba_project(template_bytes) if template_bytes else False

    # --- Top Bar: Title, Mode Toggle, Auth Controls ---
    top_l, top_m, top_r = st.columns([2.6, 1.3, 1.1])
    with top_l:
        st.title("AP Invoice PDF → Excel (`.xlsm`)")
    with top_m:
        mode = st.radio(
            "View Mode",
            options=["Basic", "Advanced"],
            index=0 if st.session_state.app_mode == "Basic" else 1,
            horizontal=True,
            key="mode_toggle",
            help="Basic shows only fields that still need attention. Advanced allows editing all values and adding/removing rows.",
        )
        st.session_state.app_mode = mode
    with top_r:
        if display_user:
            st.caption(f"Signed in as **{display_user}**")
        if st.button("Log out", width="stretch", on_click=_logout_user):
            pass

    meta = st.session_state.parsed_meta
    hdr = st.session_state.header
    nonce = st.session_state.widget_nonce

    # =========================================================================
    # SECTION 1: Upload Invoice PDF (+ Source Status + Validation Warnings)
    # =========================================================================
    st.divider()
    st.subheader("1. Upload Invoice PDF")

    up_col, btn_col, status_col = st.columns([2.6, 1.1, 2.0])
    with up_col:
        uploaded_pdf = st.file_uploader(
            "Upload a PDF invoice (optional — or leave empty to enter manually)",
            type=["pdf"],
        )
    with btn_col:
        st.write("")
        if st.button("Start Blank / Reset", width="stretch"):
            _reset_to_blank()
            st.rerun()
        if st.button("Refresh Supabase", width="stretch"):
            st.session_state.supabase_cache_buster += 1
            st.rerun()
    with status_col:
        v_icon = "🟢" if vendor_source.source == "supabase" else ("🟡" if vendor_source.source == "local" else "🔴")
        t_icon = "🟢" if template_source.source == "supabase" else ("🟡" if template_source.source == "local" else "🔴")
        vba_txt = "VBA macros OK" if template_has_vba else "no VBA"
        st.caption(f"{v_icon} **Vendors ({len(vendors)}):** {vendor_source.label}")
        st.caption(f"{t_icon} **Template:** {template_source.label} · {vba_txt}")
        if vendor_source.source == "local" and vendor_source.error:
            st.caption(f":orange[Supabase fallback active — {vendor_source.error}]")

    # Process newly uploaded PDF cleanly
    if uploaded_pdf is not None:
        pdf_bytes = uploaded_pdf.getvalue()
        sig = f"{uploaded_pdf.name}:{len(pdf_bytes)}:{hashlib.sha256(pdf_bytes).hexdigest()[:12]}"
        if st.session_state.source_sig != sig:
            with st.spinner("Extracting invoice details from PDF..."):
                parsed = parse_invoice_pdf(pdf_bytes, vendors=vendors)
            _apply_parsed_invoice(parsed, sig)
            st.rerun()

    if meta["raw_text"]:
        with st.expander("Raw Extracted PDF Text (for cross-checking)", expanded=False):
            st.code(meta["raw_text"], language="text")

    if meta["extraction_notes"]:
        with st.expander("Extraction & Auto-Fill Notes", expanded=False):
            for note in meta["extraction_notes"]:
                st.info(note)

    # Compute current line items & run validation early so warnings appear at END of Section 1
    line_item_dicts = _df_to_line_dicts(st.session_state.line_items_df)
    effective_header, auto_due_applied = _compute_effective_header(hdr)
    validation = validate_invoice(effective_header, line_item_dicts, start_row=DATA_START_ROW)
    needs_header_fields, line_items_need_attention = _needs_attention_fields(validation)

    # Section 1 ends with Validation Warnings (moved from old Section 4)
    _render_warnings_panel(validation, auto_due_applied, str(effective_header.get("due_date") or ""))

    # =========================================================================
    # SECTION 2: Invoice Header (no cell refs, keep format/regex, no Prediction)
    # =========================================================================
    st.divider()
    st.subheader("2. Review & Edit Invoice Header")

    if mode == "Basic":
        if not needs_header_fields:
            st.success(
                "All required header fields are filled and valid. "
                "Switch to **Advanced** mode above if you want to edit extracted values."
            )
        else:
            st.caption("Basic mode shows only fields that still need to be filled or fixed.")
            ordered_core = [
                "multi_line",
                "vendor_no",
                "invoice_no",
                "invoice_date",
                "transaction_date",
                "due_date",
                "header_amount",
                "voucher_type",
                "gl_expense",
                "job_no",
                "invoice_description",
                "voucher_ref_id",
            ]
            fields_to_show = [f for f in ordered_core if f in needs_header_fields]
            # Include any optional field that has a validation warning
            for f in sorted(needs_header_fields):
                if f not in fields_to_show:
                    fields_to_show.append(f)

            cols = st.columns(min(2, max(1, len(fields_to_show))))
            for idx, fname in enumerate(fields_to_show):
                with cols[idx % len(cols)]:
                    _render_header_field(fname, hdr, nonce, vendors, meta, show_vendor_picker=True)
    else:
        # Advanced Mode: full editable header form
        _render_header_field("multi_line", hdr, nonce, vendors, meta)

        v_c1, v_c2 = st.columns([2.0, 2.0])
        with v_c1:
            hdr["vendor_no"] = st.text_input(
                "* Vendor No (1–10 chars, required)",
                value=hdr.get("vendor_no", ""),
                key=f"vendor_no_{nonce}",
                help="Matched from vendor database (max 10 characters).",
            )
            if meta.get("vendor_name") or meta.get("customer_account"):
                acct = f" | Acct: `{meta['customer_account']}`" if meta.get("customer_account") else ""
                st.caption(f"**PDF Vendor:** {meta.get('vendor_name') or '(not found)'}{acct}")
            if meta.get("vendor_matches"):
                top = meta["vendor_matches"][0]
                st.caption(f"**Best Match:** `{top.vendor.vendor_no}` — {top.vendor.name} (*{top.confidence}*: {top.reason})")
        with v_c2:
            if vendors:
                vendor_options = ["— Select from vendor list —"] + [v.display_label for v in vendors]
                picked = st.selectbox(
                    "Lookup Vendor",
                    options=vendor_options,
                    index=0,
                    key=f"vendor_picker_{nonce}",
                )
                if picked != vendor_options[0]:
                    chosen_no = picked.split(" — ", 1)[0].strip()
                    if chosen_no != hdr.get("vendor_no"):
                        hdr["vendor_no"] = chosen_no
                        st.session_state.widget_nonce += 1
                        st.rerun()

        r1c1, r1c2, r1c3, r1c4 = st.columns(4)
        with r1c1:
            _render_header_field("invoice_no", hdr, nonce, vendors, meta)
        with r1c2:
            _render_header_field("invoice_date", hdr, nonce, vendors, meta)
        with r1c3:
            _render_header_field("transaction_date", hdr, nonce, vendors, meta)
        with r1c4:
            _render_header_field("due_date", hdr, nonce, vendors, meta)

        r2c1, r2c2, r2c3, r2c4 = st.columns(4)
        with r2c1:
            _render_header_field("header_amount", hdr, nonce, vendors, meta)
        with r2c2:
            _render_header_field("voucher_type", hdr, nonce, vendors, meta)
        with r2c3:
            _render_header_field("gl_expense", hdr, nonce, vendors, meta)
        with r2c4:
            _render_header_field("job_no", hdr, nonce, vendors, meta)

        r3c1, r3c2 = st.columns([2.2, 1.0])
        with r3c1:
            _render_header_field("invoice_description", hdr, nonce, vendors, meta)
        with r3c2:
            _render_header_field("voucher_ref_id", hdr, nonce, vendors, meta)

        with st.expander("Optional / Additional Columns", expanded=False):
            opt_cols = st.columns(4)
            opt_header_fields = [m for m in OPTIONAL_FIELDS if m.scope != "line_item"]
            for idx, mapping in enumerate(opt_header_fields):
                with opt_cols[idx % 4]:
                    _render_header_field(mapping.field_name, hdr, nonce, vendors, meta)

    # Recompute validation if header fields changed on this pass before preview/export
    effective_header, auto_due_applied = _compute_effective_header(hdr)
    validation = validate_invoice(effective_header, line_item_dicts, start_row=DATA_START_ROW)

    # =========================================================================
    # SECTION 3: Line Items (Hidden unless Multi-Line "Y" is active)
    # =========================================================================
    if hdr.get("multi_line") == "Y":
        show_section_3 = (mode == "Advanced") or line_items_need_attention
        if show_section_3:
            st.divider()
            st.subheader("3. Line Items")
            if mode == "Basic":
                st.caption("Basic mode shows line items here because one or more rows need attention.")
            else:
                st.caption("Add, modify, or delete distribution lines below.")

            edited_df = st.data_editor(
                st.session_state.line_items_df,
                num_rows="dynamic" if mode == "Advanced" else "fixed",
                width="stretch",
                key=f"line_editor_{nonce}",
                column_config={
                    "SKU": st.column_config.TextColumn("SKU", width="small"),
                    "Description": st.column_config.TextColumn("Description (max 30 chars)", width="large"),
                    "Qty": st.column_config.TextColumn("Qty (numeric)", width="small"),
                    "UOM": st.column_config.TextColumn("UOM", width="small"),
                    "Unit Price": st.column_config.TextColumn("Unit Price", width="small"),
                    "Ext Amount": st.column_config.TextColumn("Ext Amount (numeric)", width="small"),
                    "Equipment No": st.column_config.TextColumn("Equip No (max 10)", width="small"),
                    "Service Code": st.column_config.TextColumn("Svc Code (max 10)", width="small"),
                },
            )
            if not edited_df.equals(st.session_state.line_items_df):
                st.session_state.line_items_df = edited_df
            line_item_dicts = _df_to_line_dicts(edited_df)

            if line_item_dicts:
                ext_vals = []
                for d in line_item_dicts:
                    v, e = coerce_value(d.get("distribution_amount"), "float", 2)
                    if e is None and v is not None:
                        ext_vals.append(v)
                if ext_vals:
                    st.caption(f"Line items sum (`Ext Amount`): **${sum(ext_vals):,.2f}** ({len(line_item_dicts)} row(s))")

            # Re-validate after edits to line items
            validation = validate_invoice(effective_header, line_item_dicts, start_row=DATA_START_ROW)

    # =========================================================================
    # EXPORT SECTION: Preview of Filled Template + Download .xlsm
    # =========================================================================
    st.divider()
    export_heading = "4. Export Filled `.xlsm` Copy" if hdr.get("multi_line") == "Y" else "3. Export Filled `.xlsm` Copy"
    st.subheader(export_heading)

    # Always-visible preview of the filled Basic Invoice template
    st.markdown(f"**Preview of Filled Template (`{TARGET_SHEET}`, Row {DATA_START_ROW}+)**")
    only_populated = st.toggle("Show populated columns only", value=True, key="preview_populated_only")
    preview_df = _build_template_preview_df(hdr, effective_header, validation, only_populated=only_populated)
    st.dataframe(preview_df, width="stretch", hide_index=True)

    if template_bytes is None:
        st.error(f"Cannot export because no `.xlsm` template could be loaded (`{template_name}`).")
        return

    allow_override = False
    if validation.has_blocking_issues:
        allow_override = st.checkbox(
            "Download anyway despite warnings",
            value=False,
            help="Check this box to export the .xlsm copy even with missing required fields or format mismatches.",
        )

    can_download = (not validation.has_blocking_issues) or allow_override
    if can_download:
        export_header: dict[str, Any] = {}
        for k, v in validation.coerced_header.items():
            if v is not None:
                export_header[k] = v
            elif allow_override and effective_header.get(k):
                export_header[k] = effective_header[k]

        export_lines: list[dict[str, Any]] = []
        if hdr.get("multi_line") == "Y":
            for idx, raw_line in enumerate(line_item_dicts):
                coerced_l = validation.coerced_lines[idx] if idx < len(validation.coerced_lines) else {}
                out_l: dict[str, Any] = {}
                for k, v in coerced_l.items():
                    if v is not None:
                        out_l[k] = v
                    elif allow_override and raw_line.get(k):
                        out_l[k] = raw_line[k]
                export_lines.append(out_l)

        try:
            xlsm_bytes, export_report = export_to_xlsm_bytes(
                header_values=export_header,
                line_items=export_lines,
                template_bytes=template_bytes,
                start_row=DATA_START_ROW,
            )
            inv_tag = _safe_filename(effective_header.get("invoice_no") or effective_header.get("invoice_date") or "filled")
            out_filename = f"AP_Invoice_{inv_tag}.xlsm"

            st.download_button(
                label=f"Download {out_filename}",
                data=xlsm_bytes,
                file_name=out_filename,
                mime=XLSM_MIME_TYPE,
                type="primary",
                width="content",
            )

            vba_msg = "VBA macros preserved (`xl/vbaProject.bin` verified)." if export_report.output_has_vba else "No VBA macros present in output."
            st.caption(
                f"Ready: {export_report.rows_written} row(s), {len(export_report.cells_written)} cell(s) written to `{TARGET_SHEET}` "
                f"from `{template_name}`. {vba_msg} Source template is untouched."
            )
            for fw in export_report.formula_warnings:
                st.warning(fw)
        except Exception as exc:
            st.error(f"Export failed: {exc}")
    else:
        st.info("Fix the warnings at the end of Section 1 — or check **Download anyway despite warnings** — to enable export.")


if __name__ == "__main__":
    main()
