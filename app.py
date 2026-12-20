"""Streamlit web application: Invoice PDF(s) -> AP - Template.xlsm (Foundation Software AP Import).

Features:
- Username & password login portal configured via `.streamlit/secrets.toml`
- Supabase database (vendors) + Storage bucket (AP - Template.xlsm) with local fallback
- Multi-page PDF parsing (groups consecutive pages sharing an Invoice No) and multi-PDF upload
  with one separate exported `AP_Invoice_<pdf_stem>.xlsm` file per PDF
- Automatic non-destructive Y <-> N conversion per invoice (plus Set All Y / Set All N)
- Voucher Reference ID (column C) intentionally omitted from UI, validation, preview, and export
- Main-page PDF uploader (no left sidebar) + validation warnings at end of Section 1
- Basic mode (shows only invoices/fields needing attention) & Advanced mode (full editing)
- Section 3 (Line Items) hidden unless Multi-Line ('Y') is active for that invoice
- Filled template preview inside the Export section + macro-safe .xlsm download

Run with:
    conda activate ap-template
    streamlit run app.py
"""

from __future__ import annotations

from datetime import date, timedelta
import hashlib
import hmac
from pathlib import Path
import re
import secrets
from typing import Any, Optional

import pandas as pd
import streamlit as st

from excel_exporter import export_invoices_to_xlsm_bytes, has_vba_project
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
from pdf_parser import ParsedInvoice, derive_div_1_from_po, parse_invoices_pdf
from supabase_store import (
    LoadResult,
    create_app_user_in_supabase,
    delete_app_user_in_supabase,
    fetch_app_users_from_supabase,
    get_supabase_config,
    load_template_with_fallback,
    load_vendors_with_fallback,
    update_app_user_password_in_supabase,
)
from validator import (
    BatchValidationResult,
    ValidationResult,
    coerce_value,
    validate_invoice_batch,
)
from vendor_lookup import VendorRecord

st.set_page_config(
    page_title="AP Invoice PDF → Excel (.xlsm)",
    page_icon="🧾",
    layout="wide",
    initial_sidebar_state="collapsed",
)

# --- Auth Helpers (Simple Username & Password) ---


_USERNAME_RE = re.compile(r"^[A-Za-z0-9_.\-@]{3,50}$")


def _hash_password(plain_password: str) -> str:
    """Create a salted PBKDF2-SHA256 password hash string."""
    salt = secrets.token_hex(16)
    digest = hashlib.pbkdf2_hmac("sha256", plain_password.encode("utf-8"), bytes.fromhex(salt), 260_000).hex()
    return f"pbkdf2_sha256${salt}${digest}"


def _load_app_users() -> dict[str, str]:
    """Load `username -> password_or_hash` from Supabase `app_users` and `.streamlit/secrets.toml`."""
    users: dict[str, str] = {}

    # 1. Local secrets.toml accounts
    try:
        if hasattr(st, "secrets") and "app_auth" in st.secrets:
            cfg = st.secrets["app_auth"]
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
    except Exception:
        pass

    # 2. Supabase `app_users` accounts (created via Create Account tab)
    try:
        sb_users = fetch_app_users_from_supabase()
        users.update(sb_users)
    except Exception:
        pass

    return users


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


def _render_account_popover(username: str) -> None:
    """Compact Account popover offering Change Password and Delete Account."""
    with st.popover("Account", width="stretch"):
        sb_users: dict[str, str] = {}
        try:
            if get_supabase_config() is not None:
                sb_users = fetch_app_users_from_supabase()
        except Exception:
            sb_users = {}

        if username not in sb_users:
            st.info(
                "This account is managed in `.streamlit/secrets.toml` (not Supabase `app_users`). "
                "Update or remove it there to change its password or delete it."
            )
            return

        chg_tab, del_tab = st.tabs(["Change Password", "Delete Account"])

        with chg_tab:
            with st.form("change_password_form", clear_on_submit=True):
                cur_pw = st.text_input("Current password", type="password", autocomplete="current-password")
                new_pw = st.text_input("New password (min 6 chars)", type="password", autocomplete="new-password")
                conf_pw = st.text_input("Confirm new password", type="password", autocomplete="new-password")
                chg_submit = st.form_submit_button("Update Password", type="primary", width="stretch")

            if chg_submit:
                if not _verify_password(cur_pw, sb_users[username]):
                    st.error("Current password is incorrect.")
                elif len(new_pw) < 6:
                    st.error("New password must be at least 6 characters long.")
                elif new_pw != conf_pw:
                    st.error("New passwords do not match.")
                elif _verify_password(new_pw, sb_users[username]):
                    st.error("New password must be different from your current password.")
                else:
                    try:
                        update_app_user_password_in_supabase(username, _hash_password(new_pw))
                        st.success("Password updated.")
                    except Exception as exc:
                        st.error(f"Could not update password: {exc}")

        with del_tab:
            st.warning("Deleting your account is permanent and signs you out immediately.")
            with st.form("delete_account_form", clear_on_submit=False):
                del_pw = st.text_input("Confirm password", type="password", autocomplete="current-password")
                del_confirm = st.checkbox("I understand this permanently deletes my account")
                del_submit = st.form_submit_button("Delete Account", type="primary", width="stretch")

            if del_submit:
                if not del_confirm:
                    st.error("Check the confirmation box to delete your account.")
                elif not _verify_password(del_pw, sb_users[username]):
                    st.error("Password is incorrect.")
                else:
                    try:
                        delete_app_user_in_supabase(username)
                        _logout_user()
                        st.rerun()
                    except Exception as exc:
                        st.error(f"Could not delete account: {exc}")


def _enforce_login_portal() -> Optional[str]:
    """Gate access behind a simple Sign In / Create Account portal."""
    current_user = st.session_state.get("authenticated_user")
    if current_user:
        return str(current_user)

    users = _load_app_users()
    sb_configured = get_supabase_config() is not None

    _, center, _ = st.columns([1, 1.6, 1])
    with center:
        st.title("🔐 AP Invoice Portal")
        sign_in_tab, create_tab = st.tabs(["Sign In", "Create Account"])

        with sign_in_tab:
            st.write("Enter your username and password to access the app.")
            if not users:
                st.info("No accounts exist yet — use the **Create Account** tab to register.")
            else:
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

        with create_tab:
            st.write("Create a new account to access the app.")
            if not sb_configured:
                st.warning(
                    "Supabase is not configured in `.streamlit/secrets.toml`. "
                    "Add `[supabase]` `url` and `key` to enable persistent account creation."
                )
            else:
                with st.form("create_account_form", clear_on_submit=False):
                    new_user = st.text_input(
                        "New Username (3–50 chars)",
                        help="Letters, numbers, underscores, dots, hyphens, or @.",
                        autocomplete="username",
                    )
                    new_pass = st.text_input("Password (min 6 chars)", type="password", autocomplete="new-password")
                    confirm_pass = st.text_input("Confirm Password", type="password", autocomplete="new-password")
                    create_submitted = st.form_submit_button("Create Account", type="primary", width="stretch")

                if create_submitted:
                    u_clean = new_user.strip()
                    if not _USERNAME_RE.match(u_clean):
                        st.error("Username must be 3–50 characters using letters, numbers, `_`, `.`, `-`, or `@`.")
                    elif u_clean in users:
                        st.error(f"Username `{u_clean}` already exists. Choose a different username.")
                    elif len(new_pass) < 6:
                        st.error("Password must be at least 6 characters long.")
                    elif new_pass != confirm_pass:
                        st.error("Passwords do not match.")
                    else:
                        try:
                            create_app_user_in_supabase(u_clean, _hash_password(new_pass))
                            st.session_state.authenticated_user = u_clean
                            st.success(f"Account `{u_clean}` created! Signing you in...")
                            st.rerun()
                        except Exception as exc:
                            st.error(f"Could not create account: {exc}")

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


# --- Data & State Helpers ---

_HEADER_KEYS = [m.field_name for m in FIELD_MAPPINGS if m.scope in ("header", "both") and m.field_name != "voucher_ref_id"]


def _empty_header_state() -> dict[str, str]:
    state = {k: "" for k in _HEADER_KEYS}
    state["multi_line"] = "N"
    state["voucher_type"] = "R"
    state["cost_code_no"] = "1"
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


def _format_num_str(value: Any, decimals: int = 2) -> str:
    if value is None:
        return ""
    if decimals == 2:
        return f"{float(value):.2f}"
    return f"{float(value):.{decimals}f}".rstrip("0").rstrip(".")


def _safe_filename(raw: str) -> str:
    cleaned = re.sub(r"[^A-Za-z0-9._-]+", "_", (raw or "").strip()).strip("_")
    return cleaned or "invoice"


def _invoice_label(inv: dict[str, Any], idx: int) -> str:
    inv_no = str(inv["header"].get("invoice_no") or "").strip()
    pages = inv["meta"].get("page_numbers") or []
    pg_str = (
        f"p. {pages[0]}"
        if len(pages) == 1
        else (f"pp. {pages[0]}–{pages[-1]}" if len(pages) > 1 else "")
    )
    base = f"Invoice {inv_no}" if inv_no else f"Entry {idx + 1} (no Invoice No)"
    return f"{base} ({pg_str})" if pg_str else base


def _build_invoice_entry(parsed: ParsedInvoice, idx: int) -> dict[str, Any]:
    hdr = _empty_header_state()
    hdr["multi_line"] = getattr(parsed, "predicted_multi_line", "N")
    hdr["vendor_no"] = getattr(parsed, "matched_vendor_no", "")
    hdr["invoice_date"] = format_date_mdy(getattr(parsed, "invoice_date", None))
    hdr["transaction_date"] = format_date_mdy(getattr(parsed, "invoice_date", None))
    hdr["header_amount"] = _format_num_str(getattr(parsed, "total_amount", None), 2)
    hdr["invoice_description"] = getattr(parsed, "invoice_description", "")
    hdr["invoice_no"] = getattr(parsed, "invoice_no", "")
    hdr["due_date"] = format_date_mdy(getattr(parsed, "due_date", None))
    hdr["voucher_type"] = getattr(parsed, "voucher_type", "R")
    # PDF Purchase Order maps to both PO/Sub No (L) and Job No (AA); Div 1 derived from PO prefix.
    po_val = getattr(parsed, "po_no", "")
    hdr["po_sub_no"] = po_val
    hdr["job_no"] = po_val
    hdr["div_1"] = getattr(parsed, "div_1", "") or derive_div_1_from_po(po_val)
    hdr["cost_code_no"] = getattr(parsed, "cost_code_no", "1") or "1"
    hdr["terms_no"] = getattr(parsed, "terms_no", "")
    retainage = getattr(parsed, "retainage_amount", None)
    hdr["retainage_amount"] = _format_num_str(retainage, 2) if retainage is not None else ""
    hdr["discount_date"] = format_date_mdy(getattr(parsed, "discount_date", None))
    disc_amt = getattr(parsed, "discount_amount", None)
    hdr["discount_amount"] = _format_num_str(disc_amt, 2) if disc_amt is not None else ""
    hdr["payment_type"] = getattr(parsed, "payment_type", "")
    hdr["check_no"] = getattr(parsed, "check_no", "")
    chk_amt = getattr(parsed, "check_amount", None)
    hdr["check_amount"] = _format_num_str(chk_amt, 2) if chk_amt is not None else ""
    hdr["check_date"] = format_date_mdy(getattr(parsed, "check_date", None))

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
        for it in getattr(parsed, "line_items", [])
    ]

    total_amt = getattr(parsed, "total_amount", None)
    return {
        "uid": f"inv{idx}",
        "header": hdr,
        "line_items_df": pd.DataFrame(rows) if rows else _blank_lines_df(),
        "meta": {
            "vendor_name": getattr(parsed, "vendor_name", ""),
            "customer_account": getattr(parsed, "customer_account", ""),
            "vendor_phone": getattr(parsed, "vendor_phone", ""),
            "vendor_job_ref": getattr(parsed, "vendor_job_ref", ""),
            "terms": getattr(parsed, "terms", ""),
            "raw_text": getattr(parsed, "raw_text", ""),
            "extraction_notes": list(getattr(parsed, "extraction_notes", [])),
            "vendor_matches": list(getattr(parsed, "vendor_matches", [])),
            "due_date_is_default": getattr(parsed, "due_date_is_default", False),
            "page_numbers": list(getattr(parsed, "page_numbers", [])),
        },
        "last_amount_sign": -1 if (total_amt is not None and total_amt < 0) else 1,
        "nonce": 0,
    }


def _build_blank_document() -> dict[str, Any]:
    return {
        "uid": "blank",
        "filename": "Manual Entry",
        "stem": "manual",
        "invoices": [
            {
                "uid": "inv0",
                "header": _empty_header_state(),
                "line_items_df": _blank_lines_df(),
                "meta": {
                    "vendor_name": "",
                    "customer_account": "",
                    "vendor_phone": "",
                    "terms": "",
                    "raw_text": "",
                    "extraction_notes": [],
                    "vendor_matches": [],
                    "due_date_is_default": False,
                    "page_numbers": [],
                },
                "last_amount_sign": 1,
                "nonce": 0,
            }
        ],
    }


def _init_session_state() -> None:
    if "documents" not in st.session_state:
        st.session_state.documents = {}
    if "blank_doc" not in st.session_state:
        st.session_state.blank_doc = _build_blank_document()
    if "app_mode" not in st.session_state:
        st.session_state.app_mode = "Basic"
    if "supabase_cache_buster" not in st.session_state:
        st.session_state.supabase_cache_buster = 0
    if "doc_counter" not in st.session_state:
        st.session_state.doc_counter = 0
    if "uploader_nonce" not in st.session_state:
        st.session_state.uploader_nonce = 0


def _reset_all() -> None:
    st.session_state.documents = {}
    st.session_state.blank_doc = _build_blank_document()
    st.session_state.uploader_nonce += 1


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


def _convert_invoice_mode(inv: dict[str, Any], new_mode: str) -> None:
    """Automatically convert an invoice between 'Y' (multi-line) and 'N' (single row).

    - N -> Y: expands extracted line items, seeding 1 row from Header Amount if none exist.
    - Y -> N: collapses to 1 summary row while preserving line_items_df in memory.
    Never touches Voucher Reference ID (column C is omitted).
    """
    target = "Y" if str(new_mode).upper() == "Y" else "N"
    inv["header"]["multi_line"] = target
    if target == "Y":
        existing_rows = _df_to_line_dicts(inv["line_items_df"])
        if not existing_rows:
            hdr_amt = str(inv["header"].get("header_amount") or "").strip()
            hdr_desc = str(inv["header"].get("invoice_description") or "").strip()
            inv["line_items_df"] = pd.DataFrame(
                [
                    {
                        "SKU": "",
                        "Description": hdr_desc,
                        "Qty": "1",
                        "UOM": "",
                        "Unit Price": hdr_amt,
                        "Ext Amount": hdr_amt,
                        "Equipment No": "",
                        "Service Code": "",
                    }
                ]
            )
    inv["nonce"] += 1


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


def _set_document_vendor_no(doc: dict[str, Any], new_vendor_no: str, skip_uid: Optional[str] = None) -> None:
    """Propagate Vendor No to every invoice in the same PDF (one vendor per PDF)."""
    cleaned = str(new_vendor_no or "").strip()
    for other in doc["invoices"]:
        if other["header"].get("vendor_no") != cleaned:
            other["header"]["vendor_no"] = cleaned
            if skip_uid is None or other["uid"] != skip_uid:
                other["nonce"] += 1


def _sync_invoice_widgets(doc: dict[str, Any], inv: dict[str, Any]) -> Optional[str]:
    """Pull current widget state into `inv['header']` before Section 1 validates.

    Applies any `multi_line` mode conversion AFTER syncing all other fields so
    bumping `nonce` never drops simultaneous edits on the same rerun.
    Returns the new `vendor_no` if the user changed it on this invoice.
    """
    hdr = inv["header"]
    nonce = inv["nonce"]
    prefix = f"{doc['uid']}_{inv['uid']}"
    pending_multi_line: Optional[str] = None
    changed_vendor_no: Optional[str] = None
    prev_vendor_no = str(hdr.get("vendor_no") or "")
    prev_po_no = str(hdr.get("po_sub_no") or "")
    po_changed = False

    for mapping in FIELD_MAPPINGS:
        if mapping.scope == "line_item" or mapping.field_name == "voucher_ref_id":
            continue
        for key in (f"{prefix}_{mapping.field_name}_{nonce}", f"{prefix}_opt_{mapping.field_name}_{nonce}"):
            if key in st.session_state:
                val = st.session_state[key]
                if mapping.field_name == "multi_line":
                    if str(val).upper() != str(hdr.get("multi_line") or "N").upper():
                        pending_multi_line = str(val).upper()
                elif mapping.field_name == "vendor_no":
                    new_v = str(val or "")
                    hdr["vendor_no"] = new_v
                    if new_v != prev_vendor_no:
                        changed_vendor_no = new_v
                elif mapping.field_name == "po_sub_no":
                    new_po = str(val or "")
                    hdr["po_sub_no"] = new_po
                    if new_po != prev_po_no:
                        po_changed = True
                else:
                    hdr[mapping.field_name] = val

    if po_changed:
        new_po = str(hdr.get("po_sub_no") or "").strip()
        hdr["job_no"] = new_po
        hdr["div_1"] = derive_div_1_from_po(new_po)
        for stale_field in ("job_no", "div_1"):
            st.session_state.pop(f"{prefix}_{stale_field}_{nonce}", None)
            st.session_state.pop(f"{prefix}_opt_{stale_field}_{nonce}", None)

    if pending_multi_line is not None:
        _convert_invoice_mode(inv, pending_multi_line)

    return changed_vendor_no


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


def _build_batch_preview_df(
    invoices: list[dict[str, Any]],
    effective_headers: list[dict[str, Any]],
    batch_validation: BatchValidationResult,
    only_populated: bool = True,
) -> pd.DataFrame:
    """Build a DataFrame previewing all Basic Invoice rows for a PDF (omitting column C)."""
    all_cols = [m for m in FIELD_MAPPINGS if m.field_name != "voucher_ref_id"]
    rows: list[dict[str, Any]] = []

    for inv, eff_hdr, val_res in zip(invoices, effective_headers, batch_validation.results):
        multi_line = str(inv["header"].get("multi_line") or "N").upper() == "Y"
        if multi_line and val_res.coerced_lines:
            raw_lines = _df_to_line_dicts(inv["line_items_df"])
            for idx, lrow in enumerate(val_res.coerced_lines):
                rec: dict[str, Any] = {"Row": val_res.start_row + idx}
                raw_line = raw_lines[idx] if idx < len(raw_lines) else {}
                for m in all_cols:
                    if m.scope == "line_item":
                        val = lrow.get(m.field_name)
                        if val is None and raw_line.get(m.field_name):
                            val = raw_line.get(m.field_name)
                    else:
                        val = val_res.coerced_header.get(m.field_name)
                        if val is None and eff_hdr.get(m.field_name):
                            val = eff_hdr.get(m.field_name)
                    rec[f"{m.column} | {m.label}"] = _format_preview_value(m.data_type, val, m.max_length, m.decimals)
                rows.append(rec)
        else:
            rec = {"Row": val_res.start_row}
            for m in all_cols:
                if m.scope == "line_item":
                    rec[f"{m.column} | {m.label}"] = ""
                    continue
                val = val_res.coerced_header.get(m.field_name)
                if val is None and eff_hdr.get(m.field_name):
                    val = eff_hdr.get(m.field_name)
                rec[f"{m.column} | {m.label}"] = _format_preview_value(m.data_type, val, m.max_length, m.decimals)
            rows.append(rec)

    df = pd.DataFrame(rows)
    if only_populated and not df.empty:
        keep_cols = ["Row"] + [c for c in df.columns if c != "Row" and any(str(v).strip() != "" for v in df[c])]
        df = df[keep_cols]
    return df


def _render_warnings_panel(
    batch_validation: BatchValidationResult,
    auto_due_notices: list[str],
    multi_invoice: bool,
) -> None:
    """Render grouped real-time validation warnings at the end of Section 1."""
    st.markdown("#### Validation Warnings")
    for notice in auto_due_notices:
        st.info(notice)

    if not batch_validation.has_any_warnings:
        st.success("All required fields, formats, and length limits passed validation.")
        return

    def _prefix(res: ValidationResult) -> str:
        return f"**{res.invoice_label}:** " if multi_invoice else ""

    missing = [(res, i) for res in batch_validation.results for i in res.missing_required]
    mismatches = [(res, i) for res in batch_validation.results for i in res.type_mismatches]
    lengths = [(res, i) for res in batch_validation.results for i in res.length_warnings]
    business = [(res, i) for res in batch_validation.results for i in res.business_warnings]

    if missing:
        st.error(f"**Missing required fields ({len(missing)})**")
        for res, issue in missing:
            st.markdown(f"- {_prefix(res)}`{issue.message}`")

    if mismatches:
        st.error(f"**Format / data type mismatches ({len(mismatches)})**")
        for res, issue in mismatches:
            st.markdown(
                f"- {_prefix(res)}**`{issue.cell_ref}`** ({issue.label}): current value `{issue.current_value}` — "
                f"expected `{issue.expected_type}`"
            )

    if lengths:
        st.warning(f"**Max-length warnings ({len(lengths)})**")
        for res, issue in lengths:
            st.markdown(f"- {_prefix(res)}{issue.message}")

    if business:
        st.warning(f"**Cross-check warnings ({len(business)})**")
        for res, issue in business:
            st.markdown(f"- {_prefix(res)}{issue.message}")


def _render_header_field(
    field_name: str,
    doc: dict[str, Any],
    inv: dict[str, Any],
    vendors: list[VendorRecord],
    show_vendor_picker: bool = True,
) -> None:
    """Render a single header field without Excel cell refs, keeping format/regex requirements."""
    doc_uid = doc["uid"]
    hdr = inv["header"]
    meta = inv["meta"]
    nonce = inv["nonce"]
    prefix = f"{doc_uid}_{inv['uid']}"

    if field_name == "voucher_ref_id":
        return

    if field_name == "vendor_no":
        prev_v = str(hdr.get("vendor_no") or "")
        new_v = st.text_input(
            "* Vendor No (1–10 chars, required)",
            value=prev_v,
            key=f"{prefix}_vendor_no_{nonce}",
            help="Matched from vendor database (max 10 characters). Updating applies to all invoices in this PDF.",
        )
        if new_v != prev_v:
            _set_document_vendor_no(doc, new_v, skip_uid=inv["uid"])
            st.rerun()
        if show_vendor_picker and vendors:
            vendor_options = ["— Select from vendor list —"] + [v.display_label for v in vendors]
            picked = st.selectbox(
                "Lookup Vendor",
                options=vendor_options,
                index=0,
                key=f"{prefix}_vendor_picker_{nonce}",
            )
            if picked != vendor_options[0]:
                chosen_no = picked.split(" — ", 1)[0].strip()
                if chosen_no != hdr.get("vendor_no"):
                    _set_document_vendor_no(doc, chosen_no)
                    st.rerun()
        if meta.get("vendor_name") or meta.get("customer_account") or meta.get("vendor_job_ref"):
            extras = []
            if meta.get("customer_account"):
                extras.append(f"Acct: `{meta['customer_account']}`")
            if meta.get("vendor_job_ref"):
                extras.append(f"Job: `{meta['vendor_job_ref']}`")
            suffix = (" | " + " | ".join(extras)) if extras else ""
            st.caption(f"**PDF Vendor:** {meta.get('vendor_name') or '(not found)'}{suffix}")
        if meta.get("vendor_matches"):
            top = meta["vendor_matches"][0]
            st.caption(f"**Best Match:** `{top.vendor.vendor_no}` — {top.vendor.name} (*{top.confidence}*: {top.reason})")
        return

    if field_name == "multi_line":
        cur = str(hdr.get("multi_line") or "N").upper()
        choice = st.radio(
            "Entry Mode (Y/N)",
            options=["N", "Y"],
            format_func=lambda x: "Single total row (N)" if x == "N" else "Line by line (Y)",
            index=0 if cur != "Y" else 1,
            horizontal=True,
            key=f"{prefix}_multi_line_{nonce}",
        )
        if choice != cur:
            _convert_invoice_mode(inv, choice)
            st.rerun()
        return

    if field_name == "invoice_no":
        hdr["invoice_no"] = st.text_input(
            "Invoice No (max 30 chars)",
            value=hdr.get("invoice_no", ""),
            key=f"{prefix}_invoice_no_{nonce}",
        )
        return

    if field_name == "invoice_date":
        hdr["invoice_date"] = st.text_input(
            "* Invoice Date (m/d/yyyy, required)",
            value=hdr.get("invoice_date", ""),
            placeholder="12/17/2026",
            key=f"{prefix}_invoice_date_{nonce}",
            help="Regex format: ^(0?[1-9]|1[0-2])/(0?[1-9]|[12]\\d|3[01])/\\d{4}$",
        )
        return

    if field_name == "transaction_date":
        hdr["transaction_date"] = st.text_input(
            "* Transaction Date (m/d/yyyy, required)",
            value=hdr.get("transaction_date", ""),
            placeholder="12/17/2026",
            key=f"{prefix}_transaction_date_{nonce}",
            help="Defaults to Invoice Date. Format: m/d/yyyy.",
        )
        return

    if field_name == "due_date":
        due_hint = " (defaulted +30d)" if meta.get("due_date_is_default") else ""
        hdr["due_date"] = st.text_input(
            f"Due Date (m/d/yyyy){due_hint}",
            value=hdr.get("due_date", ""),
            placeholder="1/16/2027",
            key=f"{prefix}_due_date_{nonce}",
            help="Format: m/d/yyyy. Defaults to Invoice Date + 30 days if blank.",
        )
        return

    if field_name == "header_amount":
        hdr["header_amount"] = st.text_input(
            "* $ Header Amount (numeric, e.g. 89.60, required)",
            value=hdr.get("header_amount", ""),
            placeholder="89.60",
            key=f"{prefix}_header_amount_{nonce}",
            help="Decimal currency value; negative amounts auto-select Voucher Type 'C'.",
        )
        parsed_amt, amt_err = coerce_value(hdr["header_amount"], "float", 2)
        if amt_err is None and parsed_amt is not None:
            new_sign = -1 if parsed_amt < 0 else 1
            if new_sign != inv["last_amount_sign"]:
                inv["last_amount_sign"] = new_sign
                if new_sign < 0 and hdr.get("voucher_type", "R") == "R":
                    hdr["voucher_type"] = "C"
                    inv["nonce"] += 1
                    st.rerun()
                elif new_sign > 0 and hdr.get("voucher_type") == "C":
                    hdr["voucher_type"] = "R"
                    inv["nonce"] += 1
                    st.rerun()
        return

    if field_name == "voucher_type":
        vt_opts = ["R", "C", "P"]
        vt_cur = str(hdr.get("voucher_type") or "R").upper()
        vt_idx = vt_opts.index(vt_cur) if vt_cur in vt_opts else 0
        hdr["voucher_type"] = st.selectbox(
            "Voucher Type (R / C / P)",
            options=vt_opts,
            index=vt_idx,
            format_func=lambda x: {"R": "R — Regular", "C": "C — Credit", "P": "P — Prepaid"}[x],
            key=f"{prefix}_voucher_type_{nonce}",
            help="Allowed values: R, C, or P. Defaults to R (C when negative).",
        )
        return

    if field_name == "gl_expense":
        hdr["gl_expense"] = st.text_input(
            "G/L Expense (digits only, max 10)",
            value=hdr.get("gl_expense", ""),
            placeholder="e.g. 5010",
            key=f"{prefix}_gl_expense_{nonce}",
            help="Optional integer digits only (regex: ^\\d{1,10}$).",
        )
        return

    if field_name == "po_sub_no":
        hdr["po_sub_no"] = st.text_input(
            "PO/Sub No (max 10 chars)",
            value=hdr.get("po_sub_no", ""),
            placeholder="e.g. R26-144",
            key=f"{prefix}_po_sub_no_{nonce}",
            help="Mapped from PDF Purchase Order (also copied to Job No; sets Div 1: C->1, R->2, O->3, S->4).",
        )
        return

    if field_name == "div_1":
        hdr["div_1"] = st.text_input(
            "Div 1 (digits only, max 8)",
            value=str(hdr.get("div_1", "")),
            placeholder="1–4",
            key=f"{prefix}_div_1_{nonce}",
            help="Auto-set from PO No prefix: C->1, R->2, O->3, S->4.",
        )
        return

    if field_name == "cost_code_no":
        hdr["cost_code_no"] = st.text_input(
            "Cost Code No (max 10 chars)",
            value=str(hdr.get("cost_code_no", "1")),
            placeholder="1",
            key=f"{prefix}_cost_code_no_{nonce}",
            help="Defaults to 1.",
        )
        return

    if field_name == "terms_no":
        terms_help = "Due date or payment term formatted as m/d/yyyy."
        if meta.get("terms"):
            terms_help = f"{terms_help} PDF terms: '{meta['terms']}'."
        hdr["terms_no"] = st.text_input(
            "Terms No (m/d/yyyy)",
            value=hdr.get("terms_no", ""),
            placeholder="1/16/2027",
            key=f"{prefix}_terms_no_{nonce}",
            help=terms_help,
        )
        return

    if field_name == "job_no":
        hdr["job_no"] = st.text_input(
            "Job No (max 10 chars)",
            value=hdr.get("job_no", ""),
            key=f"{prefix}_job_no_{nonce}",
            help="Copied from PDF Purchase Order (PO No).",
        )
        return

    if field_name == "invoice_description":
        hdr["invoice_description"] = st.text_input(
            "Invoice Description (max 30 chars)",
            value=hdr.get("invoice_description", ""),
            key=f"{prefix}_invoice_description_{nonce}",
        )
        desc_len = len(hdr["invoice_description"].strip())
        if desc_len > 30:
            st.caption(f":orange[Length {desc_len}/30 — truncated to `{hdr['invoice_description'].strip()[:30]}` on export.]")
        else:
            st.caption(f"Length: {desc_len}/30")
        return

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
        hdr[field_name] = st.selectbox(label, options=opts, index=o_idx, key=f"{prefix}_opt_{field_name}_{nonce}")
    else:
        hdr[field_name] = st.text_input(
            label,
            value=str(hdr.get(field_name, "")),
            key=f"{prefix}_opt_{field_name}_{nonce}",
            help=mapping.notes or None,
        )


def _render_invoice_line_editor(doc_uid: str, inv: dict[str, Any], mode: str, heading: str) -> None:
    """Render Section 3 line-item editor for a single invoice when multi_line == 'Y'."""
    st.markdown(heading)
    # if mode == "Basic":
    #     st.caption("Basic mode shows line items here because one or more rows need attention.")
    # else:
    #     st.caption("Add, modify, or delete distribution lines below.")

    prefix = f"{doc_uid}_{inv['uid']}"
    edited_df = st.data_editor(
        inv["line_items_df"],
        num_rows="dynamic" if mode == "Advanced" else "fixed",
        width="stretch",
        key=f"{prefix}_line_editor_{inv['nonce']}",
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
    if not edited_df.equals(inv["line_items_df"]):
        inv["line_items_df"] = edited_df

    lines = _df_to_line_dicts(edited_df)
    if lines:
        ext_vals = []
        for d in lines:
            v, e = coerce_value(d.get("distribution_amount"), "float", 2)
            if e is None and v is not None:
                ext_vals.append(v)
        if ext_vals:
            st.caption(f"Line items sum (`Ext Amount`): **${sum(ext_vals):,.2f}** ({len(lines)} row(s))")


def _render_document_panel(
    doc: dict[str, Any],
    mode: str,
    vendors: list[VendorRecord],
    template_bytes: Optional[bytes],
    template_name: str,
) -> None:
    """Render warnings (end of Section 1), Section 2, conditional Section 3, and Export for one PDF."""
    doc_uid = doc["uid"]
    invoices: list[dict[str, Any]] = doc["invoices"]
    multi_invoice = len(invoices) > 1

    # Sync any just-edited widgets before validation runs; propagate Vendor No across PDF
    for inv in invoices:
        updated_vendor = _sync_invoice_widgets(doc, inv)
        if updated_vendor is not None:
            _set_document_vendor_no(doc, updated_vendor, skip_uid=inv["uid"])

    # Combined raw text & extraction notes expanders (end of Section 1)
    combined_raw = "\n\n".join(
        f"=== {_invoice_label(inv, i)} ===\n{inv['meta']['raw_text']}" if multi_invoice else inv["meta"]["raw_text"]
        for i, inv in enumerate(invoices)
        if inv["meta"].get("raw_text")
    )
    if combined_raw:
        with st.expander("Raw Extracted PDF Text (for cross-checking)", expanded=False):
            st.code(combined_raw, language="text")

    all_notes = [
        (f"**{_invoice_label(inv, i)}:** " if multi_invoice else "") + note
        for i, inv in enumerate(invoices)
        for note in inv["meta"].get("extraction_notes", [])
    ]
    if all_notes:
        with st.expander("Extraction & Auto-Fill Notes", expanded=False):
            for note in all_notes:
                st.info(note)

    # Validate batch of unique invoices in this PDF
    def _validate_doc() -> tuple[list[dict[str, Any]], list[str], BatchValidationResult]:
        eff_hdrs: list[dict[str, Any]] = []
        due_notices: list[str] = []
        batch_input: list[tuple[str, dict[str, Any], list[dict[str, Any]]]] = []
        for idx, inv in enumerate(invoices):
            lbl = _invoice_label(inv, idx)
            eff_h, auto_due = _compute_effective_header(inv["header"])
            eff_hdrs.append(eff_h)
            if auto_due:
                pfx = f"{lbl}: " if multi_invoice else ""
                due_notices.append(
                    f"{pfx}Due Date is blank; defaulting to Invoice Date + 30 days (`{eff_h['due_date']}`) on export."
                )
            lines = _df_to_line_dicts(inv["line_items_df"])
            batch_input.append((lbl, eff_h, lines))
        return eff_hdrs, due_notices, validate_invoice_batch(batch_input, start_row=DATA_START_ROW)

    effective_headers, auto_due_notices, batch_validation = _validate_doc()

    # Warnings rendered at END of Section 1 — hidden until a PDF is uploaded
    if doc_uid != "blank":
        _render_warnings_panel(batch_validation, auto_due_notices, multi_invoice)

    # =========================================================================
    # SECTION 2: Review & Edit Invoice Header(s)
    # =========================================================================
    st.divider()
    st.subheader("2. Review & Edit Invoice Header" + ("s" if multi_invoice else ""))

    if multi_invoice:
        bar_l, bar_r1, bar_r2 = st.columns([2.6, 0.9, 0.9])
        with bar_l:
            y_cnt = sum(1 for inv in invoices if str(inv["header"].get("multi_line") or "N").upper() == "Y")
            n_cnt = len(invoices) - y_cnt
            st.caption(f"**{len(invoices)} unique invoice(s)** detected — `{n_cnt}` single-row (N), `{y_cnt}` multi-line (Y).")
        with bar_r1:
            if st.button("Set All to Y", key=f"{doc_uid}_all_y", width="stretch"):
                for inv in invoices:
                    _convert_invoice_mode(inv, "Y")
                st.rerun()
        with bar_r2:
            if st.button("Set All to N", key=f"{doc_uid}_all_n", width="stretch"):
                for inv in invoices:
                    _convert_invoice_mode(inv, "N")
                st.rerun()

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
        "po_sub_no",
        "job_no",
        "div_1",
        "cost_code_no",
        "terms_no",
        "invoice_description",
    ]
    opt_header_fields = [m for m in OPTIONAL_FIELDS if m.scope != "line_item" and m.field_name != "voucher_ref_id"]

    any_basic_shown = False
    for idx, inv in enumerate(invoices):
        val_res = batch_validation.results[idx]
        lbl = _invoice_label(inv, idx)
        needs_fields, line_needs = _needs_attention_fields(val_res)
        is_y = str(inv["header"].get("multi_line") or "N").upper() == "Y"

        if mode == "Basic":
            if not needs_fields and not (is_y and line_needs):
                continue
            any_basic_shown = True
            container_ctx = (
                st.expander(f"⚠️ {lbl} — needs attention", expanded=True)
                if multi_invoice
                else st.container()
            )
            with container_ctx:
                if needs_fields:
                    st.caption("Basic mode shows only fields that still need to be filled or fixed.")
                    fields_to_show = [f for f in ordered_core if f in needs_fields]
                    for f in sorted(needs_fields):
                        if f not in fields_to_show and f != "voucher_ref_id":
                            fields_to_show.append(f)
                    cols = st.columns(min(2, max(1, len(fields_to_show))))
                    for f_i, fname in enumerate(fields_to_show):
                        with cols[f_i % len(cols)]:
                            _render_header_field(fname, doc, inv, vendors, show_vendor_picker=True)
                if is_y and line_needs:
                    _render_invoice_line_editor(doc_uid, inv, mode, "#### Line Items")
        else:
            container_ctx = (
                st.expander(f"{lbl} — Mode: {inv['header'].get('multi_line', 'N')}", expanded=(idx == 0 or val_res.has_any_warnings))
                if multi_invoice
                else st.container()
            )
            with container_ctx:
                _render_header_field("multi_line", doc, inv, vendors)

                v_c1, v_c2 = st.columns([2.0, 2.0])
                with v_c1:
                    _render_header_field("vendor_no", doc, inv, vendors, show_vendor_picker=False)
                with v_c2:
                    if vendors:
                        vendor_options = ["— Select from vendor list —"] + [v.display_label for v in vendors]
                        picked = st.selectbox(
                            "Lookup Vendor",
                            options=vendor_options,
                            index=0,
                            key=f"{doc_uid}_{inv['uid']}_vendor_picker_{inv['nonce']}",
                        )
                        if picked != vendor_options[0]:
                            chosen_no = picked.split(" — ", 1)[0].strip()
                            if chosen_no != inv["header"].get("vendor_no"):
                                _set_document_vendor_no(doc, chosen_no)
                                st.rerun()

                r1c1, r1c2, r1c3, r1c4 = st.columns(4)
                with r1c1:
                    _render_header_field("invoice_no", doc, inv, vendors)
                with r1c2:
                    _render_header_field("invoice_date", doc, inv, vendors)
                with r1c3:
                    _render_header_field("transaction_date", doc, inv, vendors)
                with r1c4:
                    _render_header_field("due_date", doc, inv, vendors)

                r2c1, r2c2, r2c3, r2c4 = st.columns(4)
                with r2c1:
                    _render_header_field("header_amount", doc, inv, vendors)
                with r2c2:
                    _render_header_field("voucher_type", doc, inv, vendors)
                with r2c3:
                    _render_header_field("gl_expense", doc, inv, vendors)
                with r2c4:
                    _render_header_field("po_sub_no", doc, inv, vendors)

                r3c1, r3c2 = st.columns([2.5, 1.5])
                with r3c1:
                    _render_header_field("invoice_description", doc, inv, vendors)
                with r3c2:
                    _render_header_field("terms_no", doc, inv, vendors)

                r4c1, r4c2, r4c3 = st.columns(3)
                with r4c1:
                    _render_header_field("job_no", doc, inv, vendors)
                with r4c2:
                    _render_header_field("div_1", doc, inv, vendors)
                with r4c3:
                    _render_header_field("cost_code_no", doc, inv, vendors)

                with st.expander("Optional / Additional Columns", expanded=False):
                    opt_cols = st.columns(4)
                    for o_i, mapping in enumerate(opt_header_fields):
                        with opt_cols[o_i % 4]:
                            _render_header_field(mapping.field_name, doc, inv, vendors)

                # For multi-invoice PDFs, show Section 3 editor inside the invoice expander only if Y
                if multi_invoice and is_y:
                    _render_invoice_line_editor(doc_uid, inv, mode, "#### Line Items")

    if mode == "Basic" and not any_basic_shown:
        st.success(
            "All required fields across every invoice are filled and valid. "
            "Switch to **Advanced** mode above if you want to edit extracted values or toggle Y/N."
        )

    # Single-invoice PDF: keep standalone Section 3 heading ONLY when Y is active in Advanced mode
    any_y_active = any(str(inv["header"].get("multi_line") or "N").upper() == "Y" for inv in invoices)
    if not multi_invoice and mode == "Advanced" and any_y_active:
        st.divider()
        st.subheader("3. Line Items")
        _render_invoice_line_editor(doc_uid, invoices[0], mode, "")

    # Re-validate after any inline edits before rendering Export Preview & download
    effective_headers, _, batch_validation = _validate_doc()

    # =========================================================================
    # EXPORT SECTION: Preview of Filled Template + Separate .xlsm Download
    # =========================================================================
    st.divider()
    export_heading = (
        "4. Export Filled `.xlsm` Copy"
        if (not multi_invoice and mode == "Advanced" and any_y_active)
        else "3. Export Filled `.xlsm` Copy"
    )
    st.subheader(export_heading)

    out_filename = f"AP_Invoice_{_safe_filename(doc['stem'])}.xlsm"
    st.markdown(f"**Preview of Filled Template (`{TARGET_SHEET}`, Row {DATA_START_ROW}+) → `{out_filename}`**")
    only_populated = st.toggle(
        "Show populated columns only",
        value=True,
        key=f"{doc_uid}_preview_populated_only",
    )
    preview_df = _build_batch_preview_df(invoices, effective_headers, batch_validation, only_populated=only_populated)
    st.dataframe(preview_df, width="stretch", hide_index=True)

    if template_bytes is None:
        st.error(f"Cannot export because no `.xlsm` template could be loaded (`{template_name}`).")
        return

    allow_override = False
    if batch_validation.has_blocking_issues:
        allow_override = st.checkbox(
            "Download anyway despite warnings",
            value=False,
            key=f"{doc_uid}_override_warnings",
            help="Check this box to export the .xlsm copy even with missing required fields or format mismatches.",
        )

    can_download = (not batch_validation.has_blocking_issues) or allow_override
    if can_download:
        export_pairs: list[tuple[dict[str, Any], list[dict[str, Any]]]] = []
        for inv, eff_h, val_res in zip(invoices, effective_headers, batch_validation.results):
            exp_hdr: dict[str, Any] = {}
            for k, v in val_res.coerced_header.items():
                if k == "voucher_ref_id":
                    continue
                if v is not None:
                    exp_hdr[k] = v
                elif allow_override and eff_h.get(k):
                    exp_hdr[k] = eff_h[k]

            exp_lines: list[dict[str, Any]] = []
            if str(inv["header"].get("multi_line") or "N").upper() == "Y":
                raw_lines = _df_to_line_dicts(inv["line_items_df"])
                for l_idx, raw_line in enumerate(raw_lines):
                    coerced_l = val_res.coerced_lines[l_idx] if l_idx < len(val_res.coerced_lines) else {}
                    out_l: dict[str, Any] = {}
                    for k, v in coerced_l.items():
                        if v is not None:
                            out_l[k] = v
                        elif allow_override and raw_line.get(k):
                            out_l[k] = raw_line[k]
                    exp_lines.append(out_l)
            export_pairs.append((exp_hdr, exp_lines))

        try:
            xlsm_bytes, export_report = export_invoices_to_xlsm_bytes(
                invoices=export_pairs,
                template_bytes=template_bytes,
                start_row=DATA_START_ROW,
            )

            st.download_button(
                label=f"Download {out_filename}",
                data=xlsm_bytes,
                file_name=out_filename,
                mime=XLSM_MIME_TYPE,
                type="primary",
                width="content",
                key=f"{doc_uid}_download_btn",
            )

            vba_msg = (
                "VBA macros preserved (`xl/vbaProject.bin` verified)."
                if export_report.output_has_vba
                else "No VBA macros present in output."
            )
            st.caption(
                f"Ready: {len(invoices)} invoice(s), {export_report.rows_written} row(s), "
                f"{len(export_report.cells_written)} cell(s) written to `{TARGET_SHEET}` "
                f"from `{template_name}`. {vba_msg} Source template is untouched."
            )
            for fw in export_report.formula_warnings:
                st.warning(fw)
        except Exception as exc:
            st.error(f"Export failed: {exc}")
    else:
        st.info("Fix the warnings at the end of Section 1 — or check **Download anyway despite warnings** — to enable export.")


def main() -> None:
    # 0. Username & password login portal
    display_user = _enforce_login_portal()
    _init_session_state()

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
            help="Basic shows only fields that still need attention. Advanced allows editing all values, Y/N conversion, and adding/removing rows.",
        )
        st.session_state.app_mode = mode
    with top_r:
        if display_user:
            st.caption(f"Signed in as **{display_user}**")
        acct_col, out_col = st.columns(2)
        with acct_col:
            if display_user:
                _render_account_popover(display_user)
        with out_col:
            st.button("Log out", width="stretch", on_click=_logout_user)

    # =========================================================================
    # SECTION 1: Upload Invoice PDF(s) (+ Source Status)
    # =========================================================================
    st.divider()
    st.subheader("1. Upload Invoice PDF(s)")

    up_col, btn_col, status_col = st.columns([2.6, 1.1, 2.0])
    with up_col:
        uploaded_files = st.file_uploader(
            "Upload one or more PDF invoices (multi-page PDFs supported; each PDF exports its own .xlsm)",
            type=["pdf"],
            accept_multiple_files=True,
            key=f"pdf_uploader_{st.session_state.uploader_nonce}",
        )
    with btn_col:
        st.write("")
        if st.button("Start Blank / Reset", width="stretch"):
            _reset_all()
            st.rerun()
    with status_col:
        v_icon = "🟢" if vendor_source.source == "supabase" else ("🟡" if vendor_source.source == "local" else "🔴")
        t_icon = "🟢" if template_source.source == "supabase" else ("🟡" if template_source.source == "local" else "🔴")
        vba_txt = "VBA macros OK" if template_has_vba else "no VBA"
        st.caption(f"{v_icon} **Vendors ({len(vendors)}):** {vendor_source.label}")
        st.caption(f"{t_icon} **Template:** {template_source.label} · {vba_txt}")
        if vendor_source.source == "local" and vendor_source.error:
            st.caption(f":orange[Supabase fallback active — {vendor_source.error}]")

    # Sync uploaded PDFs into session_state.documents (preserving edits on existing docs)
    current_sigs: list[str] = []
    changed = False
    for uf in uploaded_files or []:
        pdf_bytes = uf.getvalue()
        sig = f"{uf.name}:{len(pdf_bytes)}:{hashlib.sha256(pdf_bytes).hexdigest()[:12]}"
        current_sigs.append(sig)
        if sig not in st.session_state.documents:
            with st.spinner(f"Extracting invoices from {uf.name}..."):
                parsed_list = parse_invoices_pdf(pdf_bytes, vendors=vendors)
            st.session_state.doc_counter += 1
            st.session_state.documents[sig] = {
                "uid": f"doc{st.session_state.doc_counter}",
                "filename": uf.name,
                "stem": Path(uf.name).stem,
                "invoices": [_build_invoice_entry(p, idx) for idx, p in enumerate(parsed_list)],
            }
            changed = True

    # Remove docs no longer in the uploader
    for stale_sig in list(st.session_state.documents.keys()):
        if stale_sig not in current_sigs:
            del st.session_state.documents[stale_sig]
            changed = True

    if changed:
        st.rerun()

    active_docs = [st.session_state.documents[s] for s in current_sigs] if current_sigs else [st.session_state.blank_doc]

    if len(active_docs) == 1:
        _render_document_panel(active_docs[0], mode, vendors, template_bytes, template_name)
    else:
        tab_labels = [d["filename"] for d in active_docs]
        tabs = st.tabs(tab_labels)
        for tab, doc in zip(tabs, active_docs):
            with tab:
                _render_document_panel(doc, mode, vendors, template_bytes, template_name)


if __name__ == "__main__":
    main()
