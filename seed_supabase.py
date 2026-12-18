"""One-time script to seed Supabase with local PM Vendor Number List.xlsx and AP - Template.xlsm.

Usage:
    export SUPABASE_URL="https://your-project-ref.supabase.co"
    export SUPABASE_SERVICE_ROLE_KEY="your-service-role-key"
    python seed_supabase.py

(Or configure [supabase] in .streamlit/secrets.toml and run `python seed_supabase.py`.)
"""

from __future__ import annotations

import openpyxl

from mapping_config import DEFAULT_TEMPLATE_PATH, DEFAULT_VENDOR_LIST_PATH
from supabase_store import (
    get_supabase_config,
    upload_template_to_supabase,
    upsert_vendors_to_supabase,
)


def _read_vendor_rows() -> list[dict[str, str]]:
    wb = openpyxl.load_workbook(DEFAULT_VENDOR_LIST_PATH, read_only=True, data_only=True)
    try:
        ws = wb.active
        rows = ws.iter_rows(values_only=True)
        header = next(rows, None)
        if not header:
            return []
        idx = {str(h).strip().lower(): i for i, h in enumerate(header) if h is not None}

        def _get(row, col: str) -> str:
            i = idx.get(col)
            if i is None or i >= len(row) or row[i] is None:
                return ""
            return str(row[i]).strip()

        out: list[dict[str, str]] = []
        for row in rows:
            vno = _get(row, "vendor_no")
            name = _get(row, "name")
            if not vno or not name:
                continue
            out.append(
                {
                    "vendor_no": vno,
                    "company_no": _get(row, "company_no") or "1",
                    "name": name,
                    "sort_name": _get(row, "sort_name"),
                    "minority": _get(row, "minority"),
                    "phone_no": _get(row, "phone_no"),
                    "extension_num": _get(row, "extension_num"),
                }
            )
        return out
    finally:
        wb.close()


def main() -> None:
    cfg = get_supabase_config()
    if cfg is None:
        raise SystemExit(
            "ERROR: Supabase credentials not found.\n"
            "Set SUPABASE_URL and SUPABASE_SERVICE_ROLE_KEY or add [supabase] to .streamlit/secrets.toml."
        )

    print(f"Uploading vendors from {DEFAULT_VENDOR_LIST_PATH.name} -> {cfg.vendors_table}...")
    vendors = _read_vendor_rows()
    uploaded = upsert_vendors_to_supabase(vendors, config=cfg)
    print(f"  Upserted {uploaded} vendor rows.")

    print(f"Uploading template {DEFAULT_TEMPLATE_PATH.name} -> {cfg.template_bucket}/{cfg.template_path}...")
    meta = upload_template_to_supabase(DEFAULT_TEMPLATE_PATH, config=cfg)
    print(f"  Uploaded template (sha256={meta['sha256'][:12]}...).")
    print("Done!")


if __name__ == "__main__":
    main()
