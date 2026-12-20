"""Supabase storage and database adapter for vendors and AP - Template.xlsm.

Reads credentials from Streamlit `st.secrets["supabase"]` when available, or
environment variables (`SUPABASE_URL`, `SUPABASE_KEY` / `SUPABASE_SERVICE_ROLE_KEY`).
Falls back gracefully to the local Excel files if Supabase is not configured or
unreachable, returning a clear source label so the UI always tells the user
where data came from.
"""

from __future__ import annotations

from dataclasses import dataclass
import hashlib
import os
from pathlib import Path
from typing import Any, Optional

from mapping_config import (
    DEFAULT_TEMPLATE_FILENAME,
    DEFAULT_TEMPLATE_PATH,
    DEFAULT_VENDOR_LIST_PATH,
)
from vendor_lookup import VendorRecord, load_vendors

DEFAULT_VENDORS_TABLE = "vendors"
DEFAULT_TEMPLATES_TABLE = "ap_templates"
DEFAULT_USERS_TABLE = "app_users"
DEFAULT_TEMPLATE_BUCKET = "ap-templates"
DEFAULT_TEMPLATE_STORAGE_PATH = DEFAULT_TEMPLATE_FILENAME


@dataclass(frozen=True)
class SupabaseConfig:
    """Connection settings for Supabase database and Storage."""

    url: str
    key: str
    vendors_table: str = DEFAULT_VENDORS_TABLE
    templates_table: str = DEFAULT_TEMPLATES_TABLE
    users_table: str = DEFAULT_USERS_TABLE
    template_bucket: str = DEFAULT_TEMPLATE_BUCKET
    template_path: str = DEFAULT_TEMPLATE_STORAGE_PATH


@dataclass(frozen=True)
class LoadResult:
    """Result wrapper noting whether data came from Supabase or local fallback."""

    source: str  # "supabase" | "local" | "missing"
    label: str
    error: str = ""


def _read_st_secrets_supabase() -> dict[str, Any]:
    try:
        import streamlit as st

        if hasattr(st, "secrets") and "supabase" in st.secrets:
            return dict(st.secrets["supabase"])
    except Exception:
        pass
    return {}


def get_supabase_config() -> Optional[SupabaseConfig]:
    """Build SupabaseConfig from Streamlit secrets or environment variables."""
    sec = _read_st_secrets_supabase()

    url = str(sec.get("url") or os.environ.get("SUPABASE_URL") or "").strip()
    key = str(
        sec.get("key")
        or os.environ.get("SUPABASE_SERVICE_ROLE_KEY")
        or os.environ.get("SUPABASE_KEY")
        or ""
    ).strip()

    if not url or not key or url.startswith("replace-with-") or key.startswith("replace-with-"):
        return None

    return SupabaseConfig(
        url=url,
        key=key,
        vendors_table=str(sec.get("vendors_table") or os.environ.get("SUPABASE_VENDORS_TABLE") or DEFAULT_VENDORS_TABLE).strip(),
        templates_table=str(sec.get("templates_table") or os.environ.get("SUPABASE_TEMPLATES_TABLE") or DEFAULT_TEMPLATES_TABLE).strip(),
        users_table=str(sec.get("users_table") or os.environ.get("SUPABASE_USERS_TABLE") or DEFAULT_USERS_TABLE).strip(),
        template_bucket=str(sec.get("template_bucket") or os.environ.get("SUPABASE_TEMPLATE_BUCKET") or DEFAULT_TEMPLATE_BUCKET).strip(),
        template_path=str(sec.get("template_path") or os.environ.get("SUPABASE_TEMPLATE_PATH") or DEFAULT_TEMPLATE_STORAGE_PATH).strip(),
    )


def create_supabase_client(config: Optional[SupabaseConfig] = None) -> Any:
    """Instantiate a supabase-py client for the given configuration."""
    cfg = config or get_supabase_config()
    if cfg is None:
        raise RuntimeError(
            "Supabase is not configured. Add [supabase] url/key to .streamlit/secrets.toml "
            "or set SUPABASE_URL and SUPABASE_KEY environment variables."
        )
    from supabase import create_client

    return create_client(cfg.url, cfg.key)


def fetch_vendors_from_supabase(
    config: Optional[SupabaseConfig] = None,
    client: Any = None,
) -> list[VendorRecord]:
    """Fetch all vendors from the Supabase `vendors` table."""
    cfg = config or get_supabase_config()
    if cfg is None:
        raise RuntimeError("Supabase is not configured.")
    sb = client if client is not None else create_supabase_client(cfg)

    resp = sb.table(cfg.vendors_table).select("vendor_no,name,sort_name,phone_no").order("name").execute()
    rows = getattr(resp, "data", None) or []

    vendors: list[VendorRecord] = []
    for row in rows:
        vno = str(row.get("vendor_no") or "").strip()
        name = str(row.get("name") or "").strip()
        if not vno or not name:
            continue
        vendors.append(
            VendorRecord(
                vendor_no=vno,
                name=name,
                sort_name=str(row.get("sort_name") or "").strip(),
                phone_no=str(row.get("phone_no") or "").strip(),
            )
        )
    return vendors


def fetch_template_bytes_from_supabase(
    config: Optional[SupabaseConfig] = None,
    client: Any = None,
) -> tuple[bytes, str]:
    """Download the active `.xlsm` template bytes from Supabase Storage.

    Checks `ap_templates` table for an active record's `storage_path` first,
    falling back to `config.template_path`.
    """
    cfg = config or get_supabase_config()
    if cfg is None:
        raise RuntimeError("Supabase is not configured.")
    sb = client if client is not None else create_supabase_client(cfg)

    storage_path = cfg.template_path
    display_name = Path(storage_path).name

    # Optionally discover the currently active template from metadata table
    try:
        meta_resp = (
            sb.table(cfg.templates_table)
            .select("name,storage_path,is_active")
            .eq("is_active", True)
            .order("uploaded_at", desc=True)
            .limit(1)
            .execute()
        )
        meta_rows = getattr(meta_resp, "data", None) or []
        if meta_rows and meta_rows[0].get("storage_path"):
            storage_path = str(meta_rows[0]["storage_path"]).strip()
            display_name = str(meta_rows[0].get("name") or Path(storage_path).name).strip()
    except Exception:
        # Table may not exist yet or user only stored the file directly in the bucket
        pass

    data = sb.storage.from_(cfg.template_bucket).download(storage_path)
    if not isinstance(data, (bytes, bytearray)):
        raise RuntimeError(f"Unexpected response downloading '{storage_path}' from bucket '{cfg.template_bucket}'.")
    return bytes(data), display_name


def load_vendors_with_fallback(
    local_path: Optional[Path] = None,
    config: Optional[SupabaseConfig] = None,
    client: Any = None,
) -> tuple[list[VendorRecord], LoadResult]:
    """Load vendors from Supabase if configured, falling back to local Excel file."""
    cfg = config if config is not None else get_supabase_config()
    if cfg is not None:
        try:
            vendors = fetch_vendors_from_supabase(config=cfg, client=client)
            if vendors:
                return vendors, LoadResult(source="supabase", label=f"Supabase (`{cfg.vendors_table}`)")
            return [], LoadResult(
                source="supabase",
                label=f"Supabase (`{cfg.vendors_table}` — empty)",
                error="Table returned 0 vendor rows.",
            )
        except Exception as exc:
            err_msg = str(exc)
    else:
        err_msg = "Supabase not configured."

    path = Path(local_path) if local_path else DEFAULT_VENDOR_LIST_PATH
    vendors = load_vendors(path)
    if vendors:
        return vendors, LoadResult(
            source="local",
            label=f"Local fallback (`{path.name}`)",
            error=err_msg,
        )
    return [], LoadResult(
        source="missing",
        label="No vendor list available",
        error=err_msg,
    )


def load_template_with_fallback(
    local_path: Optional[Path] = None,
    config: Optional[SupabaseConfig] = None,
    client: Any = None,
) -> tuple[Optional[bytes], str, LoadResult]:
    """Load `.xlsm` template bytes from Supabase Storage if configured, else local disk."""
    cfg = config if config is not None else get_supabase_config()
    if cfg is not None:
        try:
            data, name = fetch_template_bytes_from_supabase(config=cfg, client=client)
            return data, name, LoadResult(
                source="supabase",
                label=f"Supabase Storage (`{cfg.template_bucket}/{name}`)",
            )
        except Exception as exc:
            err_msg = str(exc)
    else:
        err_msg = "Supabase not configured."

    path = Path(local_path) if local_path else DEFAULT_TEMPLATE_PATH
    if path.is_file():
        return path.read_bytes(), path.name, LoadResult(
            source="local",
            label=f"Local fallback (`{path.name}`)",
            error=err_msg,
        )
    return None, path.name, LoadResult(
        source="missing",
        label="No template available",
        error=err_msg,
    )


def upsert_vendors_to_supabase(
    vendors: list[dict[str, Any]],
    config: Optional[SupabaseConfig] = None,
    client: Any = None,
    batch_size: int = 200,
) -> int:
    """Upsert vendor records into Supabase `vendors` table in batches."""
    cfg = config or get_supabase_config()
    if cfg is None:
        raise RuntimeError("Supabase is not configured.")
    sb = client if client is not None else create_supabase_client(cfg)

    count = 0
    for i in range(0, len(vendors), batch_size):
        chunk = vendors[i : i + batch_size]
        sb.table(cfg.vendors_table).upsert(chunk, on_conflict="vendor_no").execute()
        count += len(chunk)
    return count


def upload_template_to_supabase(
    template_path: Optional[Path] = None,
    config: Optional[SupabaseConfig] = None,
    client: Any = None,
) -> dict[str, Any]:
    """Upload the `.xlsm` template binary to Supabase Storage and register metadata."""
    cfg = config or get_supabase_config()
    if cfg is None:
        raise RuntimeError("Supabase is not configured.")
    path = Path(template_path) if template_path else DEFAULT_TEMPLATE_PATH
    if not path.is_file():
        raise FileNotFoundError(f"Template not found: {path}")

    sb = client if client is not None else create_supabase_client(cfg)
    raw = path.read_bytes()
    sha256 = hashlib.sha256(raw).hexdigest()

    sb.storage.from_(cfg.template_bucket).upload(
        path=cfg.template_path,
        file=raw,
        file_options={
            "content-type": "application/vnd.ms-excel.sheet.macroEnabled.12",
            "upsert": "true",
        },
    )

    meta = {
        "name": path.name,
        "storage_path": cfg.template_path,
        "is_active": True,
        "sha256": sha256,
    }
    sb.table(cfg.templates_table).upsert(meta, on_conflict="name").execute()
    return meta


def fetch_app_users_from_supabase(
    config: Optional[SupabaseConfig] = None,
    client: Any = None,
) -> dict[str, str]:
    """Fetch `username -> password_hash` mapping from Supabase `app_users` table."""
    cfg = config or get_supabase_config()
    if cfg is None:
        return {}
    sb = client if client is not None else create_supabase_client(cfg)
    resp = sb.table(cfg.users_table).select("username,password_hash").execute()
    rows = getattr(resp, "data", None) or []
    users: dict[str, str] = {}
    for row in rows:
        u = str(row.get("username") or "").strip()
        h = str(row.get("password_hash") or "").strip()
        if u and h:
            users[u] = h
    return users


def create_app_user_in_supabase(
    username: str,
    password_hash: str,
    config: Optional[SupabaseConfig] = None,
    client: Any = None,
) -> None:
    """Insert a new user (with salted PBKDF2-SHA256 hash) into Supabase `app_users`."""
    cfg = config or get_supabase_config()
    if cfg is None:
        raise RuntimeError(
            "Supabase is not configured — cannot create persistent accounts without [supabase] url/key."
        )
    sb = client if client is not None else create_supabase_client(cfg)
    sb.table(cfg.users_table).insert(
        {
            "username": username.strip(),
            "password_hash": password_hash,
        }
    ).execute()


def update_app_user_password_in_supabase(
    username: str,
    new_password_hash: str,
    config: Optional[SupabaseConfig] = None,
    client: Any = None,
) -> None:
    """Update an existing user's password hash in Supabase `app_users`."""
    cfg = config or get_supabase_config()
    if cfg is None:
        raise RuntimeError("Supabase is not configured — cannot update password.")
    sb = client if client is not None else create_supabase_client(cfg)
    sb.table(cfg.users_table).update({"password_hash": new_password_hash}).eq("username", username.strip()).execute()


def delete_app_user_in_supabase(
    username: str,
    config: Optional[SupabaseConfig] = None,
    client: Any = None,
) -> None:
    """Delete a user account from Supabase `app_users`."""
    cfg = config or get_supabase_config()
    if cfg is None:
        raise RuntimeError("Supabase is not configured — cannot delete account.")
    sb = client if client is not None else create_supabase_client(cfg)
    sb.table(cfg.users_table).delete().eq("username", username.strip()).execute()
