"""Vendor number lookup backed by PM Vendor Number List.xlsx.

Matching priority:
1. Exact normalized vendor name / sort_name match
2. Vendor base-name match + customer account number match (e.g., Rodda Paint #995870 -> 113)
3. Exact normalized phone number match (10 digits)
4. Fuzzy / token similarity match (stdlib difflib)

Returns ranked candidates and a human-readable match explanation so the UI
can let the user verify or override ambiguous matches.
"""

from __future__ import annotations

from dataclasses import dataclass
from difflib import SequenceMatcher
from pathlib import Path
import re
from typing import Optional

import openpyxl

from mapping_config import DEFAULT_VENDOR_LIST_PATH

_LEGAL_SUFFIXES = {
    "inc",
    "incorporated",
    "llc",
    "ltd",
    "limited",
    "co",
    "company",
    "corp",
    "corporation",
    "pllc",
    "lp",
    "llp",
}


@dataclass(frozen=True)
class VendorRecord:
    """Single row from PM Vendor Number List.xlsx."""

    vendor_no: str
    name: str
    sort_name: str = ""
    phone_no: str = ""

    @property
    def display_label(self) -> str:
        return f"{self.vendor_no} — {self.name}"


@dataclass(frozen=True)
class VendorMatch:
    """Scored vendor lookup result."""

    vendor: VendorRecord
    score: float
    confidence: str  # "high" | "medium" | "low"
    reason: str


def _normalize_text(text: str) -> str:
    if not text:
        return ""
    cleaned = re.sub(r"[^a-z0-9\s]", " ", text.lower())
    tokens = [t for t in cleaned.split() if t and t not in _LEGAL_SUFFIXES]
    return " ".join(tokens)


def _normalize_digits(text: str) -> str:
    digits = re.sub(r"\D", "", text or "")
    if len(digits) == 11 and digits.startswith("1"):
        digits = digits[1:]
    return digits


def _extract_account_keys(account_no: str) -> list[str]:
    """Return meaningful numeric account substrings (e.g., '995870-000' -> ['995870000', '995870'])."""
    if not account_no:
        return []
    keys: list[str] = []
    # Full alphanumeric token stripped of leading zeros
    parts = [p for p in re.split(r"[^A-Za-z0-9]+", account_no.strip()) if p]
    if parts:
        first_num = parts[0].lstrip("0")
        if len(first_num) >= 4:
            keys.append(first_num)
        if len(parts[0]) >= 4 and parts[0] not in keys:
            keys.append(parts[0])
    digits = re.sub(r"\D", "", account_no)
    if len(digits) >= 4:
        stripped = digits.lstrip("0")
        if stripped and stripped not in keys:
            keys.append(stripped)
        if digits not in keys:
            keys.append(digits)
    return keys


def load_vendors(vendor_list_path: Optional[Path] = None) -> list[VendorRecord]:
    """Load vendor records from PM Vendor Number List.xlsx.

    Returns an empty list if the file is missing or unreadable.
    """
    path = Path(vendor_list_path) if vendor_list_path else DEFAULT_VENDOR_LIST_PATH
    if not path.is_file():
        return []

    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb.active
        rows = ws.iter_rows(values_only=True)
        header = next(rows, None)
        if not header:
            return []

        col_idx = {str(h).strip().lower(): i for i, h in enumerate(header) if h is not None}
        vno_i = col_idx.get("vendor_no")
        name_i = col_idx.get("name")
        sort_i = col_idx.get("sort_name")
        phone_i = col_idx.get("phone_no")

        if vno_i is None or name_i is None:
            return []

        vendors: list[VendorRecord] = []
        for row in rows:
            raw_vno = row[vno_i] if vno_i < len(row) else None
            raw_name = row[name_i] if name_i < len(row) else None
            if raw_vno is None or raw_name is None:
                continue
            vno_str = str(raw_vno).strip()
            name_str = str(raw_name).strip()
            if not vno_str or not name_str:
                continue
            sort_str = str(row[sort_i]).strip() if sort_i is not None and sort_i < len(row) and row[sort_i] is not None else ""
            phone_str = str(row[phone_i]).strip() if phone_i is not None and phone_i < len(row) and row[phone_i] is not None else ""
            vendors.append(
                VendorRecord(
                    vendor_no=vno_str,
                    name=name_str,
                    sort_name=sort_str,
                    phone_no=phone_str,
                )
            )
        return vendors
    finally:
        wb.close()


def match_vendor(
    vendor_name: str,
    vendors: list[VendorRecord],
    customer_account: str = "",
    vendor_phone: str = "",
    vendor_job_ref: str = "",
    max_candidates: int = 5,
) -> list[VendorMatch]:
    """Rank vendor matches from `vendors` for an extracted invoice vendor."""
    if not vendors:
        return []

    norm_query = _normalize_text(vendor_name)
    query_tokens = set(norm_query.split())
    acct_keys = _extract_account_keys(customer_account)
    query_phone = _normalize_digits(vendor_phone)
    job_ref_clean = re.sub(r"\D", "", vendor_job_ref or "")

    scored: list[VendorMatch] = []
    for v in vendors:
        norm_name = _normalize_text(v.name)
        norm_sort = _normalize_text(v.sort_name)
        v_raw = f"{v.name} {v.sort_name}".lower()
        v_digits_phone = _normalize_digits(v.phone_no)

        score = 0.0
        reasons: list[str] = []

        # 1. Exact normalized name match
        if norm_query and (norm_query == norm_name or (norm_sort and norm_query == norm_sort)):
            score = 1.0
            reasons.append("exact name match")
        else:
            # Fuzzy name similarity
            sim_name = SequenceMatcher(None, norm_query, norm_name).ratio() if norm_query and norm_name else 0.0
            sim_sort = SequenceMatcher(None, norm_query, norm_sort).ratio() if norm_query and norm_sort else 0.0
            base_sim = max(sim_name, sim_sort)

            # Token containment boost (e.g., "rodda paint" inside "rodda paint 995870")
            v_tokens = set(norm_name.split()) | set(norm_sort.split())
            if query_tokens:
                overlap = len(query_tokens & v_tokens) / len(query_tokens)
            else:
                overlap = 0.0

            score = max(base_sim, overlap * 0.85)
            if overlap >= 1.0 and query_tokens:
                reasons.append("all name tokens match")
            elif base_sim >= 0.72:
                reasons.append(f"name similarity {base_sim:.0%}")

        # 2. Account number boost (crucial for multi-account vendors like Rodda Paint #995870 vs #577370)
        acct_matched = False
        for key in acct_keys:
            if re.search(rf"(?<!\d){re.escape(key)}(?!\d)", v_raw):
                acct_matched = True
                score = min(1.0, max(score, 0.75) + 0.25)
                reasons.append(f"matches account #{key}")
                break

        # 3. Phone number match
        phone_matched = False
        if query_phone and len(query_phone) >= 7 and v_digits_phone:
            if query_phone == v_digits_phone or query_phone.endswith(v_digits_phone) or v_digits_phone.endswith(query_phone):
                phone_matched = True
                score = min(1.0, max(score, 0.80) + 0.15)
                reasons.append("matches phone number")

        # 4. Job # disambiguation (e.g. Sherwin-Williams JOB 1 vs JOB 5 vs JOB 25 vs JOB 27)
        job_mismatch = False
        if job_ref_clean:
            v_job_m = re.search(r"\bjob\s*[-#]?\s*(\d+)\b", v_raw)
            if v_job_m:
                if v_job_m.group(1).lstrip("0") == job_ref_clean.lstrip("0"):
                    score = min(1.0, max(score, 0.75) + 0.25)
                    reasons.append(f"matches job #{job_ref_clean}")
                else:
                    job_mismatch = True
                    score = max(0.0, score - 0.35)
                    reasons.append(f"different job #{v_job_m.group(1)} (PDF says #{job_ref_clean})")

        if score < 0.45 and not acct_matched:
            continue

        if job_mismatch:
            confidence = "low"
        elif score >= 0.90:
            confidence = "high"
        elif score >= 0.70:
            confidence = "medium"
        else:
            confidence = "low"

        scored.append(
            VendorMatch(
                vendor=v,
                score=round(score, 4),
                confidence=confidence,
                reason="; ".join(reasons) if reasons else "partial match",
            )
        )

    scored.sort(key=lambda m: (-m.score, m.vendor.name.lower()))
    return scored[:max_candidates]
