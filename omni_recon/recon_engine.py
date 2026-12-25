#!/usr/bin/env python3
"""
OMNI_Recon V1.1 (Steps 2 + 4): Deterministic 2-Way / 3-Way D2C Settlement, COD & Deduction Reconciler.

Config-driven (JSON channel profiles), exact Decimal math, fail-closed parsing,
O(K) RAM indexing for File B unique order_ids, and O(1) streaming Excel compilation
via xlsxwriter(constant_memory=True) with atomic temp-file promotion.

Step 4 Upgrades (V1.1):
  - Optional --returns returns.csv: bridges post-delivery customer returns logged
    under a separate return_id back to original_order_id (eliminating false
    MISSING_IN_BOOKS orphans) and catches excess refund clawbacks.
  - Optional --bank-batches bank_batches.csv: runs an evidence-preserving 3-way
    CRF/UTR tie-out verifying SUM(File B per batch_reference) == bank total_remitted
    without ever fabricating synthetic per-order rows.

4-Tab Output Workbook:
  1. Reconciled_Ledger    - Every order (File A + File B orphans) with exact variance & status
  2. Dispute_Action_Queue - Actionable rows only, with dispute deadlines & urgency tiers
  3. Deduction_Breakdown  - Channel-wise fees, penalties, and statutory tax credits (TDS / GST TCS)
  4. Executive_Summary    - KPIs, status counts, File B Cash Tie-Out, Account_Level_Adjustments,
                            and Batch Reference / 3-Way Bank Tie-Out summary
"""
from __future__ import annotations

import argparse
import csv
import json
import os
import re
import shutil
import sys
import tempfile
import time
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from typing import Dict, List, Optional, Set, Tuple

import xlsxwriter

CENT = Decimal("0.01")
ZERO = Decimal("0.00")
MONEY_GUARD = Decimal("999999999999")
NUMBER_FORMAT = "#,##0.00"

# Strict currency whitelist (inherits OMNI_Audit V6.3 fail-closed parser rules)
_CURRENCY_MAP: Dict[str, str] = {
    "CA$": "CAD", "C$": "CAD", "CAD": "CAD",
    "US$": "USD", "$": "USD", "USD": "USD",
    "AU$": "AUD", "A$": "AUD", "AUD": "AUD",
    "RS.": "INR", "RS": "INR", "₹": "INR", "INR": "INR",
    "€": "EUR", "EUR": "EUR",
    "£": "GBP", "GBP": "GBP",
    "¥": "JPY", "JPY": "JPY",
    "CHF": "CHF",
}
_MARKER_PATTERN = r"(?:CA\$|US\$|AU\$|C\$|A\$|RS\.|RS|USD|EUR|GBP|JPY|INR|CAD|AUD|CHF|\$|€|£|¥|₹)"
_CURRENCY_PREFIX_RE = re.compile(rf"^({_MARKER_PATTERN})\s*", re.IGNORECASE)
_CURRENCY_SUFFIX_RE = re.compile(rf"\s*({_MARKER_PATTERN})$", re.IGNORECASE)
_ISO_DATE_RE = re.compile(r"^\d{4}-\d{2}-\d{2}$")

DISPUTE_STATUSES = frozenset({
    "SHORT_PAID",
    "WEIGHT_OVERCHARGE",
    "UNPAID_DELIVERED",
    "MISSING_IN_BOOKS",
    "DUPLICATE_BOOK_ID",
    "PARSE_ERROR",
})


# ------------------------------------------------------------------ strict parsers
def _strip_single_currency(text: str) -> Tuple[str, Optional[str], bool]:
    pre = _CURRENCY_PREFIX_RE.match(text)
    suf = _CURRENCY_SUFFIX_RE.search(text)
    if pre and suf:
        return text, None, False
    if pre:
        tok = pre.group(1).upper()
        return text[pre.end():].strip(), _CURRENCY_MAP[tok], True
    if suf:
        tok = suf.group(1).upper()
        return text[:suf.start()].strip(), _CURRENCY_MAP[tok], True
    return text, None, True


def parse_money(raw: object) -> Tuple[Decimal, bool]:
    """Fail-closed monetary parser. Garbage, leading commas, and scientific notation return (0.00, False)."""
    if raw is None:
        return ZERO, False
    s = str(raw).strip()
    if not s or s.lower() in {"none", "null", "n/a", "na", "-", "--", "nan"}:
        return ZERO, False
    if s[0] in "\u2013\u2014":
        return ZERO, False
    s = s.replace("\u2212", "-")

    s, cur, ok_cur = _strip_single_currency(s)
    if not ok_cur or not s:
        return ZERO, False

    sign = 1
    if s.startswith("(") and s.endswith(")"):
        s = s[1:-1].strip()
        sign = -1
        if not s or s[0] in "-+\u2013\u2014":
            return ZERO, False
    elif s.startswith("-"):
        s = s[1:].strip()
        sign = -1
    elif s.startswith("+"):
        s = s[1:].strip()

    if not s:
        return ZERO, False

    if cur is None:
        s, cur, ok_cur = _strip_single_currency(s)
        if not ok_cur or not s:
            return ZERO, False

    if any(ch.isspace() for ch in s):
        return ZERO, False
    if not re.fullmatch(r"\d[\d.,]*", s):
        return ZERO, False

    if "." in s and "," in s:
        last_dot = s.rfind(".")
        last_comma = s.rfind(",")
        if last_comma > last_dot:
            integer, fraction = s[:last_comma], s[last_comma + 1:]
            if not re.fullmatch(r"\d{1,3}(?:\.\d{3})+", integer):
                return ZERO, False
            core = integer.replace(".", "") + "." + fraction
        else:
            integer, fraction = s[:last_dot], s[last_dot + 1:]
            if not re.fullmatch(r"\d{1,3}(?:,\d{3})+", integer):
                return ZERO, False
            core = integer.replace(",", "") + "." + fraction
    elif "," in s:
        parts = s.split(",")
        if len(parts) == 2 and len(parts[-1]) in (1, 2):
            core = parts[0] + "." + parts[-1]
        elif len(parts) == 2 and parts[0] == "0" and len(parts[-1]) == 3:
            core = parts[0] + "." + parts[-1]
        elif (
            len(parts) >= 2
            and len(parts[0]) in (1, 2, 3)
            and all(len(p) == 3 for p in parts[1:])
        ):
            if parts[0].lstrip("0") == "":
                return ZERO, False
            core = "".join(parts)
        else:
            return ZERO, False
    elif "." in s:
        parts = s.split(".")
        if len(parts) > 2:
            return ZERO, False
        if len(parts) == 2 and len(parts[-1]) == 3 and parts[0] != "0":
            return ZERO, False
        core = s
    else:
        core = s

    try:
        dec = Decimal(core)
        if not dec.is_finite():
            return ZERO, False
        dec = dec.quantize(CENT, rounding=ROUND_HALF_UP)
    except (InvalidOperation, ValueError, OverflowError):
        return ZERO, False
    return (sign * dec), True


def parse_optional_int(raw: object) -> Tuple[Optional[int], bool]:
    """Parse optional non-negative integer (e.g. weight in grams). Blank -> (None, True)."""
    if raw is None:
        return None, True
    s = str(raw).strip()
    if s == "":
        return None, True
    if not re.fullmatch(r"\d+", s):
        return None, False
    return int(s), True


def parse_iso_date(raw: object) -> Optional[date]:
    """Strictly parse YYYY-MM-DD date string. Returns None on blank or invalid date."""
    if raw is None:
        return None
    s = str(raw).strip()
    if not _ISO_DATE_RE.fullmatch(s):
        return None
    try:
        return datetime.strptime(s, "%Y-%m-%d").date()
    except ValueError:
        return None


def q2(val: Decimal) -> Decimal:
    return val.quantize(CENT, rounding=ROUND_HALF_UP)


def fmt_dec(val: Decimal) -> str:
    return f"{q2(val):.2f}"


def _atomic_move(tmp_path: str, final_path: str) -> None:
    try:
        os.replace(tmp_path, final_path)
    except OSError:
        shutil.move(tmp_path, final_path)


# ------------------------------------------------------------------ data models
@dataclass
class SettlementAgg:
    """Compact O(K) per-order accumulator for File B (supports 1-to-many split settlements)."""
    display_order_id: str
    line_count: int = 0
    settled_amount: Decimal = ZERO
    commission_fee: Decimal = ZERO
    shipping_fee: Decimal = ZERO
    tds_amount: Decimal = ZERO
    gst_tcs_amount: Decimal = ZERO
    penalty_other: Decimal = ZERO
    max_billed_weight_g: Optional[int] = None
    latest_settlement_date: Optional[date] = None
    txn_types: Set[str] = field(default_factory=set)
    batch_refs: Set[str] = field(default_factory=set)
    has_parse_error: bool = False
    parse_errors: List[str] = field(default_factory=list)
    mapped_return_ids: List[str] = field(default_factory=list)
    approved_refund_cap: Optional[Decimal] = None
    return_reason_codes: Set[str] = field(default_factory=set)


@dataclass
class AccountLevelRow:
    settlement_date: str
    batch_reference: str
    txn_type: str
    settled_amount: Optional[Decimal]
    raw_settled_amount: str
    penalty_other: Decimal
    status: str
    notes: str


@dataclass
class ReturnRecord:
    return_id: str
    original_order_id: str
    return_date: str
    refund_amount: Optional[Decimal]
    raw_refund_amount: str
    reason_code: str
    has_parse_error: bool = False
    parse_error_note: str = ""


@dataclass
class BatchTieoutRow:
    batch_reference: str
    remittance_date: str
    file_b_sum: Decimal
    file_b_rows: int
    bank_remitted: Optional[Decimal]
    raw_bank_remitted: str
    variance: Optional[Decimal]
    status: str
    notes: str


# ------------------------------------------------------------------ urgency helper
def compute_dispute_window(
    anchor_dt: Optional[date],
    window_days: int,
    as_of_date: date,
) -> Tuple[str, Optional[int], str]:
    """Return (deadline_iso, days_remaining, urgency_tier)."""
    if anchor_dt is None:
        return "", None, "UNKNOWN_DATE"
    deadline = anchor_dt + timedelta(days=window_days)
    days_rem = (deadline - as_of_date).days
    if days_rem < 0:
        tier = "EXPIRED"
    elif days_rem <= 1:
        tier = "CRITICAL"
    elif days_rem <= 3:
        tier = "URGENT"
    else:
        tier = "OPEN"
    return deadline.isoformat(), days_rem, tier


# ------------------------------------------------------------------ profile & optional loaders
def load_profile(profile_path: str) -> dict:
    if not os.path.exists(profile_path):
        raise FileNotFoundError(f"Profile JSON not found: {profile_path}")
    with open(profile_path, "r", encoding="utf-8") as f:
        profile = json.load(f)
    for req_key in ("channel_name", "file_a_columns", "file_b_columns", "dispute_window_days"):
        if req_key not in profile:
            raise ValueError(f"Profile JSON missing required key: '{req_key}'")
    return profile


def _resolve_col_indices(
    headers: List[str],
    col_map: Dict[str, str],
    required_roles: Tuple[str, ...],
    file_label: str,
) -> Dict[str, int]:
    header_idx = {h.strip(): i for i, h in enumerate(headers)}
    resolved: Dict[str, int] = {}
    missing = []
    for role, col_name in col_map.items():
        if col_name in header_idx:
            resolved[role] = header_idx[col_name]
        elif role in required_roles:
            missing.append(f"{role} ('{col_name}')")
    if missing:
        raise ValueError(
            f"{file_label} missing required columns: {', '.join(missing)}; found headers: {headers}"
        )
    return resolved


def _cell(row: List[str], idx: Optional[int]) -> str:
    if idx is None or idx >= len(row):
        return ""
    return row[idx].strip()


def load_returns_map(returns_csv: str) -> Dict[str, ReturnRecord]:
    """Load optional returns.csv mapping return_id -> ReturnRecord."""
    if not os.path.exists(returns_csv):
        raise FileNotFoundError(f"Returns CSV not found: {returns_csv}")

    ret_map: Dict[str, ReturnRecord] = {}
    with open(returns_csv, "r", encoding="utf-8-sig", newline="") as f:
        reader = csv.reader(f)
        try:
            headers = next(reader)
        except StopIteration:
            raise ValueError("Returns CSV is empty (no header row)")

        idx = _resolve_col_indices(
            headers,
            {
                "return_id": "return_id",
                "original_order_id": "original_order_id",
                "return_date": "return_date",
                "refund_amount": "refund_amount",
                "reason_code": "reason_code",
            },
            required_roles=("return_id", "original_order_id", "refund_amount"),
            file_label="Returns CSV",
        )

        for row_num, cells in enumerate(reader, start=2):
            rid = _cell(cells, idx["return_id"])
            orig_oid = _cell(cells, idx["original_order_id"])
            r_dt = _cell(cells, idx.get("return_date"))
            raw_ref = _cell(cells, idx["refund_amount"])
            reason = _cell(cells, idx.get("reason_code"))

            if not rid:
                continue
            ref_val, ref_ok = parse_money(raw_ref)
            bad = []
            if not orig_oid:
                bad.append("blank original_order_id")
            if not ref_ok or ref_val < ZERO:
                bad.append(f"refund_amount={raw_ref!r}")

            key = rid.upper()
            if key in ret_map:
                prev = ret_map[key]
                prev.has_parse_error = True
                prev.parse_error_note = f"Duplicate return_id {rid} in returns.csv (row {row_num})"
                continue

            ret_map[key] = ReturnRecord(
                return_id=rid,
                original_order_id=orig_oid,
                return_date=r_dt,
                refund_amount=ref_val if (ref_ok and ref_val >= ZERO) else None,
                raw_refund_amount=raw_ref,
                reason_code=reason,
                has_parse_error=len(bad) > 0,
                parse_error_note=(f"returns.csv row {row_num}: " + ", ".join(bad)) if bad else "",
            )
    return ret_map


def evaluate_bank_batches(
    bank_batches_csv: str,
    batch_totals: Dict[str, Decimal],
    batch_row_counts: Dict[str, int],
    tolerance: Decimal,
) -> Tuple[List[BatchTieoutRow], Dict[str, int]]:
    """Run evidence-preserving 3-way tie-out: SUM(File B per batch_reference) == bank total_remitted."""
    if not os.path.exists(bank_batches_csv):
        raise FileNotFoundError(f"Bank batches CSV not found: {bank_batches_csv}")

    bank_entries: Dict[str, Tuple[Optional[Decimal], str, str, int, List[str]]] = {}
    with open(bank_batches_csv, "r", encoding="utf-8-sig", newline="") as f:
        reader = csv.reader(f)
        try:
            headers = next(reader)
        except StopIteration:
            raise ValueError("Bank batches CSV is empty (no header row)")

        idx = _resolve_col_indices(
            headers,
            {
                "batch_reference": "batch_reference",
                "total_remitted": "total_remitted",
                "remittance_date": "remittance_date",
            },
            required_roles=("batch_reference", "total_remitted"),
            file_label="Bank Batches CSV",
        )

        for row_num, cells in enumerate(reader, start=2):
            bref = _cell(cells, idx["batch_reference"])
            raw_tot = _cell(cells, idx["total_remitted"])
            r_dt = _cell(cells, idx.get("remittance_date"))
            if not bref:
                continue
            val, ok = parse_money(raw_tot)

            if bref not in bank_entries:
                errs = [] if ok else [f"bank_batches.csv row {row_num}: total_remitted={raw_tot!r}"]
                bank_entries[bref] = (val if ok else None, raw_tot, r_dt, 1, errs)
            else:
                prev_val, prev_raw, prev_dt, cnt, errs = bank_entries[bref]
                if not ok:
                    errs.append(f"bank_batches.csv row {row_num}: total_remitted={raw_tot!r}")
                    bank_entries[bref] = (None, raw_tot, prev_dt or r_dt, cnt + 1, errs)
                elif prev_val is not None:
                    bank_entries[bref] = (prev_val + val, f"{prev_raw}+{raw_tot}", r_dt or prev_dt, cnt + 1, errs)
                else:
                    bank_entries[bref] = (None, prev_raw, prev_dt or r_dt, cnt + 1, errs)

    all_refs = sorted(set(batch_totals.keys()) | set(bank_entries.keys()))
    rows: List[BatchTieoutRow] = []
    counts: Counter = Counter()

    for bref in all_refs:
        fb_sum = batch_totals.get(bref, ZERO)
        fb_cnt = batch_row_counts.get(bref, 0)

        if bref not in bank_entries:
            status = "MISSING_IN_BANK"
            rows.append(BatchTieoutRow(
                batch_reference=bref,
                remittance_date="",
                file_b_sum=fb_sum,
                file_b_rows=fb_cnt,
                bank_remitted=None,
                raw_bank_remitted="",
                variance=-fb_sum,
                status=status,
                notes="Batch present in File B settlements but not yet credited in bank_batches.csv",
            ))
            counts[status] += 1
            continue

        b_val, b_raw, b_dt, b_cnt, b_errs = bank_entries[bref]
        if b_errs or b_val is None:
            status = "PARSE_ERROR"
            rows.append(BatchTieoutRow(
                batch_reference=bref,
                remittance_date=b_dt,
                file_b_sum=fb_sum,
                file_b_rows=fb_cnt,
                bank_remitted=None,
                raw_bank_remitted=b_raw,
                variance=None,
                status=status,
                notes="; ".join(b_errs),
            ))
            counts[status] += 1
            continue

        if fb_cnt == 0:
            status = "MISSING_IN_FILE_B"
            rows.append(BatchTieoutRow(
                batch_reference=bref,
                remittance_date=b_dt,
                file_b_sum=ZERO,
                file_b_rows=0,
                bank_remitted=b_val,
                raw_bank_remitted=b_raw,
                variance=b_val,
                status=status,
                notes="Bank remittance received with zero matching rows in File B",
            ))
            counts[status] += 1
            continue

        var = b_val - fb_sum
        if abs(var) <= tolerance:
            status = "BATCH_EXACT_MATCH"
            note = f"3-way tie-out exact across {fb_cnt} File B rows"
            if b_cnt > 1:
                note += f" ({b_cnt} bank tranches summed)"
        else:
            status = "BATCH_TIEOUT_MISMATCH"
            note = (
                f"Bank remitted {fmt_dec(b_val)} vs File B sum {fmt_dec(fb_sum)} "
                f"(diff {fmt_dec(var)}); no synthetic rows created"
            )
        rows.append(BatchTieoutRow(
            batch_reference=bref,
            remittance_date=b_dt,
            file_b_sum=fb_sum,
            file_b_rows=fb_cnt,
            bank_remitted=b_val,
            raw_bank_remitted=b_raw,
            variance=var,
            status=status,
            notes=note,
        ))
        counts[status] += 1

    return rows, dict(counts)


# ------------------------------------------------------------------ core engine
def reconcile(
    orders_csv: str,
    settlements_csv: str,
    profile_path: str,
    output_xlsx: str,
    as_of_date: Optional[date] = None,
    start_date: Optional[date] = None,
    end_date: Optional[date] = None,
    tolerance: Optional[Decimal] = None,
    returns_csv: Optional[str] = None,
    bank_batches_csv: Optional[str] = None,
    progress_every: int = 10000,
) -> dict:
    if not os.path.exists(orders_csv):
        raise FileNotFoundError(f"Orders CSV not found: {orders_csv}")
    if not os.path.exists(settlements_csv):
        raise FileNotFoundError(f"Settlements CSV not found: {settlements_csv}")

    profile = load_profile(profile_path)
    eff_as_of = as_of_date or date.today()

    if tolerance is None:
        tol = Decimal(str(profile.get("default_tolerance", "0.00")))
    else:
        tol = tolerance
    if not tol.is_finite() or tol < ZERO:
        raise ValueError(f"tolerance must be a finite, non-negative Decimal; got {tol}")

    if start_date and end_date and start_date > end_date:
        raise ValueError(f"--start-date ({start_date}) cannot be after --end-date ({end_date})")

    returns_map: Dict[str, ReturnRecord] = load_returns_map(returns_csv) if returns_csv else {}

    weight_tol_g = int(profile.get("weight_tolerance_g", 50))
    window_cfg = profile.get("dispute_window_days", {})
    win_unpaid = int(window_cfg.get("UNPAID_DELIVERED", 7))
    win_weight = int(window_cfg.get("WEIGHT_OVERCHARGE", 7))
    win_short = int(window_cfg.get("SHORT_PAID", 7))
    txn_vocab = set(profile.get("txn_type_vocabulary", []))

    # --------------------------------------------------------------
    # PASS 1: Index File B (settlements.csv) into compact O(K) map
    # --------------------------------------------------------------
    b_index: Dict[str, SettlementAgg] = {}
    account_adjustments: List[AccountLevelRow] = []
    batch_totals: Dict[str, Decimal] = defaultdict(lambda: ZERO)
    batch_row_counts: Dict[str, int] = defaultdict(int)

    gross_settled_total = ZERO
    order_level_settled_total = ZERO
    account_level_total = ZERO
    tds_total = ZERO
    gst_tcs_total = ZERO
    settlement_rows_read = 0
    unreadable_settlement_rows = 0
    returns_bridged_count = 0

    with open(settlements_csv, "r", encoding="utf-8-sig", newline="") as fb:
        reader_b = csv.reader(fb)
        try:
            headers_b = next(reader_b)
        except StopIteration:
            raise ValueError("Settlements CSV is empty (no header row)")

        idx_b = _resolve_col_indices(
            headers_b,
            profile["file_b_columns"],
            required_roles=("order_id", "settled_amount"),
            file_label="Settlements CSV",
        )

        for row_num, cells in enumerate(reader_b, start=2):
            settlement_rows_read += 1
            raw_oid = _cell(cells, idx_b.get("order_id"))
            s_dt_str = _cell(cells, idx_b.get("settlement_date"))
            s_dt = parse_iso_date(s_dt_str)
            batch_ref = _cell(cells, idx_b.get("batch_reference"))
            txn_type = _cell(cells, idx_b.get("txn_type")).upper() or "SETTLED"

            raw_settled = _cell(cells, idx_b.get("settled_amount"))
            s_amt, s_ok = parse_money(raw_settled)

            def parse_opt_money(role: str) -> Tuple[Decimal, bool, str]:
                col_i = idx_b.get(role)
                if col_i is None:
                    return ZERO, True, ""
                raw_v = _cell(cells, col_i)
                if raw_v == "":
                    return ZERO, True, ""
                v, ok = parse_money(raw_v)
                return v, ok, raw_v

            comm_amt, comm_ok, raw_comm = parse_opt_money("commission_fee")
            ship_amt, ship_ok, raw_ship = parse_opt_money("shipping_fee")
            tds_amt, tds_ok, raw_tds = parse_opt_money("tds_amount")
            tcs_amt, tcs_ok, raw_tcs = parse_opt_money("gst_tcs_amount")
            pen_amt, pen_ok, raw_pen = parse_opt_money("penalty_other")

            bw_val, bw_ok = parse_optional_int(_cell(cells, idx_b.get("billed_weight_g")))

            row_bad_fields = []
            if not s_ok:
                row_bad_fields.append(f"settled_amount={raw_settled!r}")
            if not comm_ok:
                row_bad_fields.append(f"commission_fee={raw_comm!r}")
            if not ship_ok:
                row_bad_fields.append(f"shipping_fee={raw_ship!r}")
            if not tds_ok:
                row_bad_fields.append(f"tds_amount={raw_tds!r}")
            if not tcs_ok:
                row_bad_fields.append(f"gst_tcs_amount={raw_tcs!r}")
            if not pen_ok:
                row_bad_fields.append(f"penalty_other={raw_pen!r}")
            if not bw_ok:
                row_bad_fields.append(f"billed_weight_g={_cell(cells, idx_b.get('billed_weight_g'))!r}")

            row_ok = len(row_bad_fields) == 0

            # Account-level non-order row (blank order_id -> NEEDS_GL_REVIEW)
            if raw_oid == "":
                if row_ok:
                    gross_settled_total += s_amt
                    account_level_total += s_amt
                    tds_total += tds_amt
                    gst_tcs_total += tcs_amt
                    if batch_ref:
                        batch_totals[batch_ref] += s_amt
                        batch_row_counts[batch_ref] += 1
                    note = "Non-order account adjustment; route to GL review"
                    if txn_vocab and txn_type not in txn_vocab:
                        note += f"; unknown txn_type={txn_type}"
                    account_adjustments.append(AccountLevelRow(
                        settlement_date=s_dt_str,
                        batch_reference=batch_ref,
                        txn_type=txn_type,
                        settled_amount=s_amt,
                        raw_settled_amount=raw_settled,
                        penalty_other=pen_amt,
                        status="NEEDS_GL_REVIEW",
                        notes=note,
                    ))
                else:
                    unreadable_settlement_rows += 1
                    account_adjustments.append(AccountLevelRow(
                        settlement_date=s_dt_str,
                        batch_reference=batch_ref,
                        txn_type=txn_type,
                        settled_amount=None,
                        raw_settled_amount=raw_settled,
                        penalty_other=ZERO,
                        status="PARSE_ERROR",
                        notes="Unparseable fields: " + ", ".join(row_bad_fields),
                    ))
                continue

            # Step 4: Cross-reference returns.csv when File B carries a separate return_id
            ret_rec = returns_map.get(raw_oid.upper()) if returns_map else None
            if ret_rec is not None and not ret_rec.has_parse_error and ret_rec.original_order_id:
                canonical_display_id = ret_rec.original_order_id
                key = ret_rec.original_order_id.upper()
                returns_bridged_count += 1
            else:
                canonical_display_id = raw_oid
                key = raw_oid.upper()

            agg = b_index.get(key)
            if agg is None:
                agg = SettlementAgg(display_order_id=canonical_display_id)
                b_index[key] = agg

            agg.line_count += 1
            agg.txn_types.add(txn_type)
            if batch_ref:
                agg.batch_refs.add(batch_ref)
            if s_dt is not None:
                if agg.latest_settlement_date is None or s_dt > agg.latest_settlement_date:
                    agg.latest_settlement_date = s_dt

            if ret_rec is not None:
                if ret_rec.has_parse_error:
                    agg.has_parse_error = True
                    agg.parse_errors.append(ret_rec.parse_error_note)
                else:
                    agg.txn_types.add("RETURN_REFUND")
                    agg.mapped_return_ids.append(ret_rec.return_id)
                    if ret_rec.reason_code:
                        agg.return_reason_codes.add(ret_rec.reason_code)
                    if ret_rec.refund_amount is not None:
                        agg.approved_refund_cap = (agg.approved_refund_cap or ZERO) + ret_rec.refund_amount

            if not row_ok:
                unreadable_settlement_rows += 1
                agg.has_parse_error = True
                agg.parse_errors.append(f"File B row {row_num}: " + ", ".join(row_bad_fields))
                continue

            agg.settled_amount += s_amt
            agg.commission_fee += comm_amt
            agg.shipping_fee += ship_amt
            agg.tds_amount += tds_amt
            agg.gst_tcs_amount += tcs_amt
            agg.penalty_other += pen_amt
            if bw_val is not None:
                if agg.max_billed_weight_g is None or bw_val > agg.max_billed_weight_g:
                    agg.max_billed_weight_g = bw_val

            gross_settled_total += s_amt
            order_level_settled_total += s_amt
            tds_total += tds_amt
            gst_tcs_total += tcs_amt
            if batch_ref:
                batch_totals[batch_ref] += s_amt
                batch_row_counts[batch_ref] += 1

    # Step 4: Evaluate optional 3-way bank batch tie-out (CRF/UTR)
    bank_tieout_rows: List[BatchTieoutRow] = []
    bank_tieout_counts: Dict[str, int] = {}
    if bank_batches_csv:
        bank_tieout_rows, bank_tieout_counts = evaluate_bank_batches(
            bank_batches_csv, batch_totals, batch_row_counts, tol
        )

    # --------------------------------------------------------------
    # PASS 2A: Lightweight scan of File A for duplicate IDs & cohort membership
    # --------------------------------------------------------------
    with open(orders_csv, "r", encoding="utf-8-sig", newline="") as fa_scan:
        reader_scan = csv.reader(fa_scan)
        try:
            headers_a = next(reader_scan)
        except StopIteration:
            raise ValueError("Orders CSV is empty (no header row)")

        idx_a = _resolve_col_indices(
            headers_a,
            profile["file_a_columns"],
            required_roles=("order_id", "order_status", "gross_amount", "expected_deductions", "expected_net"),
            file_label="Orders CSV",
        )

        book_id_counts: Counter = Counter()
        out_of_cohort_ids: Set[str] = set()
        order_rows_read = 0

        for cells in reader_scan:
            order_rows_read += 1
            raw_oid = _cell(cells, idx_a["order_id"])
            if not raw_oid:
                continue
            key = raw_oid.upper()
            d_dt = parse_iso_date(_cell(cells, idx_a.get("delivery_date")))
            o_dt = parse_iso_date(_cell(cells, idx_a.get("order_date")))
            cohort_dt = d_dt or o_dt

            in_range = True
            if start_date is not None and (cohort_dt is None or cohort_dt < start_date):
                in_range = False
            if end_date is not None and (cohort_dt is None or cohort_dt > end_date):
                in_range = False

            if in_range:
                book_id_counts[key] += 1
            else:
                out_of_cohort_ids.add(key)

    # --------------------------------------------------------------
    # PASS 2B: Stream File A -> reconcile -> stream 4-tab Excel workbook
    # --------------------------------------------------------------
    output_dir = os.path.dirname(os.path.abspath(output_xlsx)) or os.curdir
    os.makedirs(output_dir, exist_ok=True)
    fd, tmp_path = tempfile.mkstemp(prefix=".omni-recon-", suffix=".tmp", dir=output_dir)
    os.close(fd)

    wb = xlsxwriter.Workbook(tmp_path, {"constant_memory": True})
    ws_ledger = wb.add_worksheet("Reconciled_Ledger")
    ws_dispute = wb.add_worksheet("Dispute_Action_Queue")
    ws_deduct = wb.add_worksheet("Deduction_Breakdown")
    ws_summary = wb.add_worksheet("Executive_Summary")

    fmts = {
        "header": wb.add_format({"bold": True, "font_color": "FFFFFF", "bg_color": "1F4E78", "border": 1, "align": "center"}),
        "dheader": wb.add_format({"bold": True, "font_color": "FFFFFF", "bg_color": "800000", "border": 1, "align": "center"}),
        "subhdr": wb.add_format({"bold": True, "font_color": "1F4E78", "bg_color": "D9E1F2", "border": 1}),
        "body": wb.add_format({"border": 1}),
        "ok": wb.add_format({"border": 1, "bold": True, "font_color": "006100", "bg_color": "E2EFDA"}),
        "warn": wb.add_format({"border": 1, "bold": True, "font_color": "9C6500", "bg_color": "FFEB9C"}),
        "fail": wb.add_format({"border": 1, "bold": True, "font_color": "9C0006", "bg_color": "FFC7CE"}),
        "money": wb.add_format({"border": 1, "num_format": NUMBER_FORMAT, "align": "right"}),
        "money_fail": wb.add_format({"border": 1, "num_format": NUMBER_FORMAT, "align": "right", "bold": True, "font_color": "9C0006", "bg_color": "FFC7CE"}),
        "money_warn": wb.add_format({"border": 1, "num_format": NUMBER_FORMAT, "align": "right", "bold": True, "font_color": "9C6500", "bg_color": "FFEB9C"}),
        "int": wb.add_format({"border": 1, "num_format": "#,##0", "align": "right"}),
        "guard": wb.add_format({"border": 1, "align": "right", "font_color": "9C5500"}),
    }

    ledger_headers = [
        "Order_ID", "Channel", "Order_Status", "Order_Date", "Delivery_Date",
        "Settlement_Date", "Batch_Reference", "Settlement_Lines",
        "Gross_Amount", "Expected_Deductions", "Expected_Net",
        "TDS_Credit", "GST_TCS_Credit", "Expected_Cash", "Actual_Settled",
        "Variance", "Claimable_Amount",
        "Commission_Fee", "Shipping_Fee", "Penalty_Other",
        "Declared_Weight_g", "Billed_Weight_g",
        "Recon_Status", "Dispute_Deadline", "Days_Remaining", "Dispute_Urgency", "Audit_Notes",
    ]
    money_col_indices = {8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19}
    int_col_indices = {7, 20, 21, 24}
    status_col_idx = 22
    urgency_col_idx = 25

    for ws, hfmt in ((ws_ledger, fmts["header"]), (ws_dispute, fmts["dheader"])):
        for c, h in enumerate(ledger_headers):
            ws.write(0, c, h, hfmt)
        ws.freeze_panes(1, 0)

    widths_l = [min(len(h), 45) for h in ledger_headers]
    widths_d = [min(len(h), 45) for h in ledger_headers]

    status_counts: Counter = Counter()
    urgency_counts: Counter = Counter()
    claimable_leakage_total = ZERO
    total_gross_sales = ZERO
    total_expected_net = ZERO
    total_overpaid = ZERO

    channel_stats: Dict[str, Dict[str, object]] = defaultdict(lambda: {
        "orders": 0,
        "gross_sales": ZERO,
        "expected_net": ZERO,
        "commission_fee": ZERO,
        "shipping_fee": ZERO,
        "penalty_other": ZERO,
        "tds_credit": ZERO,
        "gst_tcs_credit": ZERO,
        "actual_settled": ZERO,
        "claimable_leakage": ZERO,
    })

    matched_b_keys: Set[str] = set()
    seen_dup_keys: Set[str] = set()
    l_row = 1
    d_row = 1

    def write_ledger_row(ws, row_i: int, vals: List[object], status: str, urgency: str, widths: List[int]):
        is_ok = status in ("EXACT_MATCH", "RTO_SETTLED", "RETURN_REFUNDED", "PENDING_SETTLEMENT", "OUT_OF_PERIOD_SETTLEMENT")
        is_warn = status == "OVERPAID"
        is_fail = status in DISPUTE_STATUSES

        for c, v in enumerate(vals):
            widths[c] = max(widths[c], min(len(str(v)) if v is not None else 0, 50))
            if c in money_col_indices:
                if isinstance(v, Decimal):
                    qv = q2(v)
                    if abs(qv) > MONEY_GUARD:
                        ws.write_string(row_i, c, str(qv), fmts["guard"])
                    else:
                        mf = fmts["money_fail"] if is_fail else (fmts["money_warn"] if is_warn else fmts["money"])
                        ws.write_number(row_i, c, float(qv), mf)
                else:
                    ws.write_string(row_i, c, "" if v is None else str(v), fmts["fail"] if is_fail else fmts["body"])
            elif c in int_col_indices:
                if isinstance(v, int):
                    ws.write_number(row_i, c, v, fmts["int"])
                else:
                    ws.write_string(row_i, c, "" if v is None else str(v), fmts["body"])
            elif c == status_col_idx:
                sf = fmts["ok"] if is_ok else (fmts["warn"] if is_warn else fmts["fail"])
                ws.write_string(row_i, c, str(v), sf)
            elif c == urgency_col_idx:
                if urgency in ("CRITICAL", "EXPIRED"):
                    uf = fmts["fail"]
                elif urgency in ("URGENT", "UNKNOWN_DATE"):
                    uf = fmts["warn"]
                else:
                    uf = fmts["body"]
                ws.write_string(row_i, c, "" if v is None else str(v), uf)
            else:
                ws.write_string(row_i, c, "" if v is None else str(v), fmts["body"])

    try:
        with open(orders_csv, "r", encoding="utf-8-sig", newline="") as fa:
            reader_a = csv.reader(fa)
            next(reader_a)  # skip header

            for row_num, cells in enumerate(reader_a, start=2):
                if progress_every and (row_num - 1) % progress_every == 0:
                    print(f"[progress] {row_num - 1} order rows scanned...")

                raw_oid = _cell(cells, idx_a["order_id"])
                o_dt_str = _cell(cells, idx_a.get("order_date"))
                d_dt_str = _cell(cells, idx_a.get("delivery_date"))
                o_dt = parse_iso_date(o_dt_str)
                d_dt = parse_iso_date(d_dt_str)
                cohort_dt = d_dt or o_dt

                # Date-range filter (File A cohort only)
                if start_date is not None and (cohort_dt is None or cohort_dt < start_date):
                    continue
                if end_date is not None and (cohort_dt is None or cohort_dt > end_date):
                    continue

                ch = _cell(cells, idx_a.get("channel")) or profile["channel_name"]
                o_status = _cell(cells, idx_a["order_status"]).upper()
                raw_gross = _cell(cells, idx_a["gross_amount"])
                raw_exp_ded = _cell(cells, idx_a["expected_deductions"])
                raw_exp_net = _cell(cells, idx_a["expected_net"])
                raw_decl_w = _cell(cells, idx_a.get("declared_weight_g"))

                gross_v, gross_ok = parse_money(raw_gross)
                exp_ded_v, exp_ded_ok = parse_money(raw_exp_ded)
                exp_net_v, exp_net_ok = parse_money(raw_exp_net)
                decl_w, decl_w_ok = parse_optional_int(raw_decl_w)

                key = raw_oid.upper() if raw_oid else ""
                agg = b_index.get(key) if key else None

                # Duplicate File A order_id -> emit 1 consolidated DUPLICATE_BOOK_ID record
                if key and book_id_counts[key] > 1:
                    if key in seen_dup_keys:
                        continue
                    seen_dup_keys.add(key)
                    if agg is not None:
                        matched_b_keys.add(key)
                    status = "DUPLICATE_BOOK_ID"
                    status_counts[status] += 1
                    b_set_dt = agg.latest_settlement_date.isoformat() if (agg and agg.latest_settlement_date) else ""
                    b_refs = ",".join(sorted(agg.batch_refs)) if agg else ""
                    b_lines = agg.line_count if agg else 0
                    row_vals = [
                        raw_oid, ch, o_status, o_dt_str, d_dt_str,
                        b_set_dt, b_refs, b_lines,
                        gross_v if gross_ok else raw_gross,
                        exp_ded_v if exp_ded_ok else raw_exp_ded,
                        exp_net_v if exp_net_ok else raw_exp_net,
                        agg.tds_amount if agg else ZERO,
                        agg.gst_tcs_amount if agg else ZERO,
                        None,
                        agg.settled_amount if agg else ZERO,
                        None, ZERO,
                        agg.commission_fee if agg else ZERO,
                        agg.shipping_fee if agg else ZERO,
                        agg.penalty_other if agg else ZERO,
                        decl_w, agg.max_billed_weight_g if agg else None,
                        status, "", None, "",
                        f"DUPLICATE_BOOK_ID({book_id_counts[key]} rows in File A); manual deduplication required",
                    ]
                    write_ledger_row(ws_ledger, l_row, row_vals, status, "", widths_l)
                    l_row += 1
                    write_ledger_row(ws_dispute, d_row, row_vals, status, "", widths_d)
                    d_row += 1
                    continue

                if agg is not None:
                    matched_b_keys.add(key)

                # Parse error check (File A or File B or returns.csv)
                a_bad = []
                if not raw_oid:
                    a_bad.append("blank order_id")
                if not gross_ok:
                    a_bad.append(f"gross_amount={raw_gross!r}")
                if not exp_ded_ok:
                    a_bad.append(f"expected_deductions={raw_exp_ded!r}")
                if not exp_net_ok:
                    a_bad.append(f"expected_net={raw_exp_net!r}")
                if not decl_w_ok:
                    a_bad.append(f"declared_weight_g={raw_decl_w!r}")
                if gross_ok and exp_ded_ok and exp_net_ok:
                    if abs((gross_v - exp_ded_v) - exp_net_v) > tol:
                        a_bad.append(f"book_math_mismatch({gross_v}-{exp_ded_v}!={exp_net_v})")

                if a_bad or (agg is not None and agg.has_parse_error):
                    status = "PARSE_ERROR"
                    status_counts[status] += 1
                    notes_parts = []
                    if a_bad:
                        notes_parts.append("File A: " + ", ".join(a_bad))
                    if agg and agg.has_parse_error:
                        notes_parts.extend(agg.parse_errors)
                    b_set_dt = agg.latest_settlement_date.isoformat() if (agg and agg.latest_settlement_date) else ""
                    b_refs = ",".join(sorted(agg.batch_refs)) if agg else ""
                    row_vals = [
                        raw_oid or f"<BLANK_ROW_{row_num}>", ch, o_status, o_dt_str, d_dt_str,
                        b_set_dt, b_refs, agg.line_count if agg else 0,
                        gross_v if gross_ok else raw_gross,
                        exp_ded_v if exp_ded_ok else raw_exp_ded,
                        exp_net_v if exp_net_ok else raw_exp_net,
                        agg.tds_amount if agg else ZERO,
                        agg.gst_tcs_amount if agg else ZERO,
                        None,
                        None if (agg and agg.has_parse_error) else (agg.settled_amount if agg else ZERO),
                        None, ZERO,
                        agg.commission_fee if agg else ZERO,
                        agg.shipping_fee if agg else ZERO,
                        agg.penalty_other if agg else ZERO,
                        decl_w, agg.max_billed_weight_g if agg else None,
                        status, "", None, "",
                        "; ".join(notes_parts),
                    ]
                    write_ledger_row(ws_ledger, l_row, row_vals, status, "", widths_l)
                    l_row += 1
                    write_ledger_row(ws_dispute, d_row, row_vals, status, "", widths_d)
                    d_row += 1
                    continue

                # Valid book row: update channel sales totals
                total_gross_sales += gross_v
                total_expected_net += exp_net_v
                cs = channel_stats[ch]
                cs["orders"] = int(cs["orders"]) + 1
                cs["gross_sales"] = cs["gross_sales"] + gross_v
                cs["expected_net"] = cs["expected_net"] + exp_net_v

                notes_list: List[str] = []
                deadline_str = ""
                days_rem: Optional[int] = None
                urgency = ""
                claimable = ZERO
                variance: Optional[Decimal] = None
                expected_cash: Optional[Decimal] = None

                if agg is None:
                    if o_status in ("IN_TRANSIT", "CANCELLED"):
                        status = "PENDING_SETTLEMENT"
                        notes_list.append(f"Order {o_status}; settlement not yet due")
                    elif o_status == "RTO":
                        status = "PENDING_SETTLEMENT"
                        notes_list.append("RTO in books; awaiting courier debit note")
                    else:
                        status = "UNPAID_DELIVERED"
                        expected_cash = exp_net_v
                        variance = -exp_net_v
                        claimable = exp_net_v
                        deadline_str, days_rem, urgency = compute_dispute_window(d_dt, win_unpaid, eff_as_of)
                        notes_list.append(f"Delivered {d_dt_str or 'UNKNOWN'} with zero remittance in File B")
                else:
                    cs["commission_fee"] = cs["commission_fee"] + agg.commission_fee
                    cs["shipping_fee"] = cs["shipping_fee"] + agg.shipping_fee
                    cs["penalty_other"] = cs["penalty_other"] + agg.penalty_other
                    cs["tds_credit"] = cs["tds_credit"] + agg.tds_amount
                    cs["gst_tcs_credit"] = cs["gst_tcs_credit"] + agg.gst_tcs_amount
                    cs["actual_settled"] = cs["actual_settled"] + agg.settled_amount

                    has_rto = o_status == "RTO" or ("RTO" in agg.txn_types and "SETTLED" not in agg.txn_types)
                    has_return = (
                        bool({"RETURN_REFUND", "CREDIT_NOTE"} & agg.txn_types)
                        and (agg.settled_amount <= ZERO or len(agg.mapped_return_ids) > 0)
                    )

                    if has_rto:
                        status = "RTO_SETTLED"
                        notes_list.append(f"Courier RTO settled ({agg.settled_amount})")
                    elif has_return:
                        # Step 4: If bridged via returns.csv, verify refund clawback doesn't exceed approved cap
                        if agg.mapped_return_ids and agg.approved_refund_cap is not None:
                            bridge_tag = f"Bridged via returns.csv ({','.join(agg.mapped_return_ids)})"
                            if agg.return_reason_codes:
                                bridge_tag += f" reason={','.join(sorted(agg.return_reason_codes))}"
                            if "SETTLED" in agg.txn_types:
                                expected_cash = exp_net_v - agg.tds_amount - agg.gst_tcs_amount - agg.approved_refund_cap
                                variance = agg.settled_amount - expected_cash
                                if variance < -tol:
                                    status = "SHORT_PAID"
                                    claimable = abs(variance)
                                    anchor = agg.latest_settlement_date or d_dt
                                    deadline_str, days_rem, urgency = compute_dispute_window(anchor, win_short, eff_as_of)
                                    notes_list.append(
                                        f"{bridge_tag}; excess return clawback of {claimable} "
                                        f"(expected net {expected_cash}, settled {agg.settled_amount})"
                                    )
                                else:
                                    status = "RETURN_REFUNDED"
                                    notes_list.append(f"{bridge_tag}; sale + refund reconciled ({agg.settled_amount})")
                            else:
                                expected_cash = -agg.approved_refund_cap
                                variance = agg.settled_amount - expected_cash
                                if variance < -tol:
                                    status = "SHORT_PAID"
                                    claimable = abs(variance)
                                    anchor = agg.latest_settlement_date or d_dt
                                    deadline_str, days_rem, urgency = compute_dispute_window(anchor, win_short, eff_as_of)
                                    notes_list.append(
                                        f"{bridge_tag}; over-clawed refund by {claimable} "
                                        f"(approved -{agg.approved_refund_cap}, clawed {agg.settled_amount})"
                                    )
                                else:
                                    status = "RETURN_REFUNDED"
                                    notes_list.append(f"{bridge_tag}; post-delivery return reconciled ({agg.settled_amount})")
                        else:
                            status = "RETURN_REFUNDED"
                            notes_list.append(f"Post-delivery customer return/credit note ({agg.settled_amount})")
                    else:
                        expected_cash = exp_net_v - agg.tds_amount - agg.gst_tcs_amount
                        variance = agg.settled_amount - expected_cash

                        weight_delta = (
                            (agg.max_billed_weight_g - decl_w)
                            if (decl_w is not None and agg.max_billed_weight_g is not None)
                            else 0
                        )
                        is_weight_overcharge = (
                            weight_delta > weight_tol_g
                            and (variance < -tol or "WEIGHT_ADJ" in agg.txn_types)
                        )

                        if is_weight_overcharge:
                            status = "WEIGHT_OVERCHARGE"
                            claimable = abs(variance) if variance < ZERO else ZERO
                            anchor = agg.latest_settlement_date or d_dt
                            deadline_str, days_rem, urgency = compute_dispute_window(anchor, win_weight, eff_as_of)
                            notes_list.append(
                                f"Weight billed {agg.max_billed_weight_g}g vs declared {decl_w}g "
                                f"(+{weight_delta}g); surcharge claimable {claimable}"
                            )
                        elif abs(variance) <= tol:
                            status = "EXACT_MATCH"
                            if agg.line_count > 1:
                                notes_list.append(f"Reconciled across {agg.line_count} split settlement lines")
                        elif variance < -tol:
                            status = "SHORT_PAID"
                            claimable = abs(variance)
                            anchor = agg.latest_settlement_date or d_dt
                            deadline_str, days_rem, urgency = compute_dispute_window(anchor, win_short, eff_as_of)
                            notes_list.append(
                                f"Short-paid by {claimable} (penalty_other={agg.penalty_other}, "
                                f"comm={agg.commission_fee}, ship={agg.shipping_fee})"
                            )
                        else:
                            status = "OVERPAID"
                            total_overpaid += variance
                            notes_list.append(
                                f"Overpaid by +{variance}; isolated (never netted against shortfalls)"
                            )

                status_counts[status] += 1
                if urgency:
                    urgency_counts[urgency] += 1
                if claimable > ZERO:
                    claimable_leakage_total += claimable
                    cs["claimable_leakage"] = cs["claimable_leakage"] + claimable

                b_set_dt = agg.latest_settlement_date.isoformat() if (agg and agg.latest_settlement_date) else ""
                b_refs = ",".join(sorted(agg.batch_refs)) if agg else ""
                row_vals = [
                    raw_oid, ch, o_status, o_dt_str, d_dt_str,
                    b_set_dt, b_refs, agg.line_count if agg else 0,
                    gross_v, exp_ded_v, exp_net_v,
                    agg.tds_amount if agg else ZERO,
                    agg.gst_tcs_amount if agg else ZERO,
                    expected_cash,
                    agg.settled_amount if agg else ZERO,
                    variance, claimable,
                    agg.commission_fee if agg else ZERO,
                    agg.shipping_fee if agg else ZERO,
                    agg.penalty_other if agg else ZERO,
                    decl_w, agg.max_billed_weight_g if agg else None,
                    status, deadline_str, days_rem, urgency, "; ".join(notes_list),
                ]
                write_ledger_row(ws_ledger, l_row, row_vals, status, urgency, widths_l)
                l_row += 1
                if status in DISPUTE_STATUSES:
                    write_ledger_row(ws_dispute, d_row, row_vals, status, urgency, widths_d)
                    d_row += 1

        # --------------------------------------------------------------
        # PASS 3: Unmatched File B orders (MISSING_IN_BOOKS vs OUT_OF_PERIOD_SETTLEMENT)
        # --------------------------------------------------------------
        date_filter_active = (start_date is not None) or (end_date is not None)
        for key in sorted(b_index.keys()):
            if key in matched_b_keys:
                continue
            agg = b_index[key]
            b_set_dt = agg.latest_settlement_date.isoformat() if agg.latest_settlement_date else ""
            b_refs = ",".join(sorted(agg.batch_refs))

            is_out_of_period = False
            if date_filter_active:
                if key in out_of_cohort_ids:
                    is_out_of_period = True
                elif agg.latest_settlement_date is not None:
                    if start_date and agg.latest_settlement_date < start_date:
                        is_out_of_period = True
                    if end_date and agg.latest_settlement_date > end_date:
                        is_out_of_period = True

            if is_out_of_period:
                status = "OUT_OF_PERIOD_SETTLEMENT"
                claimable = ZERO
                urgency = ""
                deadline_str = ""
                days_rem = None
                note = "Settlement belongs to order outside selected --start-date/--end-date cohort"
            elif agg.has_parse_error:
                status = "PARSE_ERROR"
                claimable = ZERO
                urgency = ""
                deadline_str = ""
                days_rem = None
                note = "Orphan File B row with parse errors: " + "; ".join(agg.parse_errors)
            else:
                status = "MISSING_IN_BOOKS"
                claimable = abs(agg.settled_amount) if agg.settled_amount < ZERO else ZERO
                deadline_str, days_rem, urgency = compute_dispute_window(
                    agg.latest_settlement_date, win_short, eff_as_of
                )
                note = (
                    f"Order ID present in File B ({','.join(sorted(agg.txn_types))}) "
                    f"but missing from File A books"
                )

            status_counts[status] += 1
            if urgency:
                urgency_counts[urgency] += 1
            if claimable > ZERO:
                claimable_leakage_total += claimable
                cs_orph = channel_stats["UNMATCHED_FILE_B"]
                cs_orph["orders"] = int(cs_orph["orders"]) + 1
                cs_orph["penalty_other"] = cs_orph["penalty_other"] + agg.penalty_other
                cs_orph["actual_settled"] = cs_orph["actual_settled"] + agg.settled_amount
                cs_orph["claimable_leakage"] = cs_orph["claimable_leakage"] + claimable

            row_vals = [
                agg.display_order_id, "UNMATCHED_FILE_B", "", "", "",
                b_set_dt, b_refs, agg.line_count,
                None, None, None,
                agg.tds_amount, agg.gst_tcs_amount,
                None, None if agg.has_parse_error else agg.settled_amount,
                agg.settled_amount if not agg.has_parse_error else None,
                claimable,
                agg.commission_fee, agg.shipping_fee, agg.penalty_other,
                None, agg.max_billed_weight_g,
                status, deadline_str, days_rem, urgency, note,
            ]
            write_ledger_row(ws_ledger, l_row, row_vals, status, urgency, widths_l)
            l_row += 1
            if status in DISPUTE_STATUSES:
                write_ledger_row(ws_dispute, d_row, row_vals, status, urgency, widths_d)
                d_row += 1

        # Autofilters & widths for Tab 1 and Tab 2
        last_col = len(ledger_headers) - 1
        if l_row > 1:
            ws_ledger.autofilter(0, 0, l_row - 1, last_col)
        if d_row > 1:
            ws_dispute.autofilter(0, 0, d_row - 1, last_col)
        for c, w in enumerate(widths_l):
            ws_ledger.set_column(c, c, max(w + 2, 12))
        for c, w in enumerate(widths_d):
            ws_dispute.set_column(c, c, max(w + 2, 12))

        # --------------------------------------------------------------
        # TAB 3: Deduction_Breakdown
        # --------------------------------------------------------------
        ded_headers = [
            "Channel", "Orders", "Gross_Sales", "Expected_Net",
            "Commission_Fee", "Shipping_Fee", "Penalty_Other",
            "Statutory_TDS_Credit", "Statutory_GST_TCS_Credit",
            "Actual_Settled", "Claimable_Leakage",
        ]
        for c, h in enumerate(ded_headers):
            ws_deduct.write(0, c, h, fmts["header"])
        ws_deduct.freeze_panes(1, 0)

        ded_r = 1
        for ch_name in sorted(channel_stats.keys()):
            st = channel_stats[ch_name]
            ws_deduct.write_string(ded_r, 0, ch_name, fmts["body"])
            ws_deduct.write_number(ded_r, 1, int(st["orders"]), fmts["int"])
            for ci, key_name in enumerate([
                "gross_sales", "expected_net", "commission_fee", "shipping_fee",
                "penalty_other", "tds_credit", "gst_tcs_credit", "actual_settled", "claimable_leakage",
            ], start=2):
                val = q2(st[key_name])
                if abs(val) > MONEY_GUARD:
                    ws_deduct.write_string(ded_r, ci, str(val), fmts["guard"])
                else:
                    fmt_use = fmts["money_fail"] if (key_name == "claimable_leakage" and val > ZERO) else fmts["money"]
                    ws_deduct.write_number(ded_r, ci, float(val), fmt_use)
            ded_r += 1

        if ded_r > 1:
            ws_deduct.autofilter(0, 0, ded_r - 1, len(ded_headers) - 1)
        for c, h in enumerate(ded_headers):
            ws_deduct.set_column(c, c, max(len(h) + 4, 16))

        # --------------------------------------------------------------
        # TAB 4: Executive_Summary
        # --------------------------------------------------------------
        ws_summary.write(0, 0, "METRIC", fmts["header"])
        ws_summary.write(0, 1, "VALUE", fmts["header"])
        ws_summary.write(0, 2, "NOTES / AUDIT CONTEXT", fmts["header"])

        tie_out_diff = gross_settled_total - (order_level_settled_total + account_level_total)
        dispute_count = sum(status_counts[s] for s in DISPUTE_STATUSES)
        unique_orders_audited = sum(status_counts.values())
        batch_mismatch_count = bank_tieout_counts.get("BATCH_TIEOUT_MISMATCH", 0)

        summary_rows: List[Tuple[str, object, str]] = [
            ("PROFILE", profile["channel_name"], profile.get("description", "")),
            ("AS-OF DATE (DISPUTE CLOCK)", eff_as_of.isoformat(), "Deterministic anchor for days_remaining"),
            ("DATE FILTER COHORT", f"{start_date or 'ALL'} to {end_date or 'ALL'}", "Applied to File A only; File B kept unfiltered for T+N payouts"),
            ("TOLERANCE", str(tol), "Exact Decimal equality" if tol == ZERO else f"Within {tol}"),
            ("FILE A ROWS READ", order_rows_read, os.path.basename(orders_csv)),
            ("FILE B ROWS READ", settlement_rows_read, os.path.basename(settlements_csv)),
            ("RETURNS BRIDGED (returns.csv)", returns_bridged_count, os.path.basename(returns_csv) if returns_csv else "Not provided"),
            ("UNIQUE ORDERS AUDITED", unique_orders_audited, "In-cohort File A unique IDs + unmatched File B IDs"),
            ("UNREADABLE FILE B ROWS", unreadable_settlement_rows, "Excluded from cash tie-out (fail-closed)"),
            ("TOTAL GROSS SALES (BOOK)", total_gross_sales, "Valid in-cohort orders"),
            ("TOTAL EXPECTED NET (BOOK)", total_expected_net, "Gross - Expected Deductions"),
            ("TOTAL FILE B CASH SETTLED", gross_settled_total, "Order-level + Account-level adjustments"),
            ("  ORDER-LEVEL SETTLED", order_level_settled_total, "Matched + orphan parseable rows"),
            ("  ACCOUNT-LEVEL ADJUSTMENTS", account_level_total, "Blank order_id rows (NEEDS_GL_REVIEW)"),
            ("CASH TIE-OUT VARIANCE", tie_out_diff, "MUST BE 0.00 (Order-Level + Account-Level == Total Settled)"),
            ("STATUTORY TDS CREDIT (RECOVERABLE)", tds_total, f"Section: {profile.get('tds_section', 'N/A')} -> Form 168 / 26AS"),
            ("STATUTORY GST TCS CREDIT (RECOVERABLE)", gst_tcs_total, f"Section: {profile.get('gst_tcs_section', 'N/A')} -> GSTR-8 Cash Ledger"),
            ("TOTAL CLAIMABLE LEAKAGE", claimable_leakage_total, f"{dispute_count} actionable rows in Dispute_Action_Queue"),
            ("TOTAL OVERPAID (ISOLATED)", total_overpaid, "Never silently netted against shortfalls"),
        ]
        if bank_batches_csv:
            summary_rows.append((
                "3-WAY BANK BATCH MISMATCHES",
                batch_mismatch_count,
                f"Checked against {os.path.basename(bank_batches_csv)} (zero synthetic rows)",
            ))

        s_r = 1
        for k, v, note in summary_rows:
            ws_summary.write_string(s_r, 0, k, fmts["body"])
            if isinstance(v, Decimal):
                qv = q2(v)
                if abs(qv) > MONEY_GUARD:
                    ws_summary.write_string(s_r, 1, str(qv), fmts["guard"])
                else:
                    mf = fmts["money_fail"] if (k == "TOTAL CLAIMABLE LEAKAGE" and qv > ZERO) else fmts["money"]
                    ws_summary.write_number(s_r, 1, float(qv), mf)
            elif isinstance(v, int):
                if k == "3-WAY BANK BATCH MISMATCHES" and v > 0:
                    ws_summary.write_number(s_r, 1, v, fmts["fail"])
                else:
                    ws_summary.write_number(s_r, 1, v, fmts["int"])
            else:
                ws_summary.write_string(s_r, 1, str(v), fmts["body"])
            ws_summary.write_string(s_r, 2, note, fmts["body"])
            s_r += 1

        # Status breakdown block
        s_r += 1
        ws_summary.write_string(s_r, 0, "RECON STATUS BREAKDOWN", fmts["subhdr"])
        ws_summary.write_string(s_r, 1, "COUNT", fmts["subhdr"])
        ws_summary.write_string(s_r, 2, "DISPUTE QUEUE?", fmts["subhdr"])
        s_r += 1
        for st_name in sorted(status_counts.keys()):
            ws_summary.write_string(s_r, 0, st_name, fmts["body"])
            ws_summary.write_number(s_r, 1, status_counts[st_name], fmts["int"])
            ws_summary.write_string(s_r, 2, "YES" if st_name in DISPUTE_STATUSES else "NO", fmts["body"])
            s_r += 1

        # Account-Level Adjustments block
        s_r += 1
        ws_summary.write_string(s_r, 0, "ACCOUNT_LEVEL_ADJUSTMENTS (BLANK ORDER_ID)", fmts["subhdr"])
        ws_summary.write_string(s_r, 1, "SETTLED AMOUNT", fmts["subhdr"])
        ws_summary.write_string(s_r, 2, "DATE | BATCH_REF | TXN_TYPE | STATUS | NOTES", fmts["subhdr"])
        s_r += 1
        if account_adjustments:
            for adj in account_adjustments:
                ws_summary.write_string(s_r, 0, adj.batch_reference or "<NO_REF>", fmts["warn"])
                if adj.settled_amount is not None:
                    ws_summary.write_number(s_r, 1, float(q2(adj.settled_amount)), fmts["money_warn"])
                else:
                    ws_summary.write_string(s_r, 1, adj.raw_settled_amount, fmts["fail"])
                ws_summary.write_string(
                    s_r, 2,
                    f"{adj.settlement_date} | {adj.txn_type} | {adj.status} | {adj.notes}",
                    fmts["body"],
                )
                s_r += 1
        else:
            ws_summary.write_string(s_r, 0, "None", fmts["body"])
            ws_summary.write_number(s_r, 1, 0.0, fmts["money"])
            ws_summary.write_string(s_r, 2, "No blank order_id rows found in File B", fmts["body"])
            s_r += 1

        # Batch Reference Summary block
        s_r += 1
        ws_summary.write_string(s_r, 0, "BATCH_REFERENCE SUMMARY", fmts["subhdr"])
        ws_summary.write_string(s_r, 1, "BATCH SETTLED TOTAL", fmts["subhdr"])
        ws_summary.write_string(s_r, 2, "SETTLEMENT ROW COUNT", fmts["subhdr"])
        s_r += 1
        for bref in sorted(batch_totals.keys()):
            ws_summary.write_string(s_r, 0, bref, fmts["body"])
            ws_summary.write_number(s_r, 1, float(q2(batch_totals[bref])), fmts["money"])
            ws_summary.write_string(s_r, 2, f"{batch_row_counts[bref]} rows", fmts["body"])
            s_r += 1

        # Step 4: 3-Way Bank Batch Tie-Out block (only emitted when --bank-batches is provided)
        if bank_batches_csv:
            s_r += 1
            ws_summary.write_string(s_r, 0, "3-WAY BANK BATCH TIE-OUT (CRF/UTR)", fmts["subhdr"])
            ws_summary.write_string(s_r, 1, "BANK - FILE B VARIANCE", fmts["subhdr"])
            ws_summary.write_string(s_r, 2, "STATUS | BANK_REMITTED | FILE_B_SUM | DATE | NOTES", fmts["subhdr"])
            s_r += 1
            for bt in bank_tieout_rows:
                is_exact = bt.status == "BATCH_EXACT_MATCH"
                is_warn = bt.status == "MISSING_IN_BANK"
                rfmt = fmts["ok"] if is_exact else (fmts["warn"] if is_warn else fmts["fail"])
                mfmt = fmts["money"] if is_exact else (fmts["money_warn"] if is_warn else fmts["money_fail"])

                ws_summary.write_string(s_r, 0, bt.batch_reference, rfmt)
                if bt.variance is not None:
                    ws_summary.write_number(s_r, 1, float(q2(bt.variance)), mfmt)
                else:
                    ws_summary.write_string(s_r, 1, bt.raw_bank_remitted, fmts["fail"])
                bank_disp = fmt_dec(bt.bank_remitted) if bt.bank_remitted is not None else (bt.raw_bank_remitted or "N/A")
                ws_summary.write_string(
                    s_r, 2,
                    f"{bt.status} | bank={bank_disp} | file_b={fmt_dec(bt.file_b_sum)} ({bt.file_b_rows} rows) | "
                    f"date={bt.remittance_date or 'N/A'} | {bt.notes}",
                    fmts["body"],
                )
                s_r += 1

        ws_summary.set_column(0, 0, 42)
        ws_summary.set_column(1, 1, 22)
        ws_summary.set_column(2, 2, 74)

        wb.close()
        _atomic_move(tmp_path, output_xlsx)

        return {
            "order_rows_read": order_rows_read,
            "settlement_rows_read": settlement_rows_read,
            "unique_orders_audited": unique_orders_audited,
            "dispute_count": dispute_count,
            "returns_bridged": returns_bridged_count,
            "status_counts": dict(status_counts),
            "urgency_counts": dict(urgency_counts),
            "totals": {
                "gross_settled": fmt_dec(gross_settled_total),
                "order_level_settled": fmt_dec(order_level_settled_total),
                "account_level_total": fmt_dec(account_level_total),
                "tie_out_variance": fmt_dec(tie_out_diff),
                "tds_total": fmt_dec(tds_total),
                "gst_tcs_total": fmt_dec(gst_tcs_total),
                "claimable_leakage": fmt_dec(claimable_leakage_total),
                "overpaid_total": fmt_dec(total_overpaid),
            },
            "batch_totals": {k: fmt_dec(v) for k, v in sorted(batch_totals.items())},
            "bank_tieout_counts": bank_tieout_counts,
            "bank_tieout_mismatches": batch_mismatch_count,
        }

    except BaseException:
        try:
            wb.close()
        except Exception:
            pass
        if os.path.exists(tmp_path):
            try:
                os.remove(tmp_path)
            except OSError:
                pass
        raise


def main():
    parser = argparse.ArgumentParser(
        description="OMNI_Recon V1.1: Deterministic 2-Way / 3-Way D2C Settlement & COD Reconciler"
    )
    parser.add_argument("--orders", required=True, help="Path to File A (orders.csv)")
    parser.add_argument("--settlements", required=True, help="Path to File B (settlements.csv)")
    parser.add_argument("--profile", required=True, help="Path to channel profile JSON")
    parser.add_argument("--output", required=True, help="Path to output .xlsx workbook")
    parser.add_argument("--returns", default=None, help="Optional Step 4 returns.csv (return_id -> original_order_id)")
    parser.add_argument("--bank-batches", default=None, help="Optional Step 4 bank_batches.csv (3-way CRF/UTR tie-out)")
    parser.add_argument("--as-of-date", default=None, help="Anchor date YYYY-MM-DD for dispute clock (default: today)")
    parser.add_argument("--start-date", default=None, help="Optional File A cohort start date YYYY-MM-DD (default: ALL)")
    parser.add_argument("--end-date", default=None, help="Optional File A cohort end date YYYY-MM-DD (default: ALL)")
    parser.add_argument("--tolerance", default=None, help="Optional non-negative Decimal tolerance (default: profile value)")
    args = parser.parse_args()

    def _req_date(val: Optional[str], flag: str) -> Optional[date]:
        if val is None:
            return None
        d = parse_iso_date(val)
        if d is None:
            print(f"[FATAL] Invalid {flag}: '{val}'. Must be YYYY-MM-DD.")
            sys.exit(1)
        return d

    as_of = _req_date(args.as_of_date, "--as-of-date")
    start_dt = _req_date(args.start_date, "--start-date")
    end_dt = _req_date(args.end_date, "--end-date")

    tol = None
    if args.tolerance is not None:
        try:
            tol = Decimal(args.tolerance)
        except (InvalidOperation, ValueError):
            print(f"[FATAL] Invalid --tolerance: '{args.tolerance}'. Must be a valid Decimal.")
            sys.exit(1)
        if not tol.is_finite() or tol < ZERO:
            print(f"[FATAL] --tolerance must be finite and non-negative: {args.tolerance}")
            sys.exit(1)

    t0 = time.perf_counter()
    try:
        res = reconcile(
            orders_csv=args.orders,
            settlements_csv=args.settlements,
            profile_path=args.profile,
            output_xlsx=args.output,
            as_of_date=as_of,
            start_date=start_dt,
            end_date=end_dt,
            tolerance=tol,
            returns_csv=args.returns,
            bank_batches_csv=args.bank_batches,
        )
    except Exception as exc:
        print(f"[FATAL] {type(exc).__name__}: {exc}")
        sys.exit(1)

    elapsed = time.perf_counter() - t0
    exact = res["status_counts"].get("EXACT_MATCH", 0)
    extra = ""
    if args.returns:
        extra += f" returns_bridged={res['returns_bridged']}"
    if args.bank_batches:
        extra += f" batch_mismatches={res['bank_tieout_mismatches']}"
    print(
        f"[DONE] audited={res['unique_orders_audited']} exact={exact} "
        f"disputes={res['dispute_count']} claimable_leakage={res['totals']['claimable_leakage']} "
        f"account_level={res['totals']['account_level_total']} "
        f"tie_out_var={res['totals']['tie_out_variance']}{extra}"
    )
    print(f"[METRIC] OMNI_Recon executed in {elapsed:.3f} seconds.")
    sys.exit(0)


if __name__ == "__main__":
    main()
