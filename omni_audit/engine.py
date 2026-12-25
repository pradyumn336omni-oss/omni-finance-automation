"""OMNI Audit Engine V6.3: streaming ledger auditor + Excel compiler.

Deterministic, zero-LLM financial invoice auditor built on exact Decimal
arithmetic and constant-memory Excel streaming.

Memory model: xlsxwriter constant_memory=True flushes each worksheet row to
disk as soon as the next row on that sheet begins. RAM stays O(1) in row
count; only per-column width counters and flat/per-currency Decimal
accumulators live in memory.

V6.3 upgrades over V6.2:
- Optional discount_amount support in core reconciliation gate:
  subtotal + tax - discount == total, with strict fail-closed parsing and
  accounting bounds check (0 <= discount <= subtotal for non-negative subtotal).
  Fully backward-compatible (assumes 0.00 when no discount column is present).
- Dedicated currency column support with strict ISO-4217 validation and
  cross-checking against inline money symbols/codes, eliminating false
  UNSPECIFIED buckets and catching blank/non-ISO/conflicting currency rows.
- Extended multi-character currency prefix whitelist (C$, CA$, US$, A$, AU$,
  Rs., Rs) while keeping scientific notation (e.g. 4.0588e+07) fail-closed
  with an explicit SCIENTIFIC_NOTATION_LOSSY diagnostic note.
- Preserves exact CLI contract, stdout metrics line, 4-tuple return, and
  3-tab workbook compatibility for api_bridge.py and n8n automation.
"""
from __future__ import annotations

import csv
import os
import re
import shutil
import sys
import tempfile
import time
from collections import defaultdict
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from typing import Dict, List, Optional, Tuple

import xlsxwriter

CENT = Decimal("0.01")
RATE_PRECISION = Decimal("0.0001")
ZERO = Decimal("0.00")
MONEY_GUARD = Decimal("999999999999")  # above this, write as text to protect float precision
NUMBER_FORMAT = "#,##0.00"
PERCENT_FORMAT = "0.00%"

# Detect ambiguous comma-only thousands strings (e.g. "1,000") assumed as US thousands
AMBIG_CONVENTION = re.compile(r"^\d{1,3}(,\d{3})+$")

# Detect lossy scientific notation (e.g. "4.0588e+07", "-1.2e5", "$1.63e+10")
_SCI_NOTATION_RE = re.compile(
    r"^\(?[+-]?(?:CA\$|US\$|AU\$|C\$|A\$|RS\.|RS|[$€£¥₹])?\s*[+-]?\d+(?:\.\d+)?[eE][+-]?\d+\)?$",
    re.IGNORECASE,
)

# Strict ISO-4217 currency codes accepted in a dedicated currency column
VALID_ISO_CURRENCIES = frozenset({
    "USD", "EUR", "GBP", "INR", "JPY", "CAD", "AUD", "CHF",
    "SGD", "AED", "NZD", "CNY", "HKD", "SEK", "NOK", "DKK",
    "MXN", "BRL", "ZAR",
})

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
# Order multi-character tokens BEFORE single-character symbols so C$ matches before $
_MARKER_PATTERN = r"(?:CA\$|US\$|AU\$|C\$|A\$|RS\.|RS|USD|EUR|GBP|JPY|INR|CAD|AUD|CHF|\$|€|£|¥|₹)"
_CURRENCY_PREFIX_RE = re.compile(rf"^({_MARKER_PATTERN})\s*", re.IGNORECASE)
_CURRENCY_SUFFIX_RE = re.compile(rf"\s*({_MARKER_PATTERN})$", re.IGNORECASE)

# ---------------------------------------------------------------- header mapping
ROLE_ALIASES: Dict[str, List[str]] = {
    "subtotal": ["subtotal", "subtotalamount", "netamount", "nettotal",
                 "amountnet", "subtotalextax", "net", "sub_total",
                 "sumofitems", "itemstotal", "lineitemtotal"],
    "tax":      ["tax", "taxamount", "vat", "gst", "salestax", "taxtotal",
                 "vatamount", "gstamount", "cess", "totaltax", "hst"],
    "discount": ["discount", "discountamount", "discamount", "discounttotal",
                 "totaldiscount", "tradediscount", "rebate"],
    "total":    ["total", "totalamount", "grandtotal", "grandtotalamount",
                 "invoicetotal", "finaltotal", "amountdue", "totaldue",
                 "grossamount", "totalincltax", "totalincl"],
    "currency": ["currency", "currencycode", "curr", "ccy", "isocurrency",
                 "invoicecurrency"],
}
REQUIRED = ("subtotal", "total")
OPTIONAL_SILENT_ROLES = frozenset({"discount", "currency"})


def _norm(s: str) -> str:
    """Normalize header name: lowercase, keep only alphanumerics."""
    return "".join(ch for ch in str(s).lower() if ch.isalnum())


def map_headers(fieldnames: List[str]) -> Tuple[Dict[str, int], List[str]]:
    """Return (roles, warnings).

    roles: role -> column index.
    Strategy: exact normalized match first, then word-boundary substring fallback
    with guards preventing 'subtotal...' from matching 'total', rate/pct/id
    columns from matching money roles, and fx-rate columns from matching currency.
    Duplicate headers are reported in warnings (first occurrence wins).
    """
    norm_index: Dict[str, int] = {}
    warnings: List[str] = []
    for idx, h in enumerate(fieldnames or []):
        nh = _norm(h)
        if nh and nh not in norm_index:
            norm_index[nh] = idx
        elif nh:
            warnings.append(f"duplicate header ignored: '{h}'")

    roles: Dict[str, int] = {}
    for role, aliases in ROLE_ALIASES.items():
        target_idx: Optional[int] = None
        for alias in aliases:
            if alias in norm_index:
                target_idx = norm_index[alias]
                break
        if target_idx is None:
            taken = set(roles.values())
            for idx, h in enumerate(fieldnames or []):
                if idx in taken:
                    continue
                nh = _norm(h)
                if role == "total" and nh.startswith("sub"):
                    continue
                if role in ("tax", "discount") and any(
                    tok in nh for tok in ("rate", "pct", "percent", "taxid", "vatid", "gstin")
                ):
                    continue
                if role == "currency" and any(
                    tok in nh for tok in ("rate", "exchange", "fx")
                ):
                    continue
                h_lower = h.lower()
                if any(re.search(
                    rf"(^|[^a-z0-9]){re.escape(alias)}([^a-z0-9]|$)",
                    h_lower
                ) for alias in aliases):
                    target_idx = idx
                    warnings.append(
                        f"role '{role}' matched by substring: '{h}'")
                    break
        if target_idx is None:
            if role not in OPTIONAL_SILENT_ROLES:
                warnings.append(f"no column matched role '{role}'")
        else:
            roles[role] = target_idx
    return roles, warnings


# ---------------------------------------------------------------- money parsing
def is_scientific_notation(raw: object) -> bool:
    """Return True if raw string looks like lossy scientific notation (e.g. 4.05e+07)."""
    if raw is None:
        return False
    s = str(raw).strip()
    return bool(s and _SCI_NOTATION_RE.fullmatch(s))


def validate_currency_column(raw: object) -> Tuple[Optional[str], bool]:
    """Strictly validate a dedicated ISO-4217 currency column value.

    Requires exact uppercase 3-letter ISO code with no surrounding whitespace,
    symbols, full names, or invalid placeholders (e.g. 'XXX', 'usd', 'GBP ').
    """
    if raw is None:
        return None, False
    s = str(raw)
    if s in VALID_ISO_CURRENCIES:
        return s, True
    return None, False


def _strip_single_currency(text: str) -> Tuple[str, Optional[str], bool]:
    """Strip at most one leading or trailing currency marker.

    Returns (remainder, iso_code, ok). ok=False if both ends contain markers.
    """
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


def parse_monetary_value(raw: object) -> Tuple[Decimal, bool, Optional[str], bool]:
    """Parse messy money text to (Decimal, ok, currency_code, is_ambiguous).

    Strict whitelist policy:
    - Garbage NEVER silently becomes 0.00.
    - Supports single leading/trailing currency symbol, multi-char prefix
      ('C$', 'US$', 'A$', 'Rs.'), or ISO code, either outside or inside
      sign/accounting parens (e.g. '-$1,234.56', '($1,234.56)', 'C$9,614.10',
      '$-1,234.56', '$(1,234.56)', '€1.234,56').
    - Rejects scientific notation ('4.0588e+07', lossy truncation), double
      negatives ('(-12.30)', '$(-12.30)'), duplicate currency markers
      ('$$123', '$100 USD'), en/em dashes, percentages ('15%'), and embedded
      letters ('abc123', '1O0').
    - EU/US disambiguation by separator position; ambiguous shapes ('1.234',
      '1.2.3', '00,005') are refused.
    - Comma-only thousands ('1,000') are accepted under US convention and
      flagged via is_ambiguous=True for Audit Summary transparency.
    """
    if raw is None:
        return ZERO, False, None, False
    s = str(raw).strip()
    if not s or s.lower() in {"none", "null", "n/a", "na", "-", "--", "nan"}:
        return ZERO, False, None, False
    if s[0] in "\u2013\u2014":
        return ZERO, False, None, False
    s = s.replace("\u2212", "-")

    # 1. Strip outer currency marker if present (e.g. "$ -100", "C$100", "100 USD")
    s, currency, ok_cur = _strip_single_currency(s)
    if not ok_cur or not s:
        return ZERO, False, None, False

    # 2. Strip outer sign or accounting parentheses (at most once)
    sign = 1
    if s.startswith("(") and s.endswith(")"):
        s = s[1:-1].strip()
        sign = -1
        if not s or s[0] in "-+\u2013\u2014":
            return ZERO, False, None, False
    elif s.startswith("-"):
        s = s[1:].strip()
        sign = -1
    elif s.startswith("+"):
        s = s[1:].strip()

    if not s:
        return ZERO, False, None, False

    # 3. Allow currency marker inside sign/parens if none was stripped outside
    #    (e.g. "-$1,234.56", "($1,234.56)", "(-C$100)" is already rejected above)
    if currency is None:
        s, currency, ok_cur = _strip_single_currency(s)
        if not ok_cur or not s:
            return ZERO, False, None, False

    # After stripping at most one currency and one sign/paren pair, only digits,
    # '.', and ',' may remain (no spaces, no scientific 'e', no second sign/currency).
    if any(ch.isspace() for ch in s):
        return ZERO, False, None, False
    if not re.fullmatch(r"\d[\d.,]*", s):
        return ZERO, False, None, False

    is_ambiguous = False
    if "." in s and "," in s:
        last_dot = s.rfind(".")
        last_comma = s.rfind(",")
        if last_comma > last_dot:
            integer, fraction = s[:last_comma], s[last_comma + 1:]
            if not re.fullmatch(r"\d{1,3}(?:\.\d{3})+", integer):
                return ZERO, False, None, False
            core = integer.replace(".", "") + "." + fraction
        else:
            integer, fraction = s[:last_dot], s[last_dot + 1:]
            if not re.fullmatch(r"\d{1,3}(?:,\d{3})+", integer):
                return ZERO, False, None, False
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
                return ZERO, False, None, False
            core = "".join(parts)
            is_ambiguous = bool(AMBIG_CONVENTION.fullmatch(s))
        else:
            return ZERO, False, None, False
    elif "." in s:
        parts = s.split(".")
        if len(parts) > 2:
            return ZERO, False, None, False
        if len(parts) == 2 and len(parts[-1]) == 3 and parts[0] != "0":
            return ZERO, False, None, False
        core = s
    else:
        core = s

    try:
        dec = Decimal(core)
        if not dec.is_finite():
            return ZERO, False, None, False
        dec = dec.quantize(CENT, rounding=ROUND_HALF_UP)
    except (InvalidOperation, ValueError, OverflowError):
        return ZERO, False, None, False
    return (sign * dec), True, currency, is_ambiguous


def normalize_monetary_value(raw: object) -> Tuple[Decimal, bool]:
    """Backward-compatible wrapper returning (Decimal, ok)."""
    val, ok, _, _ = parse_monetary_value(raw)
    return val, ok


# ---------------------------------------------------------------- atomic save
def _atomic_move(tmp_path: str, final_path: str) -> None:
    """Atomically promote tmp -> final. Falls back to shutil.move for cross-volume."""
    try:
        os.replace(tmp_path, final_path)   # atomic on POSIX and same-volume NTFS
    except OSError:
        shutil.move(tmp_path, final_path)  # cross-volume fallback (not atomic)


def _fmt_summary_money(val: Decimal) -> object:
    """Return float for normal values, or string above MONEY_GUARD."""
    q = val.quantize(CENT, rounding=ROUND_HALF_UP)
    return str(q) if abs(q) > MONEY_GUARD else float(q)


# ---------------------------------------------------------------- main compiler
def compile_excel_dashboard(
    input_csv_path: str,
    output_xlsx_path: str,
    tolerance: Decimal = ZERO,
    progress_every: int = 5000,
) -> Tuple[int, int, int, int]:
    """Audit subtotal+tax(-discount)==total & currency integrity per row; compile .xlsx.

    Args:
        input_csv_path: path to input CSV (utf-8 or utf-8-sig)
        output_xlsx_path: path to output xlsx (will be overwritten atomically)
        tolerance: max abs(delta) for VERIFIED_ACTIVE (default: exact match)
        progress_every: print progress every N rows (0 to disable)

    Returns:
        (total_rows, verified, quarantined, ambiguous)

    Raises:
        FileNotFoundError: if input_csv_path doesn't exist
        ValueError: if CSV is empty, invalid parameters, or missing required columns
    """
    if not os.path.exists(input_csv_path):
        raise FileNotFoundError(f"input csv missing: {input_csv_path}")

    if not tolerance.is_finite() or tolerance < ZERO:
        raise ValueError("tolerance must be a finite, non-negative Decimal")
    if progress_every < 0:
        raise ValueError("progress_every cannot be negative")
    if os.path.realpath(input_csv_path) == os.path.realpath(output_xlsx_path):
        raise ValueError("input and output paths must not be identical")

    output_dir = os.path.dirname(os.path.abspath(output_xlsx_path)) or os.curdir
    fd, tmp_path = tempfile.mkstemp(prefix=".omni-audit-", suffix=".tmp", dir=output_dir)
    os.close(fd)
    wb = xlsxwriter.Workbook(tmp_path, {"constant_memory": True})
    ws_master = wb.add_worksheet("Master Audit Ledger")
    ws_quar = wb.add_worksheet("Quarantine Vault")
    ws_sum = wb.add_worksheet("Audit Summary")

    fmts = {
        "header": wb.add_format({"bold": True, "font_color": "FFFFFF",
                                 "bg_color": "1F4E78", "border": 1, "align": "center"}),
        "qheader": wb.add_format({"bold": True, "font_color": "FFFFFF",
                                  "bg_color": "800000", "border": 1, "align": "center"}),
        "body": wb.add_format({"border": 1}),
        "fail": wb.add_format({"border": 1, "bold": True,
                               "font_color": "9C0006", "bg_color": "FFC7CE"}),
        "ok": wb.add_format({"border": 1, "bold": True,
                             "font_color": "006100", "bg_color": "E2EFDA"}),
        "money": wb.add_format({"border": 1, "num_format": NUMBER_FORMAT, "align": "right"}),
        "money_fail": wb.add_format({"border": 1, "num_format": NUMBER_FORMAT,
                                     "align": "right", "bold": True,
                                     "font_color": "9C0006", "bg_color": "FFC7CE"}),
        "pct": wb.add_format({"border": 1, "num_format": PERCENT_FORMAT, "align": "right"}),
        "pct_fail": wb.add_format({"border": 1, "num_format": PERCENT_FORMAT,
                                   "align": "right", "bold": True,
                                   "font_color": "9C0006", "bg_color": "FFC7CE"}),
        "guard": wb.add_format({"border": 1, "align": "right", "font_color": "9C5500"}),
    }

    metrics = {
        "total": 0,
        "verified": 0,
        "mismatch": 0,
        "currency_mismatch": 0,
        "parse": 0,
        "parse_readable_count": 0,
        "unreadable_total_count": 0,
        "wide": 0,
        "ambiguous": 0,
        "has_discount": False,
        "has_currency_col": False,
        "verified_total": ZERO,
        "mismatched_total": ZERO,
        "parse_readable_total": ZERO,
        "net_math_delta": ZERO,
        "abs_math_delta": ZERO,
        "verified_by_currency": defaultdict(lambda: ZERO),
        "mismatched_by_currency": defaultdict(lambda: ZERO),
        "parse_readable_by_currency": defaultdict(lambda: ZERO),
        "net_delta_by_currency": defaultdict(lambda: ZERO),
        "abs_delta_by_currency": defaultdict(lambda: ZERO),
    }

    try:
        with open(input_csv_path, newline="", encoding="utf-8-sig") as f:
            reader = csv.reader(f)
            try:
                raw_headers = next(reader)
            except StopIteration:
                raise ValueError("input csv is empty (no header row)")

            roles, dup_notes = map_headers(raw_headers)
            missing = [r for r in REQUIRED if r not in roles]
            if missing:
                raise ValueError(
                    f"missing required column(s) {missing}; found: {raw_headers}")

            sub_i = roles["subtotal"]
            tot_i = roles["total"]
            tax_i = roles.get("tax")
            disc_i = roles.get("discount")
            cur_i = roles.get("currency")

            metrics["has_discount"] = disc_i is not None
            metrics["has_currency_col"] = cur_i is not None

            money_cols = {sub_i, tot_i}
            if tax_i is not None:
                money_cols.add(tax_i)
            if disc_i is not None:
                money_cols.add(disc_i)

            n = len(raw_headers)
            added_headers = [
                "DETECTED_CURRENCY",
                "IMPLIED_TAX_RATE",
                "OMNI_STATUS",
                "ACTION_QUEUE",
                "MATHEMATICAL_DELTA",
                "OMNI_NOTE",
            ]
            out_headers = list(raw_headers) + added_headers
            col_idx = {
                "currency": n,
                "tax_rate": n + 1,
                "status": n + 2,
                "queue": n + 3,
                "delta": n + 4,
                "note": n + 5,
            }

            for ws, fh in ((ws_master, fmts["header"]), (ws_quar, fmts["qheader"])):
                for c, h in enumerate(out_headers):
                    ws.write(0, c, h, fh)
                ws.freeze_panes(1, 0)

            widths = [min(len(str(h)), 60) for h in out_headers]
            m_row = q_row = 1
            money_dec: Dict[int, Decimal] = {}

            for cells in reader:
                metrics["total"] += 1
                if progress_every and metrics["total"] % progress_every == 0:
                    print(f"[progress] {metrics['total']} rows audited...")

                notes: List[str] = []
                if len(cells) > n:
                    metrics["wide"] += 1
                    notes.append(f"WIDE_ROW_TRUNCATED({len(cells)-n} extra cells)")
                    cells = cells[:n]
                elif len(cells) < n:
                    cells = cells + [""] * (n - len(cells))

                sub, sub_ok, sub_cur, sub_amb = parse_monetary_value(cells[sub_i])
                tot, tot_ok, tot_cur, tot_amb = parse_monetary_value(cells[tot_i])

                if tax_i is None:
                    tax, tax_ok, tax_cur, tax_amb = ZERO, True, None, False
                    notes.append("TAX_COLUMN_MISSING(assumed 0.00)")
                else:
                    tax, tax_ok, tax_cur, tax_amb = parse_monetary_value(cells[tax_i])

                if disc_i is None:
                    disc, disc_ok, disc_cur, disc_amb = ZERO, True, None, False
                else:
                    disc, disc_ok, disc_cur, disc_amb = parse_monetary_value(cells[disc_i])

                if cur_i is None:
                    col_cur, col_cur_ok, raw_cur_val = None, True, ""
                else:
                    raw_cur_val = cells[cur_i]
                    col_cur, col_cur_ok = validate_currency_column(raw_cur_val)

                money_dec.clear()
                money_dec[sub_i] = sub
                money_dec[tot_i] = tot
                if tax_i is not None:
                    money_dec[tax_i] = tax
                if disc_i is not None:
                    money_dec[disc_i] = disc

                inline_currencies = {
                    c for c, ok in (
                        (sub_cur, sub_ok),
                        (tax_cur, tax_ok),
                        (disc_cur, disc_ok),
                        (tot_cur, tot_ok),
                    )
                    if ok and c is not None
                }
                all_row_currencies_set = set(inline_currencies)
                if cur_i is not None and col_cur_ok and col_cur is not None:
                    all_row_currencies_set.add(col_cur)
                row_currencies = sorted(all_row_currencies_set)

                if cur_i is not None and not col_cur_ok:
                    if len(row_currencies) > 1:
                        detected_currency = "MIXED(" + "/".join(row_currencies) + ")"
                    else:
                        detected_currency = "INVALID_CURRENCY"
                elif len(row_currencies) == 0:
                    detected_currency = "UNSPECIFIED"
                elif len(row_currencies) == 1:
                    detected_currency = row_currencies[0]
                else:
                    detected_currency = "MIXED(" + "/".join(row_currencies) + ")"

                implied_rate: Optional[Decimal] = None
                if sub_ok and tax_ok and sub != ZERO and len(row_currencies) <= 1:
                    try:
                        rate_val = (tax / sub).quantize(RATE_PRECISION, rounding=ROUND_HALF_UP)
                        if rate_val.is_finite():
                            implied_rate = rate_val
                    except (InvalidOperation, ZeroDivisionError, OverflowError):
                        implied_rate = None

                # Audit gate (priority: PARSE_ERROR -> CURRENCY_MISMATCH -> MATH/DISCOUNT -> VERIFIED)
                if not (sub_ok and tot_ok and tax_ok and disc_ok):
                    field_checks = [
                        ("subtotal", sub_ok, cells[sub_i]),
                        ("tax", tax_ok, cells[tax_i] if tax_i is not None else ""),
                        ("discount", disc_ok, cells[disc_i] if disc_i is not None else ""),
                        ("total", tot_ok, cells[tot_i]),
                    ]
                    bad = [nm for nm, ok, _ in field_checks if not ok]
                    sci_fields = [
                        nm for nm, ok, raw_v in field_checks
                        if not ok and is_scientific_notation(raw_v)
                    ]
                    status = "PARSE_ERROR"
                    action_queue = "DATA_REMEDIATION"
                    delta: Optional[Decimal] = None
                    ok_row = False
                    if sci_fields:
                        notes.append("SCIENTIFIC_NOTATION_LOSSY(" + ",".join(sci_fields) + ")")
                    notes.append("unparseable: " + ",".join(bad))
                    metrics["parse"] += 1
                    if tot_ok:
                        tot_bucket = tot_cur or (col_cur if col_cur_ok else None) or "UNSPECIFIED"
                        metrics["parse_readable_count"] += 1
                        metrics["parse_readable_total"] += tot
                        metrics["parse_readable_by_currency"][tot_bucket] += tot
                    else:
                        metrics["unreadable_total_count"] += 1
                elif len(row_currencies) > 1 or (cur_i is not None and not col_cur_ok):
                    status = "CURRENCY_MISMATCH"
                    action_queue = "ACCOUNTING_REVIEW"
                    delta = None
                    ok_row = False
                    if cur_i is not None and not col_cur_ok:
                        label = "<BLANK>" if raw_cur_val == "" else raw_cur_val
                        notes.append(f"INVALID_CURRENCY_COL({label})")
                    if len(row_currencies) > 1:
                        notes.append(f"MIXED_ROW_CURRENCIES({','.join(row_currencies)})")
                    metrics["currency_mismatch"] += 1
                    if sub_amb or tax_amb or disc_amb or tot_amb:
                        metrics["ambiguous"] += 1
                else:
                    if sub_amb or tax_amb or disc_amb or tot_amb:
                        metrics["ambiguous"] += 1
                    expected_tot = sub + tax - disc
                    delta = tot - expected_tot

                    discount_violation: Optional[str] = None
                    if disc_i is not None:
                        if disc < ZERO:
                            discount_violation = f"INVALID_DISCOUNT(negative: {disc})"
                        elif sub >= ZERO and disc > sub:
                            discount_violation = f"INVALID_DISCOUNT(exceeds subtotal: {disc} > {sub})"

                    if abs(delta) <= tolerance and discount_violation is None:
                        status = "VERIFIED_ACTIVE"
                        action_queue = "NONE"
                        ok_row = True
                        metrics["verified"] += 1
                        metrics["verified_total"] += tot
                        metrics["verified_by_currency"][detected_currency] += tot
                    else:
                        status = "CRITICAL_MISMATCH"
                        action_queue = "ACCOUNTING_REVIEW"
                        ok_row = False
                        if discount_violation is not None:
                            notes.append(discount_violation)
                        if abs(delta) > tolerance:
                            notes.append(f"MATH_MISMATCH(expected {expected_tot}, got {tot})")
                        metrics["mismatch"] += 1
                        metrics["mismatched_total"] += tot
                        metrics["mismatched_by_currency"][detected_currency] += tot
                        metrics["net_math_delta"] += delta
                        metrics["abs_math_delta"] += abs(delta)
                        metrics["net_delta_by_currency"][detected_currency] += delta
                        metrics["abs_delta_by_currency"][detected_currency] += abs(delta)

                rate_display = "" if implied_rate is None else f"{implied_rate * 100:.2f}%"
                full_row = list(cells) + [
                    detected_currency,
                    rate_display,
                    status,
                    action_queue,
                    "" if delta is None else str(delta),
                    "; ".join(notes),
                ]

                for c, val in enumerate(full_row):
                    widths[c] = max(widths[c], min(len(str(val)), 60))

                _write_row(
                    ws_master, m_row, full_row, money_dec, money_cols,
                    delta, implied_rate, col_idx, status, fmts
                )
                m_row += 1

                if not ok_row:
                    _write_row(
                        ws_quar, q_row, full_row, money_dec, money_cols,
                        delta, implied_rate, col_idx, status, fmts
                    )
                    q_row += 1

            last_col = len(out_headers) - 1
            if m_row > 1:
                ws_master.autofilter(0, 0, m_row - 1, last_col)
            if q_row > 1:
                ws_quar.autofilter(0, 0, q_row - 1, last_col)

        summary_data = _summary_data(metrics, input_csv_path, tolerance, dup_notes)
        _write_summary(ws_sum, summary_data, fmts)

        for ws in (ws_master, ws_quar):
            for i, w in enumerate(widths):
                ws.set_column(i, i, max(w + 2, 10))
        sum_field_w = max((len(k) for k, _ in summary_data), default=5)
        sum_val_w = max((len(str(v)) for _, v in summary_data), default=5)
        ws_sum.set_column(0, 0, max(sum_field_w + 2, 18))
        ws_sum.set_column(1, 1, max(sum_val_w + 2, 22))

        wb.close()
        _atomic_move(tmp_path, output_xlsx_path)
        quarantined = metrics["mismatch"] + metrics["parse"] + metrics["currency_mismatch"]
        return (metrics["total"], metrics["verified"], quarantined, metrics["ambiguous"])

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


def _write_row(
    ws, row_idx, full_row, money_dec, money_cols,
    delta, implied_rate, col_idx, status, fmts
):
    """Write a single row with appropriate formatting.

    For PARSE_ERROR rows, money columns show the raw CSV text (not 0.00)
    so the auditor sees what was actually in the file.
    """
    is_parse_error = status == "PARSE_ERROR"
    ok_row = status == "VERIFIED_ACTIVE"

    for c, val in enumerate(full_row):
        if c in money_cols:
            if is_parse_error:
                ws.write_string(row_idx, c, str(val) if val else "", fmts["fail"])
            else:
                dec = money_dec[c]
                if abs(dec) > MONEY_GUARD:
                    ws.write_string(row_idx, c, str(dec), fmts["guard"])
                else:
                    fmt = fmts["money"] if ok_row else fmts["money_fail"]
                    ws.write_number(
                        row_idx, c,
                        float(dec.quantize(CENT, rounding=ROUND_HALF_UP)),
                        fmt,
                    )
        elif c == col_idx["tax_rate"]:
            if implied_rate is None:
                ws.write_string(row_idx, c, "", fmts["body"] if ok_row else fmts["fail"])
            elif abs(implied_rate) > MONEY_GUARD:
                ws.write_string(row_idx, c, str(implied_rate), fmts["guard"])
            else:
                fmt = fmts["pct"] if ok_row else fmts["pct_fail"]
                ws.write_number(row_idx, c, float(implied_rate), fmt)
        elif c == col_idx["delta"]:
            if delta is None:
                ws.write_string(row_idx, c, "", fmts["body"] if ok_row else fmts["fail"])
            elif abs(delta) > MONEY_GUARD:
                ws.write_string(row_idx, c, str(delta), fmts["guard"])
            else:
                fmt = fmts["money"] if ok_row else fmts["money_fail"]
                ws.write_number(
                    row_idx, c,
                    float(delta.quantize(CENT, rounding=ROUND_HALF_UP)),
                    fmt,
                )
        elif c == col_idx["status"]:
            fmt = fmts["ok"] if ok_row else fmts["fail"]
            ws.write_string(row_idx, c, str(val), fmt)
        else:
            fmt = fmts["body"] if ok_row else fmts["fail"]
            ws.write_string(row_idx, c, "" if val is None else str(val), fmt)


def _summary_data(metrics, input_csv_path, tolerance, dup_notes):
    """Return summary data as list of (key, value) tuples with currency isolation."""
    v_by_cur = metrics.get("verified_by_currency") or {}
    m_by_cur = metrics.get("mismatched_by_currency") or {}
    p_by_cur = metrics.get("parse_readable_by_currency") or {}
    nd_by_cur = metrics.get("net_delta_by_currency") or {}
    ad_by_cur = metrics.get("abs_delta_by_currency") or {}

    all_currencies = sorted(set(v_by_cur.keys()) | set(m_by_cur.keys()) | set(p_by_cur.keys()))
    is_mixed = len(all_currencies) > 1

    vt = metrics.get("verified_total", ZERO)
    mt = metrics.get("mismatched_total", metrics.get("quarantined_total", ZERO))
    pt = metrics.get("parse_readable_total", ZERO)
    nd = metrics.get("net_math_delta", ZERO)
    ad = metrics.get("abs_math_delta", ZERO)

    has_discount = bool(metrics.get("has_discount", False))
    verified_label = (
        "VERIFIED (subtotal+tax-discount==total)"
        if has_discount
        else "VERIFIED (subtotal+tax==total)"
    )

    rows: List[Tuple[str, object]] = [
        ("SOURCE FILE", os.path.basename(input_csv_path)),
        ("ROWS ANALYZED", metrics["total"]),
        (verified_label, metrics["verified"]),
        ("CRITICAL MISMATCH", metrics["mismatch"]),
        ("CURRENCY MISMATCH (mixed/invalid currency)", metrics.get("currency_mismatch", 0)),
        ("PARSE ERROR (unparseable money)", metrics["parse"]),
        ("PARSE ERROR - READABLE TOTALS COUNT", metrics.get("parse_readable_count", 0)),
        ("UNREADABLE TOTALS COUNT", metrics.get("unreadable_total_count", 0)),
        ("WIDE ROWS TRUNCATED", metrics["wide"]),
        ("AMBIGUOUS FORMAT (convention assumed)", metrics["ambiguous"]),
    ]

    if is_mixed:
        suppressed = "SUPPRESSED (mixed currencies - see breakdown below)"
        rows.extend([
            ("SUM OF VERIFIED TOTALS", suppressed),
            ("SUM OF MISMATCHED TOTALS", suppressed),
            ("SUM OF PARSE-ERROR READABLE TOTALS", suppressed),
            ("NET MATH DELTA (MISMATCHED)", suppressed),
            ("ABS MATH DELTA (MISMATCHED)", suppressed),
        ])
        for cur in all_currencies:
            if cur in v_by_cur:
                rows.append((f"VERIFIED TOTAL [{cur}]", _fmt_summary_money(v_by_cur[cur])))
            if cur in m_by_cur:
                rows.append((f"MISMATCHED TOTAL [{cur}]", _fmt_summary_money(m_by_cur[cur])))
            if cur in p_by_cur:
                rows.append((f"PARSE-ERROR READABLE TOTAL [{cur}]", _fmt_summary_money(p_by_cur[cur])))
            if cur in nd_by_cur:
                rows.append((f"NET MATH DELTA [{cur}]", _fmt_summary_money(nd_by_cur[cur])))
            if cur in ad_by_cur:
                rows.append((f"ABS MATH DELTA [{cur}]", _fmt_summary_money(ad_by_cur[cur])))
    else:
        rows.extend([
            ("SUM OF VERIFIED TOTALS", _fmt_summary_money(vt)),
            ("SUM OF MISMATCHED TOTALS", _fmt_summary_money(mt)),
            ("SUM OF PARSE-ERROR READABLE TOTALS", _fmt_summary_money(pt)),
            ("NET MATH DELTA (MISMATCHED)", _fmt_summary_money(nd)),
            ("ABS MATH DELTA (MISMATCHED)", _fmt_summary_money(ad)),
        ])

    if is_mixed:
        format_note = "symbol-less numbers; source currencies mixed (blended totals suppressed)"
    elif not all_currencies or all_currencies == ["UNSPECIFIED"]:
        format_note = "symbol-less numbers; no currency symbols detected"
    else:
        format_note = f"symbol-less numbers; single currency detected ({all_currencies[0]})"

    rows.extend([
        ("DETECTED CURRENCIES", ", ".join(all_currencies) if all_currencies else "none"),
        ("TOLERANCE", str(tolerance)),
        ("GATE", "exact Decimal equality" if tolerance == ZERO
         else f"Decimal equality within {tolerance}"),
        ("AUDIT SCOPE", "monetary arithmetic & currency integrity (non-monetary ERP fields not audited)"),
        ("FORMAT NOTE", format_note),
        ("HEADER NOTES", "; ".join(dup_notes) if dup_notes else "none"),
    ])
    return rows


def _write_summary(ws_sum, summary_data, fmts):
    """Write the Audit Summary sheet."""
    ws_sum.write(0, 0, "METRIC", fmts["header"])
    ws_sum.write(0, 1, "VALUE", fmts["header"])
    for i, (k, v) in enumerate(summary_data, start=1):
        ws_sum.write(i, 0, k, fmts["body"])
        if isinstance(v, float):
            if abs(v) > float(MONEY_GUARD):
                ws_sum.write_string(i, 1, str(v), fmts["guard"])
            else:
                ws_sum.write_number(i, 1, v, fmts["money"])
        else:
            ws_sum.write(i, 1, v, fmts["body"])


if __name__ == "__main__":
    if len(sys.argv) < 3:
        print("usage: python engine.py <input.csv> <output.xlsx> [tolerance]")
        print("  tolerance: optional non-negative Decimal (e.g., '0.01' for 1-cent tolerance)")
        sys.exit(2)
    in_file = sys.argv[1]
    out_file = sys.argv[2]

    if os.path.realpath(in_file) == os.path.realpath(out_file):
        print("[FATAL] Input and output paths must not be identical.")
        sys.exit(1)

    tol = ZERO
    if len(sys.argv) > 3:
        try:
            tol = Decimal(sys.argv[3])
        except (InvalidOperation, ValueError, OverflowError):
            print(f"[FATAL] Invalid tolerance value: '{sys.argv[3]}'. Must be a valid Decimal.")
            sys.exit(1)
        if not tol.is_finite() or tol < ZERO:
            print(f"[FATAL] Tolerance must be finite and non-negative: {sys.argv[3]}")
            sys.exit(1)

    start_time = time.perf_counter()
    try:
        t, v, q, a = compile_excel_dashboard(in_file, out_file, tolerance=tol)
    except Exception as exc:
        print(f"[FATAL] {type(exc).__name__}: {exc}")
        sys.exit(1)
    exec_time = time.perf_counter() - start_time
    print(f"[DONE] rows={t} verified={v} quarantined={q} ambiguous={a}")
    print(f"[METRIC] OMNI_Audit executed in {exec_time:.3f} seconds.")
    sys.exit(0)