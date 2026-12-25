"""Unit and integration tests for OMNI Audit Engine V6.3.

Run with:  python test_engine.py
Or:        pytest test_engine.py -v
"""
import csv
import os
import shutil
import subprocess
import sys
import tempfile
import unittest
from decimal import Decimal

import openpyxl

from engine import (
    compile_excel_dashboard,
    is_scientific_notation,
    normalize_monetary_value,
    parse_monetary_value,
    validate_currency_column,
    map_headers,
    _summary_data,
    MONEY_GUARD,
)


class TestNormalizeMonetaryValue(unittest.TestCase):
    """Tests for normalize_monetary_value() and parse_monetary_value()."""

    def test_valid_integer(self):
        result, ok = normalize_monetary_value("1234")
        self.assertTrue(ok)
        self.assertEqual(result, Decimal("1234.00"))

    def test_valid_decimal(self):
        result, ok = normalize_monetary_value("1234.56")
        self.assertTrue(ok)
        self.assertEqual(result, Decimal("1234.56"))

    def test_valid_with_commas(self):
        result, ok = normalize_monetary_value("1,234.56")
        self.assertTrue(ok)
        self.assertEqual(result, Decimal("1234.56"))

    def test_valid_with_dollar_sign(self):
        val, ok, cur, amb = parse_monetary_value("$1,234.56")
        self.assertTrue(ok)
        self.assertEqual(val, Decimal("1234.56"))
        self.assertEqual(cur, "USD")
        self.assertFalse(amb)

    def test_valid_with_euro_format(self):
        val, ok, cur, amb = parse_monetary_value("€1.234,56")
        self.assertTrue(ok)
        self.assertEqual(val, Decimal("1234.56"))
        self.assertEqual(cur, "EUR")
        self.assertFalse(amb)

    def test_valid_with_inr_and_suffix_code(self):
        val1, ok1, cur1, _ = parse_monetary_value("₹1,500.00")
        self.assertTrue(ok1)
        self.assertEqual((val1, cur1), (Decimal("1500.00"), "INR"))

        val2, ok2, cur2, _ = parse_monetary_value("250.50 INR")
        self.assertTrue(ok2)
        self.assertEqual((val2, cur2), (Decimal("250.50"), "INR"))

    def test_multi_char_currency_prefixes(self):
        for raw, exp_val, exp_cur in (
            ("C$58,874,857.20", Decimal("58874857.20"), "CAD"),
            ("-C$1,234.56", Decimal("-1234.56"), "CAD"),
            ("(C$1,234.56)", Decimal("-1234.56"), "CAD"),
            ("CA$250.00", Decimal("250.00"), "CAD"),
            ("US$999.95", Decimal("999.95"), "USD"),
            ("A$450.50", Decimal("450.50"), "AUD"),
            ("Rs. 1,500.00", Decimal("1500.00"), "INR"),
            ("Rs 750.25", Decimal("750.25"), "INR"),
        ):
            val, ok, cur, _ = parse_monetary_value(raw)
            self.assertTrue(ok, f"Expected True for {raw!r}")
            self.assertEqual(val, exp_val, f"Wrong value for {raw!r}")
            self.assertEqual(cur, exp_cur, f"Wrong currency for {raw!r}")

    def test_scientific_notation_rejected_fail_closed(self):
        for raw in ("4.0588e+07", "1.6301E+10", "6.5552e+04", "-2.5e+05"):
            val, ok, cur, _ = parse_monetary_value(raw)
            self.assertFalse(ok, f"Scientific notation must fail closed: {raw!r}")
            self.assertEqual(val, Decimal("0.00"))
            self.assertTrue(is_scientific_notation(raw))

    def test_sign_outside_and_inside_currency(self):
        for raw, expected_cur in (
            ("-$1,234.56", "USD"),
            ("$-1,234.56", "USD"),
            ("($1,234.56)", "USD"),
            ("$(1,234.56)", "USD"),
            ("(1,234.56 USD)", "USD"),
            ("-€1.234,56", "EUR"),
        ):
            val, ok, cur, _ = parse_monetary_value(raw)
            self.assertTrue(ok, f"Expected True for {raw!r}")
            self.assertEqual(val, Decimal("-1234.56"), f"Wrong value for {raw!r}")
            self.assertEqual(cur, expected_cur, f"Wrong currency for {raw!r}")

    def test_eu_decimal_comma(self):
        result, ok = normalize_monetary_value("1,00")
        self.assertTrue(ok)
        self.assertEqual(result, Decimal("1.00"))

    def test_eu_decimal_comma_two_digits(self):
        result, ok = normalize_monetary_value("1234,56")
        self.assertTrue(ok)
        self.assertEqual(result, Decimal("1234.56"))

    def test_us_thousands_comma(self):
        val, ok, cur, amb = parse_monetary_value("1,234")
        self.assertTrue(ok)
        self.assertEqual(val, Decimal("1234.00"))
        self.assertIsNone(cur)
        self.assertTrue(amb)

    def test_us_thousands_comma_with_currency_is_ambiguous(self):
        val, ok, cur, amb = parse_monetary_value("$1,000")
        self.assertTrue(ok)
        self.assertEqual(val, Decimal("1000.00"))
        self.assertEqual(cur, "USD")
        self.assertTrue(amb)

    def test_us_thousands_comma_multi(self):
        result, ok = normalize_monetary_value("1,234,567")
        self.assertTrue(ok)
        self.assertEqual(result, Decimal("1234567.00"))

    def test_ambiguous_dot_three_digits_refused(self):
        result, ok = normalize_monetary_value("1.234")
        self.assertFalse(ok)

    def test_ambiguous_multi_dot_refused(self):
        result, ok = normalize_monetary_value("1.234.567")
        self.assertFalse(ok)

    def test_no_inflation_eu_decimal(self):
        result, ok = normalize_monetary_value("1,00")
        self.assertTrue(ok)
        self.assertEqual(result, Decimal("1.00"))

    def test_no_inflation_eu_sum(self):
        r1, _ = normalize_monetary_value("1,00")
        r2, _ = normalize_monetary_value("2,00")
        r3, _ = normalize_monetary_value("3,00")
        self.assertEqual(r1 + r2, r3)

    def test_negative_with_minus(self):
        result, ok = normalize_monetary_value("-5.00")
        self.assertTrue(ok)
        self.assertEqual(result, Decimal("-5.00"))

    def test_accounting_parens(self):
        result, ok = normalize_monetary_value("(12.30)")
        self.assertTrue(ok)
        self.assertEqual(result, Decimal("-12.30"))

    def test_accounting_parens_with_commas(self):
        result, ok = normalize_monetary_value("(1,234.56)")
        self.assertTrue(ok)
        self.assertEqual(result, Decimal("-1234.56"))

    def test_garbage_and_strict_whitelist_rejected(self):
        dangerous = (
            "N/A", "", None, "abc", "1.2.3", "--",
            "abc123", "123abc", "1O0", "12-34", "12/34",
            "$$$123", "C$$123", "€€€123", "$100 USD", "USD $100",
            "$12x3", ",2,038.01", "-(12.30)", "$(-12.30)", "(-$12.30)",
            "($100 USD)", "15%", "4.0588e+07",
        )
        for bad in dangerous:
            result, ok = normalize_monetary_value(bad)
            self.assertFalse(ok, f"Expected False for dangerous input: {bad!r}")
            self.assertEqual(result, Decimal("0.00"))

    def test_double_negative_flagged(self):
        result, ok = normalize_monetary_value("(-12.30)")
        self.assertFalse(ok)
        self.assertEqual(result, Decimal("0.00"))

    def test_unicode_minus_sign(self):
        result, ok = normalize_monetary_value("\u22125.00")
        self.assertTrue(ok)
        self.assertEqual(result, Decimal("-5.00"))

    def test_en_dash_refused(self):
        result, ok = normalize_monetary_value("\u20135.00")
        self.assertFalse(ok)

    def test_em_dash_refused(self):
        result, ok = normalize_monetary_value("\u20145.00")
        self.assertFalse(ok)

    def test_positive_with_plus_in_parens_flagged(self):
        result, ok = normalize_monetary_value("(+12.30)")
        self.assertFalse(ok)
        self.assertEqual(result, Decimal("0.00"))

    def test_multiple_dots_flagged(self):
        result, ok = normalize_monetary_value("1.2.3")
        self.assertFalse(ok)

    def test_infinity_flagged(self):
        result, ok = normalize_monetary_value("Infinity")
        self.assertFalse(ok)

    def test_nan_flagged(self):
        result, ok = normalize_monetary_value("NaN")
        self.assertFalse(ok)

    def test_zero(self):
        result, ok = normalize_monetary_value("0.00")
        self.assertTrue(ok)
        self.assertEqual(result, Decimal("0.00"))

    def test_rounding_half_up(self):
        result, ok = normalize_monetary_value("0.005")
        self.assertTrue(ok)
        self.assertEqual(result, Decimal("0.01"))

    def test_sub_cent_comma_format_not_ambiguous(self):
        val, ok, _, amb = parse_monetary_value("0,005")
        self.assertTrue(ok)
        self.assertEqual(val, Decimal("0.01"))
        self.assertFalse(amb)

    def test_leading_zeros_comma_refused(self):
        result, ok = normalize_monetary_value("00,005")
        self.assertFalse(ok)

    def test_leading_zeros_dot_refused(self):
        result, ok = normalize_monetary_value("00.005")
        self.assertFalse(ok)

    def test_triple_leading_zeros_comma_refused(self):
        result, ok = normalize_monetary_value("000,005")
        self.assertFalse(ok)

    def test_large_value_and_huge_digit_overflow_quarantined(self):
        result, ok = normalize_monetary_value("999999999999.99")
        self.assertTrue(ok)
        self.assertEqual(result, Decimal("999999999999.99"))

        huge, huge_ok = normalize_monetary_value("9" * 30)
        self.assertFalse(huge_ok)
        self.assertEqual(huge, Decimal("0.00"))


class TestValidateCurrencyColumn(unittest.TestCase):
    """Tests for strict ISO-4217 currency column validation."""

    def test_valid_iso_codes(self):
        for code in ("USD", "EUR", "GBP", "INR", "JPY", "CAD", "AUD", "CHF"):
            cur, ok = validate_currency_column(code)
            self.assertTrue(ok)
            self.assertEqual(cur, code)

    def test_invalid_currency_values_rejected(self):
        for bad in ("", None, "usd", "GBP ", " USD", "XXX", "US Dollar", "EURO", "Rs.", "$", "₹", "€"):
            cur, ok = validate_currency_column(bad)
            self.assertFalse(ok, f"Expected False for {bad!r}")
            self.assertIsNone(cur)


class TestMapHeaders(unittest.TestCase):
    """Tests for map_headers()."""

    def test_exact_match(self):
        mapping, notes = map_headers(["subtotal", "tax", "total"])
        self.assertEqual(mapping["subtotal"], 0)
        self.assertEqual(mapping["tax"], 1)
        self.assertEqual(mapping["total"], 2)
        self.assertEqual(notes, [])

    def test_optional_discount_and_currency_mapped(self):
        mapping, notes = map_headers([
            "currency", "subtotal", "tax_rate_pct", "tax_amount",
            "discount_amount", "total_amount", "vendor_tax_id",
        ])
        self.assertEqual(mapping["currency"], 0)
        self.assertEqual(mapping["subtotal"], 1)
        self.assertEqual(mapping["tax"], 3)
        self.assertEqual(mapping["discount"], 4)
        self.assertEqual(mapping["total"], 5)
        self.assertEqual(notes, [])

    def test_rate_and_fx_columns_do_not_hijack_optional_roles(self):
        mapping, notes = map_headers([
            "fx_currency_rate", "discount_pct", "subtotal", "tax_rate", "total"
        ])
        self.assertNotIn("currency", mapping)
        self.assertNotIn("discount", mapping)
        self.assertNotIn("tax", mapping)
        self.assertEqual(mapping["subtotal"], 2)
        self.assertEqual(mapping["total"], 4)

    def test_alias_match(self):
        mapping, notes = map_headers(["Sub Total", "VAT", "Grand Total"])
        self.assertIn("subtotal", mapping)
        self.assertIn("tax", mapping)
        self.assertIn("total", mapping)
        self.assertEqual(notes, [])

    def test_substring_fallback_warned(self):
        mapping, notes = map_headers(["my_subtotal_field", "tax", "total"])
        self.assertIn("subtotal", mapping)
        self.assertTrue(any("substring" in n.lower() for n in notes))

    def test_subtotal_guard_prevents_total_match(self):
        mapping, notes = map_headers(["subtotal_amount", "total"])
        self.assertEqual(mapping["subtotal"], 0)
        self.assertEqual(mapping["total"], 1)

    def test_duplicate_header_first_wins(self):
        mapping, notes = map_headers(["subtotal", "tax", "subtotal", "total"])
        self.assertEqual(mapping["subtotal"], 0)

    def test_duplicate_header_warned(self):
        mapping, notes = map_headers(["subtotal", "tax", "subtotal", "total"])
        self.assertTrue(any("duplicate" in n.lower() for n in notes))

    def test_word_boundary_prevents_false_match(self):
        mapping, notes = map_headers(["Netherlands", "tax", "total", "subtotal"])
        self.assertEqual(mapping.get("subtotal"), 3)
        self.assertEqual(mapping.get("tax"), 1)
        self.assertEqual(mapping.get("total"), 2)
        self.assertNotIn(0, mapping.values())

    def test_word_boundary_allows_underscore_match(self):
        mapping, notes = map_headers(["my_subtotal_field", "tax", "total"])
        self.assertEqual(mapping["subtotal"], 0)

    def test_missing_required_column(self):
        mapping, notes = map_headers(["subtotal", "tax"])
        self.assertIn("subtotal", mapping)
        self.assertNotIn("total", mapping)
        self.assertTrue(any("no column matched" in n for n in notes))


class TestCompileExcelDashboard(unittest.TestCase):
    """Integration tests for compile_excel_dashboard()."""

    def setUp(self):
        self._tmpdirs = []

    def tearDown(self):
        for d in self._tmpdirs:
            shutil.rmtree(d, ignore_errors=True)
        self._tmpdirs.clear()

    def _write(self, headers, rows):
        d = tempfile.mkdtemp()
        self._tmpdirs.append(d)
        src = os.path.join(d, "in.csv")
        out = os.path.join(d, "out.xlsx")
        with open(src, "w", newline="", encoding="utf-8") as f:
            w = csv.writer(f)
            w.writerow(headers)
            w.writerows(rows)
        return src, out

    def test_exact_pass(self):
        src, out = self._write(["subtotal", "tax", "total"], [["100.00", "10.00", "110.00"]])
        t, v, q, a = compile_excel_dashboard(src, out)
        self.assertEqual((t, v, q), (1, 1, 0))
        self.assertTrue(os.path.exists(out))
        self.assertFalse(os.path.exists(out + ".tmp"))

    def test_discount_math_and_bounds(self):
        src, out = self._write(
            ["currency", "subtotal", "tax_amount", "discount_amount", "total_amount"],
            [
                ["CAD", "1000.00", "100.00", "50.00", "1050.00"],     # Clean with discount
                ["CAD", "1000.00", "100.00", "-10.00", "1110.00"],    # Negative discount -> INVALID_DISCOUNT
                ["CAD", "1000.00", "100.00", "1500.00", "-400.00"],   # Discount > subtotal -> INVALID_DISCOUNT
                ["CAD", "1000.00", "100.00", "N/A", "1100.00"],       # Unparseable discount -> PARSE_ERROR
                ["CAD", "1000.00", "100.00", "15%", "950.00"],        # Percent discount -> PARSE_ERROR
                ["CAD", "1000.00", "C$100.00", "50.00", "C$1,050.00"],  # C$ matches CAD -> VERIFIED
            ],
        )
        t, v, q, a = compile_excel_dashboard(src, out)
        self.assertEqual((t, v, q), (6, 2, 4))

    def test_currency_column_validation_and_cross_check(self):
        src, out = self._write(
            ["currency", "subtotal", "tax_amount", "discount_amount", "total_amount"],
            [
                ["INR", "500.00", "90.00", "0.00", "590.00"],         # Valid ISO INR
                ["XXX", "500.00", "90.00", "0.00", "590.00"],         # Invalid ISO -> CURRENCY_MISMATCH
                ["usd", "500.00", "90.00", "0.00", "590.00"],         # Lowercase -> CURRENCY_MISMATCH
                ["GBP ", "500.00", "90.00", "0.00", "590.00"],        # Trailing space -> CURRENCY_MISMATCH
                ["", "500.00", "90.00", "0.00", "590.00"],            # Blank -> CURRENCY_MISMATCH
                ["GBP", "500.00", "90.00", "0.00", "$590.00"],        # GBP col vs USD inline -> CURRENCY_MISMATCH
                ["INR", "500.00", "90.00", "0.00", "₹590.00"],        # INR col matches ₹ inline -> VERIFIED
            ],
        )
        t, v, q, a = compile_excel_dashboard(src, out)
        self.assertEqual((t, v, q), (7, 2, 5))

    def test_math_mismatch_quarantined(self):
        src, out = self._write(["subtotal", "tax", "total"], [["100.00", "10.00", "999.00"]])
        t, v, q, a = compile_excel_dashboard(src, out)
        self.assertEqual((t, v, q), (1, 0, 1))

    def test_parse_error_quarantined(self):
        src, out = self._write(["subtotal", "tax", "total"], [["N/A", "10.00", "110.00"]])
        t, v, q, a = compile_excel_dashboard(src, out)
        self.assertEqual((t, v, q), (1, 0, 1))

    def test_scientific_notation_quarantined_with_explicit_note(self):
        src, out = self._write(["subtotal", "tax", "total"], [["10000000.00", "1000000.00", "1.1000e+07"]])
        t, v, q, a = compile_excel_dashboard(src, out)
        self.assertEqual((t, v, q), (1, 0, 1))
        wb = openpyxl.load_workbook(out, data_only=True)
        try:
            ws = wb["Master Audit Ledger"]
            rows = list(ws.iter_rows(values_only=True))
            note_i = rows[0].index("OMNI_NOTE")
            self.assertIn("SCIENTIFIC_NOTATION_LOSSY(total)", rows[1][note_i])
        finally:
            wb.close()

    def test_huge_digit_row_quarantined_not_crashed(self):
        src, out = self._write(
            ["subtotal", "tax", "total"],
            [["9" * 30, "0.00", "9" * 30], ["100.00", "10.00", "110.00"]],
        )
        t, v, q, a = compile_excel_dashboard(src, out)
        self.assertEqual((t, v, q), (2, 1, 1))

    def test_aliases_gate_and_parse_error(self):
        src, out = self._write(
            ["Sub Total", "VAT", "Grand Total"],
            [["100.00", "10.00", "110.00"],
             ["100.00", "10.00", "999.00"],
             ["N/A", "10.00", "110.00"]],
        )
        t, v, q, a = compile_excel_dashboard(src, out)
        self.assertEqual((t, v, q), (3, 1, 2))

    def test_wide_row_truncated_not_crashed(self):
        src, out = self._write(["subtotal", "tax", "total"], [["1.00", "0.00", "1.00", "extra", "more"]])
        t, v, q, a = compile_excel_dashboard(src, out)
        self.assertEqual((t, v, q), (1, 1, 0))

    def test_short_row_padded_not_crashed(self):
        src, out = self._write(["subtotal", "tax", "total"], [["1.00"]])
        t, v, q, a = compile_excel_dashboard(src, out)
        self.assertEqual((t, v, q), (1, 0, 1))

    def test_tolerance_bounds(self):
        src, out = self._write(["subtotal", "tax", "total"], [["100.00", "10.00", "110.01"]])
        self.assertEqual(compile_excel_dashboard(src, out, tolerance=Decimal("0.01"))[:3], (1, 1, 0))
        self.assertEqual(compile_excel_dashboard(src, out, tolerance=Decimal("0.00"))[:3], (1, 0, 1))
        with self.assertRaises(ValueError):
            compile_excel_dashboard(src, out, tolerance=Decimal("-0.01"))

    def test_missing_input_file(self):
        with self.assertRaises(FileNotFoundError):
            compile_excel_dashboard("/nonexistent/path.csv", "/tmp/out.xlsx")

    def test_empty_csv(self):
        d = tempfile.mkdtemp()
        self._tmpdirs.append(d)
        src, out = os.path.join(d, "empty.csv"), os.path.join(d, "out.xlsx")
        open(src, "w").close()
        with self.assertRaises(ValueError):
            compile_excel_dashboard(src, out)

    def test_missing_required_column(self):
        src, out = self._write(["subtotal", "tax"], [["100.00", "10.00"]])
        with self.assertRaises(ValueError):
            compile_excel_dashboard(src, out)

    def test_no_tax_column_assumes_zero(self):
        src, out = self._write(["subtotal", "total"], [["100.00", "100.00"]])
        self.assertEqual(compile_excel_dashboard(src, out)[:3], (1, 1, 0))

    def test_double_negative_in_csv_flagged(self):
        src, out = self._write(["subtotal", "tax", "total"], [["(-12.30)", "10.00", "110.00"]])
        self.assertEqual(compile_excel_dashboard(src, out)[:3], (1, 0, 1))

    def test_ambiguous_format_counted_including_currency_prefix(self):
        src, out = self._write(
            ["subtotal", "tax", "total"],
            [["1,000", "100", "1,100"], ["$2,000", "$200", "$2,200"]],
        )
        t, v, q, a = compile_excel_dashboard(src, out)
        self.assertEqual((t, v, q, a), (2, 2, 0, 2))

    def test_no_ambiguous_for_plain_decimals(self):
        src, out = self._write(["subtotal", "tax", "total"], [["100.00", "10.00", "110.00"]])
        self.assertEqual(compile_excel_dashboard(src, out)[3], 0)

    def test_cli_rejects_bad_and_negative_tolerance(self):
        src, out = self._write(["subtotal", "tax", "total"], [["100.00", "10.00", "110.00"]])
        for bad_tol in ("abc", "-0.01", "NaN", "Infinity"):
            proc = subprocess.run(
                [sys.executable, "engine.py", src, out, bad_tol],
                capture_output=True, text=True,
            )
            self.assertEqual(proc.returncode, 1, f"Expected exit 1 for {bad_tol}")
            self.assertIn("[FATAL]", proc.stdout)


class TestSummaryData(unittest.TestCase):
    """Tests for _summary_data() precision and currency isolation."""

    def test_summary_data_small_values_single_currency(self):
        metrics = {
            "total": 10, "verified": 8, "mismatch": 1, "currency_mismatch": 0,
            "parse": 1, "parse_readable_count": 1, "unreadable_total_count": 0,
            "wide": 0, "ambiguous": 0,
            "verified_total": Decimal("1000.00"),
            "mismatched_total": Decimal("200.00"),
            "parse_readable_total": Decimal("50.00"),
            "net_math_delta": Decimal("-10.00"),
            "abs_math_delta": Decimal("10.00"),
            "verified_by_currency": {"USD": Decimal("1000.00")},
            "mismatched_by_currency": {"USD": Decimal("200.00")},
            "parse_readable_by_currency": {"USD": Decimal("50.00")},
            "net_delta_by_currency": {"USD": Decimal("-10.00")},
            "abs_delta_by_currency": {"USD": Decimal("10.00")},
        }
        data = dict(_summary_data(metrics, "test.csv", Decimal("0.00"), []))
        self.assertEqual(data["SUM OF VERIFIED TOTALS"], 1000.00)
        self.assertEqual(data["SUM OF MISMATCHED TOTALS"], 200.00)
        self.assertEqual(data["SUM OF PARSE-ERROR READABLE TOTALS"], 50.00)
        self.assertEqual(data["NET MATH DELTA (MISMATCHED)"], -10.00)
        self.assertEqual(data["ABS MATH DELTA (MISMATCHED)"], 10.00)
        self.assertIn("single currency detected (USD)", data["FORMAT NOTE"])

    def test_summary_data_large_values_as_string(self):
        metrics = {
            "total": 1, "verified": 1, "mismatch": 0, "currency_mismatch": 0,
            "parse": 0, "parse_readable_count": 0, "unreadable_total_count": 0,
            "wide": 0, "ambiguous": 0,
            "verified_total": Decimal("9999999999999.99"),
            "mismatched_total": Decimal("0.00"),
            "parse_readable_total": Decimal("0.00"),
            "net_math_delta": Decimal("0.00"),
            "abs_math_delta": Decimal("0.00"),
            "verified_by_currency": {"UNSPECIFIED": Decimal("9999999999999.99")},
        }
        data = dict(_summary_data(metrics, "test.csv", Decimal("0.00"), []))
        self.assertIsInstance(data["SUM OF VERIFIED TOTALS"], str)
        self.assertEqual(data["SUM OF VERIFIED TOTALS"], "9999999999999.99")

    def test_summary_data_mixed_currencies_suppresses_blended_sum(self):
        metrics = {
            "total": 2, "verified": 2, "mismatch": 0, "currency_mismatch": 0,
            "parse": 0, "parse_readable_count": 0, "unreadable_total_count": 0,
            "wide": 0, "ambiguous": 0,
            "verified_total": Decimal("300.00"),
            "verified_by_currency": {"USD": Decimal("100.00"), "EUR": Decimal("200.00")},
        }
        data = dict(_summary_data(metrics, "mix.csv", Decimal("0.00"), []))
        self.assertIn("SUPPRESSED", str(data["SUM OF VERIFIED TOTALS"]))
        self.assertEqual(data["VERIFIED TOTAL [EUR]"], 200.00)
        self.assertEqual(data["VERIFIED TOTAL [USD]"], 100.00)
        self.assertIn("source currencies mixed", data["FORMAT NOTE"])


class TestExcelWorkbookOutput(unittest.TestCase):
    """End-to-end validation of the generated Excel artifact via openpyxl."""

    def setUp(self):
        self._tmpdirs = []

    def tearDown(self):
        for d in self._tmpdirs:
            shutil.rmtree(d, ignore_errors=True)
        self._tmpdirs.clear()

    def test_workbook_structure_currency_isolation_and_triage(self):
        d = tempfile.mkdtemp()
        self._tmpdirs.append(d)
        src = os.path.join(d, "in.csv")
        out = os.path.join(d, "out.xlsx")

        with open(src, "w", newline="", encoding="utf-8") as f:
            writer = csv.writer(f)
            writer.writerow(["subtotal", "tax", "total"])
            writer.writerows([
                ["$100.00", "$15.00", "$115.00"],             # Verified USD (15% tax)
                ["€200,00", "€20,00", "€250,00"],             # Mismatch EUR (+30.00)
                ["abcXYZ", "10.00", "$110.00"],               # Parse error (readable USD total)
                ["N/A", "", "None"],                          # Parse error (unreadable total)
                ["$100.00", "€10.00", "$110.00"],             # Same-row currency mismatch
                ["1000000000000.00", "0.00", "1000000000000.00"],  # > MONEY_GUARD text
            ])

        t, v, q, a = compile_excel_dashboard(src, out)
        self.assertEqual((t, v, q, a), (6, 2, 4, 0))

        wb = openpyxl.load_workbook(out, data_only=True)
        try:
            self.assertEqual(
                wb.sheetnames,
                ["Master Audit Ledger", "Quarantine Vault", "Audit Summary"],
            )
            ws_m = wb["Master Audit Ledger"]
            ws_q = wb["Quarantine Vault"]
            ws_s = wb["Audit Summary"]

            master_rows = list(ws_m.iter_rows(values_only=True))
            quarantine_rows = list(ws_q.iter_rows(values_only=True))
            summary = {r[0]: r[1] for r in ws_s.iter_rows(values_only=True) if r[0]}

            hdr = master_rows[0]
            cur_i = hdr.index("DETECTED_CURRENCY")
            rate_i = hdr.index("IMPLIED_TAX_RATE")
            stat_i = hdr.index("OMNI_STATUS")
            queue_i = hdr.index("ACTION_QUEUE")
            delta_i = hdr.index("MATHEMATICAL_DELTA")

            # Row 1: Verified USD
            self.assertEqual(master_rows[1][cur_i], "USD")
            self.assertAlmostEqual(float(master_rows[1][rate_i]), 0.15, places=4)
            self.assertEqual(master_rows[1][stat_i], "VERIFIED_ACTIVE")
            self.assertEqual(master_rows[1][queue_i], "NONE")
            self.assertEqual(float(master_rows[1][delta_i]), 0.00)

            # Row 2: Mismatch EUR
            self.assertEqual(master_rows[2][cur_i], "EUR")
            self.assertEqual(master_rows[2][stat_i], "CRITICAL_MISMATCH")
            self.assertEqual(master_rows[2][queue_i], "ACCOUNTING_REVIEW")
            self.assertEqual(float(master_rows[2][delta_i]), 30.00)

            # Row 3: Parse error preserves raw text 'abcXYZ'
            self.assertEqual(master_rows[3][0], "abcXYZ")
            self.assertEqual(master_rows[3][stat_i], "PARSE_ERROR")
            self.assertEqual(master_rows[3][queue_i], "DATA_REMEDIATION")

            # Row 5: Same-row mixed currency quarantined
            self.assertEqual(master_rows[5][cur_i], "MIXED(EUR/USD)")
            self.assertEqual(master_rows[5][stat_i], "CURRENCY_MISMATCH")
            self.assertEqual(master_rows[5][queue_i], "ACCOUNTING_REVIEW")

            # Row 6: MONEY_GUARD value written as string, not float
            self.assertIsInstance(master_rows[6][0], str)
            self.assertEqual(master_rows[6][0], "1000000000000.00")
            self.assertEqual(master_rows[6][stat_i], "VERIFIED_ACTIVE")

            # Quarantine Vault has header + 4 failed rows
            self.assertEqual(len(quarantine_rows), 5)

            # Autofilters span full row count
            self.assertTrue(ws_m.auto_filter.ref.endswith("7"))
            self.assertTrue(ws_q.auto_filter.ref.endswith("5"))

            # Summary checks: mixed currencies suppress blended sums & split parse totals
            self.assertEqual(summary["ROWS ANALYZED"], 6)
            self.assertEqual(summary["VERIFIED (subtotal+tax==total)"], 2)
            self.assertEqual(summary["CRITICAL MISMATCH"], 1)
            self.assertEqual(summary["CURRENCY MISMATCH (mixed/invalid currency)"], 1)
            self.assertEqual(summary["PARSE ERROR (unparseable money)"], 2)
            self.assertEqual(summary["PARSE ERROR - READABLE TOTALS COUNT"], 1)
            self.assertEqual(summary["UNREADABLE TOTALS COUNT"], 1)
            self.assertIn("SUPPRESSED", str(summary["SUM OF VERIFIED TOTALS"]))
            self.assertEqual(summary["VERIFIED TOTAL [USD]"], 115.00)
            self.assertEqual(summary["VERIFIED TOTAL [UNSPECIFIED]"], "1000000000000.00")
            self.assertEqual(summary["MISMATCHED TOTAL [EUR]"], 250.00)
            self.assertEqual(summary["NET MATH DELTA [EUR]"], 30.00)
            self.assertEqual(summary["ABS MATH DELTA [EUR]"], 30.00)
            self.assertEqual(summary["PARSE-ERROR READABLE TOTAL [USD]"], 110.00)
            self.assertIn("source currencies mixed", summary["FORMAT NOTE"])
        finally:
            wb.close()

    def test_workbook_with_discount_and_currency_column(self):
        d = tempfile.mkdtemp()
        self._tmpdirs.append(d)
        src = os.path.join(d, "in.csv")
        out = os.path.join(d, "out.xlsx")

        with open(src, "w", newline="", encoding="utf-8") as f:
            writer = csv.writer(f)
            writer.writerow(["currency", "subtotal", "tax_amount", "discount_amount", "total_amount"])
            writer.writerows([
                ["CAD", "1000.00", "100.00", "50.00", "C$1,050.00"],  # Verified CAD
                ["INR", "500.00", "90.00", "0.00", "590.00"],         # Verified INR
                ["GBP", "200.00", "20.00", "0.00", "$220.00"],        # Cross-col mismatch
                ["XXX", "200.00", "20.00", "0.00", "220.00"],         # Invalid ISO
            ])

        t, v, q, a = compile_excel_dashboard(src, out)
        self.assertEqual((t, v, q, a), (4, 2, 2, 0))

        wb = openpyxl.load_workbook(out, data_only=True)
        try:
            ws_s = wb["Audit Summary"]
            summary = {r[0]: r[1] for r in ws_s.iter_rows(values_only=True) if r[0]}
            self.assertEqual(summary["VERIFIED (subtotal+tax-discount==total)"], 2)
            self.assertEqual(summary["CURRENCY MISMATCH (mixed/invalid currency)"], 2)
            self.assertEqual(summary["VERIFIED TOTAL [CAD]"], 1050.00)
            self.assertEqual(summary["VERIFIED TOTAL [INR]"], 590.00)
            self.assertNotIn("VERIFIED TOTAL [UNSPECIFIED]", summary)
        finally:
            wb.close()


if __name__ == "__main__":
    unittest.main(verbosity=2)