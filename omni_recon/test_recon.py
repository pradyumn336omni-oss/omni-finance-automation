#!/usr/bin/env python3
"""
OMNI_Recon Steps 3 + 4: Automated Verification Suite (Unit + Openpyxl Workbook Inspection).

Run with:  python test_recon.py
Or:        pytest test_recon.py -v
"""
import csv
import hashlib
import json
import os
import shutil
import subprocess
import sys
import tempfile
import unittest
from collections import Counter
from datetime import date
from decimal import Decimal

import openpyxl

from recon_engine import (
    DISPUTE_STATUSES,
    compute_dispute_window,
    parse_iso_date,
    parse_money,
    parse_optional_int,
    reconcile,
)
from recon_generator import generate_dataset

BASE_DIR = os.path.dirname(os.path.abspath(__file__))


def _find_profile(filename: str) -> str:
    p1 = os.path.join(BASE_DIR, "profiles", filename)
    if os.path.exists(p1):
        return p1
    p2 = os.path.join(BASE_DIR, filename)
    if os.path.exists(p2):
        return p2
    raise FileNotFoundError(f"Could not find profile {filename} in profiles/ or project root")


def _sha256(path: str) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


class TestParsers(unittest.TestCase):
    def test_valid_money_formats(self):
        cases = [
            ("1500.00", Decimal("1500.00")),
            ("-95.00", Decimal("-95.00")),
            ("(1,234.56)", Decimal("-1234.56")),
            ("₹1,500.50", Decimal("1500.50")),
            ("Rs. 2,450.25", Decimal("2450.25")),
            ("C$9,614.10", Decimal("9614.10")),
            ("€1.234,56", Decimal("1234.56")),
            ("250.00 INR", Decimal("250.00")),
            ("\u221245.50", Decimal("-45.50")),
            ("0.00", Decimal("0.00")),
        ]
        for raw, expected in cases:
            val, ok = parse_money(raw)
            self.assertTrue(ok, f"Expected True for {raw!r}")
            self.assertEqual(val, expected, f"Mismatch for {raw!r}")

    def test_invalid_money_fail_closed(self):
        bad_inputs = [
            "", None, "N/A", "null", "NaN", "--",
            ",407.60", ",2,038.01", "4.0588e+07", "1.6301E+10",
            "(-12.30)", "$100 USD", "abc123", "15%", "1.234", "1.2.3",
            "9" * 30, "\u20135.00", "\u20145.00",
        ]
        for raw in bad_inputs:
            val, ok = parse_money(raw)
            self.assertFalse(ok, f"Expected fail-closed False for {raw!r}")
            self.assertEqual(val, Decimal("0.00"))

    def test_optional_int_parser(self):
        self.assertEqual(parse_optional_int(""), (None, True))
        self.assertEqual(parse_optional_int(None), (None, True))
        self.assertEqual(parse_optional_int("500"), (500, True))
        self.assertEqual(parse_optional_int("0"), (0, True))
        self.assertEqual(parse_optional_int("-50"), (None, False))
        self.assertEqual(parse_optional_int("50.5"), (None, False))
        self.assertEqual(parse_optional_int("500g"), (None, False))

    def test_iso_date_parser(self):
        self.assertEqual(parse_iso_date("2026-12-24"), date(2026, 12, 24))
        self.assertIsNone(parse_iso_date(""))
        self.assertIsNone(parse_iso_date("2024-02-30"))
        self.assertIsNone(parse_iso_date("24-12-2026"))
        self.assertIsNone(parse_iso_date("2026/12/24"))


class TestDisputeWindow(unittest.TestCase):
    def test_all_five_urgency_tiers(self):
        as_of = date(2026, 12, 24)
        self.assertEqual(compute_dispute_window(date(2026, 12, 15), 7, as_of), ("2026-12-22", -2, "EXPIRED"))
        self.assertEqual(compute_dispute_window(date(2026, 12, 17), 7, as_of), ("2026-12-24", 0, "CRITICAL"))
        self.assertEqual(compute_dispute_window(date(2026, 12, 18), 7, as_of), ("2026-12-25", 1, "CRITICAL"))
        self.assertEqual(compute_dispute_window(date(2026, 12, 19), 7, as_of), ("2026-12-26", 2, "URGENT"))
        self.assertEqual(compute_dispute_window(date(2026, 12, 20), 7, as_of), ("2026-12-27", 3, "URGENT"))
        self.assertEqual(compute_dispute_window(date(2026, 12, 21), 7, as_of), ("2026-12-28", 4, "OPEN"))
        self.assertEqual(compute_dispute_window(None, 7, as_of), ("", None, "UNKNOWN_DATE"))


class TestSeededWorkbookInspection(unittest.TestCase):
    def setUp(self):
        self._tmpdirs = []

    def tearDown(self):
        for d in self._tmpdirs:
            shutil.rmtree(d, ignore_errors=True)
        self._tmpdirs.clear()

    def test_generator_byte_determinism(self):
        d1 = tempfile.mkdtemp()
        d2 = tempfile.mkdtemp()
        self._tmpdirs.extend([d1, d2])

        generate_dataset(seed=42, out_dir=d1, total_rows=200)
        generate_dataset(seed=42, out_dir=d2, total_rows=200)

        for fn in ("orders.csv", "settlements.csv", "expected_manifest.json"):
            self.assertEqual(
                _sha256(os.path.join(d1, fn)),
                _sha256(os.path.join(d2, fn)),
                f"Non-deterministic output detected in {fn}",
            )

    def test_seed42_workbook_matches_manifest_exactly(self):
        d = tempfile.mkdtemp()
        self._tmpdirs.append(d)

        manifest = generate_dataset(seed=42, out_dir=d, total_rows=200)
        out_xlsx = os.path.join(d, "recon_seed42.xlsx")
        profile_path = _find_profile("marketplace_default.json")

        result = reconcile(
            orders_csv=os.path.join(d, "orders.csv"),
            settlements_csv=os.path.join(d, "settlements.csv"),
            profile_path=profile_path,
            output_xlsx=out_xlsx,
            as_of_date=date.fromisoformat(manifest["anchor_as_of_date"]),
        )
        self.assertTrue(os.path.exists(out_xlsx))
        leftover_tmps = [fn for fn in os.listdir(d) if fn.endswith(".tmp")]
        self.assertEqual(leftover_tmps, [])
        self.assertEqual(result["totals"]["tie_out_variance"], "0.00")

        wb = openpyxl.load_workbook(out_xlsx, data_only=True)
        try:
            self.assertEqual(
                wb.sheetnames,
                ["Reconciled_Ledger", "Dispute_Action_Queue", "Deduction_Breakdown", "Executive_Summary"],
            )

            ws_l = wb["Reconciled_Ledger"]
            l_rows = list(ws_l.iter_rows(values_only=True))
            hdr = l_rows[0]
            ci = {h: i for i, h in enumerate(hdr)}

            actual_counts = Counter(r[ci["Recon_Status"]] for r in l_rows[1:])
            self.assertEqual(dict(actual_counts), manifest["status_counts"])

            row_by_id = {r[ci["Order_ID"]]: r for r in l_rows[1:]}
            for oid, exp in manifest["golden_expectations"].items():
                self.assertIn(oid, row_by_id, f"Missing golden order {oid} in Reconciled_Ledger")
                r = row_by_id[oid]
                self.assertEqual(r[ci["Recon_Status"]], exp["expected_status"], f"Wrong status for {oid}")
                self.assertEqual(
                    f"{Decimal(str(r[ci['Claimable_Amount']])):.2f}",
                    exp["expected_claimable"],
                    f"Wrong claimable amount for {oid}",
                )
                if "expected_urgency" in exp:
                    self.assertEqual(
                        r[ci["Dispute_Urgency"]],
                        exp["expected_urgency"],
                        f"Wrong urgency for {oid}",
                    )

            split_row = row_by_id["ORD-EDGE-SPLIT"]
            self.assertEqual(split_row[ci["Settlement_Lines"]], 2)
            self.assertEqual(float(split_row[ci["Actual_Settled"]]), 1688.00)

            ws_d = wb["Dispute_Action_Queue"]
            d_rows = list(ws_d.iter_rows(values_only=True))
            expected_dispute_count = sum(manifest["status_counts"][s] for s in DISPUTE_STATUSES)
            self.assertEqual(len(d_rows) - 1, expected_dispute_count)
            for r in d_rows[1:]:
                self.assertIn(r[ci["Recon_Status"]], DISPUTE_STATUSES)

            dispute_ids = {r[ci["Order_ID"]] for r in d_rows[1:]}
            self.assertNotIn("", dispute_ids)
            self.assertNotIn("CN_DEC2026_AD_SPEND_001", dispute_ids)

            ws_ded = wb["Deduction_Breakdown"]
            ded_rows = list(ws_ded.iter_rows(values_only=True))
            ded_ci = {h: i for i, h in enumerate(ded_rows[0])}
            channel_claimable_sum = sum(
                Decimal(str(r[ded_ci["Claimable_Leakage"]])).quantize(Decimal("0.01"))
                for r in ded_rows[1:]
            )
            self.assertEqual(f"{channel_claimable_sum:.2f}", manifest["totals"]["claimable_leakage"])

            ws_s = wb["Executive_Summary"]
            s_rows = list(ws_s.iter_rows(values_only=True))

            sections = {"KPI": [], "STATUS": [], "ACCOUNT_LEVEL": [], "BATCH": []}
            cur_sec = "KPI"
            for r in s_rows[1:]:
                k = r[0]
                if k == "RECON STATUS BREAKDOWN":
                    cur_sec = "STATUS"
                    continue
                elif k == "ACCOUNT_LEVEL_ADJUSTMENTS (BLANK ORDER_ID)":
                    cur_sec = "ACCOUNT_LEVEL"
                    continue
                elif k == "BATCH_REFERENCE SUMMARY":
                    cur_sec = "BATCH"
                    continue
                if k:
                    sections[cur_sec].append(r)

            kpi_map = {r[0]: r[1] for r in sections["KPI"]}
            self.assertEqual(f"{Decimal(str(kpi_map['TOTAL FILE B CASH SETTLED'])):.2f}", manifest["totals"]["gross_settled"])
            self.assertEqual(f"{Decimal(str(kpi_map['STATUTORY TDS CREDIT (RECOVERABLE)'])):.2f}", manifest["totals"]["tds_total"])
            self.assertEqual(f"{Decimal(str(kpi_map['STATUTORY GST TCS CREDIT (RECOVERABLE)'])):.2f}", manifest["totals"]["gst_tcs_total"])
            self.assertEqual(f"{Decimal(str(kpi_map['TOTAL CLAIMABLE LEAKAGE'])):.2f}", manifest["totals"]["claimable_leakage"])
            self.assertEqual(f"{Decimal(str(kpi_map['  ACCOUNT-LEVEL ADJUSTMENTS'])):.2f}", manifest["totals"]["account_level_total"])
            self.assertEqual(f"{Decimal(str(kpi_map['CASH TIE-OUT VARIANCE'])):.2f}", "0.00")

            acct_map = {r[0]: (r[1], r[2]) for r in sections["ACCOUNT_LEVEL"]}
            self.assertIn("CN_DEC2026_AD_SPEND_001", acct_map)
            self.assertEqual(f"{Decimal(str(acct_map['CN_DEC2026_AD_SPEND_001'][0])):.2f}", "-4500.00")
            self.assertIn("NEEDS_GL_REVIEW", str(acct_map["CN_DEC2026_AD_SPEND_001"][1]))

            batch_map = {r[0]: (r[1], r[2]) for r in sections["BATCH"]}
            self.assertIn("SR_COD_20261220_BATCH", batch_map)
            self.assertEqual(f"{Decimal(str(batch_map['SR_COD_20261220_BATCH'][0])):.2f}", manifest["totals"]["cod_batch_cluster_total"])
            self.assertEqual(batch_map["SR_COD_20261220_BATCH"][1], "5 rows")

            self.assertIsNotNone(ws_l.auto_filter.ref)
            self.assertIsNotNone(ws_d.auto_filter.ref)
            self.assertIsNotNone(ws_ded.auto_filter.ref)
        finally:
            wb.close()


class TestStep4OptionalInputs(unittest.TestCase):
    """Step 4 tests: --returns bridging and --bank-batches 3-way CRF/UTR tie-out."""

    def setUp(self):
        self._tmpdirs = []

    def tearDown(self):
        for d in self._tmpdirs:
            shutil.rmtree(d, ignore_errors=True)
        self._tmpdirs.clear()

    def _make_csv(self, directory: str, name: str, headers, rows) -> str:
        path = os.path.join(directory, name)
        with open(path, "w", encoding="utf-8", newline="") as f:
            w = csv.writer(f)
            w.writerow(headers)
            w.writerows(rows)
        return path

    def test_returns_csv_bridges_separate_return_id_and_catches_over_clawback(self):
        d = tempfile.mkdtemp()
        self._tmpdirs.append(d)

        orders_csv = self._make_csv(
            d, "orders.csv",
            ["order_id", "order_date", "delivery_date", "channel", "order_status",
             "gross_amount", "expected_deductions", "expected_net", "declared_weight_g"],
            [
                ["ORD-RET-CLEAN", "2026-12-08", "2026-12-10", "Blinkit", "DELIVERED", "1000.00", "150.00", "850.00", "500"],
                ["ORD-RET-OVERCLAW", "2026-12-08", "2026-12-10", "Blinkit", "DELIVERED", "1000.00", "150.00", "850.00", "500"],
            ],
        )
        settlements_csv = self._make_csv(
            d, "settlements.csv",
            ["order_id", "settlement_date", "batch_reference", "txn_type", "settled_amount",
             "commission_fee", "shipping_fee", "tds_amount", "gst_tcs_amount", "penalty_other", "billed_weight_g"],
            [
                ["RET-001", "2026-12-18", "BLK-RET-1", "CREDIT_NOTE", "-1000.00", "0.00", "0.00", "0.00", "0.00", "0.00", "500"],
                ["RET-002", "2026-12-19", "BLK-RET-1", "CREDIT_NOTE", "-1150.00", "0.00", "0.00", "0.00", "0.00", "150.00", "500"],
            ],
        )
        returns_csv = self._make_csv(
            d, "returns.csv",
            ["return_id", "original_order_id", "return_date", "refund_amount", "reason_code"],
            [
                ["RET-001", "ORD-RET-CLEAN", "2026-12-15", "1000.00", "CUSTOMER_RETURN"],
                ["RET-002", "ORD-RET-OVERCLAW", "2026-12-15", "1000.00", "DAMAGED_PACK"],
            ],
        )
        out_xlsx = os.path.join(d, "ret_out.xlsx")

        res = reconcile(
            orders_csv=orders_csv,
            settlements_csv=settlements_csv,
            profile_path=_find_profile("marketplace_default.json"),
            output_xlsx=out_xlsx,
            as_of_date=date(2026, 12, 24),
            returns_csv=returns_csv,
        )
        self.assertEqual(res["returns_bridged"], 2)
        self.assertEqual(res["status_counts"].get("MISSING_IN_BOOKS", 0), 0)
        self.assertEqual(res["status_counts"].get("RETURN_REFUNDED"), 1)
        self.assertEqual(res["status_counts"].get("SHORT_PAID"), 1)
        self.assertEqual(res["totals"]["claimable_leakage"], "150.00")

        wb = openpyxl.load_workbook(out_xlsx, data_only=True)
        try:
            ws = wb["Reconciled_Ledger"]
            rows = list(ws.iter_rows(values_only=True))
            ci = {h: i for i, h in enumerate(rows[0])}
            by_id = {r[ci["Order_ID"]]: r for r in rows[1:]}
            self.assertEqual(by_id["ORD-RET-CLEAN"][ci["Recon_Status"]], "RETURN_REFUNDED")
            self.assertIn("RET-001", str(by_id["ORD-RET-CLEAN"][ci["Audit_Notes"]]))
            self.assertEqual(by_id["ORD-RET-OVERCLAW"][ci["Recon_Status"]], "SHORT_PAID")
            self.assertEqual(float(by_id["ORD-RET-OVERCLAW"][ci["Claimable_Amount"]]), 150.00)
        finally:
            wb.close()

    def test_bank_batches_three_way_tieout_zero_synthetic_rows(self):
        d = tempfile.mkdtemp()
        self._tmpdirs.append(d)

        orders_csv = self._make_csv(
            d, "orders.csv",
            ["order_id", "order_date", "delivery_date", "channel", "order_status",
             "gross_amount", "expected_deductions", "expected_net", "declared_weight_g"],
            [
                ["ORD-B1", "2026-12-14", "2026-12-16", "Shiprocket_COD", "DELIVERED", "1000.00", "100.00", "900.00", "500"],
                ["ORD-B2", "2026-12-14", "2026-12-16", "Shiprocket_COD", "DELIVERED", "600.00", "60.00", "540.00", "500"],
                ["ORD-B3", "2026-12-14", "2026-12-16", "Shiprocket_COD", "DELIVERED", "500.00", "50.00", "450.00", "500"],
                ["ORD-B4", "2026-12-14", "2026-12-16", "Shiprocket_COD", "DELIVERED", "400.00", "40.00", "360.00", "500"],
            ],
        )
        settlements_csv = self._make_csv(
            d, "settlements.csv",
            ["order_id", "settlement_date", "batch_reference", "txn_type", "settled_amount",
             "commission_fee", "shipping_fee", "tds_amount", "gst_tcs_amount", "penalty_other", "billed_weight_g"],
            [
                ["ORD-B1", "2026-12-20", "CRF-EXACT", "SETTLED", "900.00", "0.00", "100.00", "0.00", "0.00", "0.00", "500"],
                ["ORD-B2", "2026-12-20", "CRF-EXACT", "SETTLED", "540.00", "0.00", "60.00", "0.00", "0.00", "0.00", "500"],
                ["ORD-B3", "2026-12-20", "CRF-SHORT", "SETTLED", "450.00", "0.00", "50.00", "0.00", "0.00", "0.00", "500"],
                ["ORD-B4", "2026-12-20", "CRF-UNPAID-BANK", "SETTLED", "360.00", "0.00", "40.00", "0.00", "0.00", "0.00", "500"],
            ],
        )
        bank_batches_csv = self._make_csv(
            d, "bank_batches.csv",
            ["batch_reference", "total_remitted", "remittance_date"],
            [
                ["CRF-EXACT", "1440.00", "2026-12-21"],
                ["CRF-SHORT", "400.00", "2026-12-21"],
                ["CRF-GHOST-UTR", "250.00", "2026-12-21"],
                ["CRF-BAD-AMT", "N/A", "2026-12-21"],
            ],
        )
        out_xlsx = os.path.join(d, "bank_tieout.xlsx")

        res = reconcile(
            orders_csv=orders_csv,
            settlements_csv=settlements_csv,
            profile_path=_find_profile("shiprocket_cod.json"),
            output_xlsx=out_xlsx,
            as_of_date=date(2026, 12, 24),
            bank_batches_csv=bank_batches_csv,
        )
        self.assertEqual(res["status_counts"].get("EXACT_MATCH"), 4)
        self.assertEqual(res["bank_tieout_mismatches"], 1)
        self.assertEqual(res["bank_tieout_counts"].get("BATCH_EXACT_MATCH"), 1)
        self.assertEqual(res["bank_tieout_counts"].get("BATCH_TIEOUT_MISMATCH"), 1)
        self.assertEqual(res["bank_tieout_counts"].get("MISSING_IN_BANK"), 1)
        self.assertEqual(res["bank_tieout_counts"].get("MISSING_IN_FILE_B"), 1)
        self.assertEqual(res["bank_tieout_counts"].get("PARSE_ERROR"), 1)

        wb = openpyxl.load_workbook(out_xlsx, data_only=True)
        try:
            ws_s = wb["Executive_Summary"]
            s_rows = list(ws_s.iter_rows(values_only=True))
            in_tieout = False
            tieout_rows = {}
            for r in s_rows:
                if r[0] == "3-WAY BANK BATCH TIE-OUT (CRF/UTR)":
                    in_tieout = True
                    continue
                if in_tieout and r[0]:
                    tieout_rows[r[0]] = (r[1], r[2])

            self.assertIn("CRF-EXACT", tieout_rows)
            self.assertEqual(float(tieout_rows["CRF-EXACT"][0]), 0.00)
            self.assertIn("BATCH_EXACT_MATCH", str(tieout_rows["CRF-EXACT"][1]))

            self.assertIn("CRF-SHORT", tieout_rows)
            self.assertEqual(float(tieout_rows["CRF-SHORT"][0]), -50.00)
            self.assertIn("BATCH_TIEOUT_MISMATCH", str(tieout_rows["CRF-SHORT"][1]))
            self.assertIn("no synthetic rows created", str(tieout_rows["CRF-SHORT"][1]))

            self.assertIn("CRF-UNPAID-BANK", tieout_rows)
            self.assertIn("MISSING_IN_BANK", str(tieout_rows["CRF-UNPAID-BANK"][1]))

            self.assertIn("CRF-GHOST-UTR", tieout_rows)
            self.assertIn("MISSING_IN_FILE_B", str(tieout_rows["CRF-GHOST-UTR"][1]))

            self.assertIn("CRF-BAD-AMT", tieout_rows)
            self.assertIn("PARSE_ERROR", str(tieout_rows["CRF-BAD-AMT"][1]))
        finally:
            wb.close()


class TestEdgeCasesAndGuards(unittest.TestCase):
    def setUp(self):
        self._tmpdirs = []

    def tearDown(self):
        for d in self._tmpdirs:
            shutil.rmtree(d, ignore_errors=True)
        self._tmpdirs.clear()

    def _make_csv(self, directory: str, name: str, headers, rows) -> str:
        path = os.path.join(directory, name)
        with open(path, "w", encoding="utf-8", newline="") as f:
            w = csv.writer(f)
            w.writerow(headers)
            w.writerows(rows)
        return path

    def test_date_range_cutoff_prevents_false_unpaid_and_false_orphans(self):
        d = tempfile.mkdtemp()
        self._tmpdirs.append(d)

        orders_csv = self._make_csv(
            d, "orders.csv",
            ["order_id", "order_date", "delivery_date", "channel", "order_status",
             "gross_amount", "expected_deductions", "expected_net", "declared_weight_g"],
            [
                ["ORD-IN-COHORT", "2026-12-12", "2026-12-14", "Blinkit", "DELIVERED", "1000.00", "100.00", "900.00", "500"],
                ["ORD-PRIOR-PERIOD", "2026-11-26", "2026-11-28", "Blinkit", "DELIVERED", "500.00", "50.00", "450.00", "500"],
            ],
        )
        settlements_csv = self._make_csv(
            d, "settlements.csv",
            ["order_id", "settlement_date", "batch_reference", "txn_type", "settled_amount",
             "commission_fee", "shipping_fee", "tds_amount", "gst_tcs_amount", "penalty_other", "billed_weight_g"],
            [
                ["ORD-IN-COHORT", "2026-12-18", "B1", "SETTLED", "900.00", "50.00", "50.00", "0.00", "0.00", "0.00", "500"],
                ["ORD-PRIOR-PERIOD", "2026-12-02", "B0", "SETTLED", "450.00", "25.00", "25.00", "0.00", "0.00", "0.00", "500"],
            ],
        )
        out_xlsx = os.path.join(d, "out.xlsx")

        res = reconcile(
            orders_csv=orders_csv,
            settlements_csv=settlements_csv,
            profile_path=_find_profile("marketplace_default.json"),
            output_xlsx=out_xlsx,
            as_of_date=date(2026, 12, 24),
            start_date=date(2026, 12, 1),
            end_date=date(2026, 12, 15),
        )
        self.assertEqual(res["status_counts"].get("EXACT_MATCH"), 1)
        self.assertEqual(res["status_counts"].get("OUT_OF_PERIOD_SETTLEMENT"), 1)
        self.assertEqual(res["status_counts"].get("UNPAID_DELIVERED", 0), 0)
        self.assertEqual(res["status_counts"].get("MISSING_IN_BOOKS", 0), 0)
        self.assertEqual(res["dispute_count"], 0)

    def test_overpaid_is_never_silently_netted_against_shortpaid(self):
        d = tempfile.mkdtemp()
        self._tmpdirs.append(d)

        orders_csv = self._make_csv(
            d, "orders.csv",
            ["order_id", "order_date", "delivery_date", "channel", "order_status",
             "gross_amount", "expected_deductions", "expected_net", "declared_weight_g"],
            [
                ["ORD-SHORT", "2026-12-15", "2026-12-17", "Zepto", "DELIVERED", "1000.00", "100.00", "900.00", "500"],
                ["ORD-OVER", "2026-12-15", "2026-12-17", "Zepto", "DELIVERED", "1000.00", "100.00", "900.00", "500"],
            ],
        )
        settlements_csv = self._make_csv(
            d, "settlements.csv",
            ["order_id", "settlement_date", "batch_reference", "txn_type", "settled_amount",
             "commission_fee", "shipping_fee", "tds_amount", "gst_tcs_amount", "penalty_other", "billed_weight_g"],
            [
                ["ORD-SHORT", "2026-12-19", "Z1", "SETTLED", "850.00", "50.00", "50.00", "0.00", "0.00", "50.00", "500"],
                ["ORD-OVER", "2026-12-19", "Z1", "SETTLED", "950.00", "50.00", "50.00", "0.00", "0.00", "0.00", "500"],
            ],
        )
        out_xlsx = os.path.join(d, "out.xlsx")

        res = reconcile(
            orders_csv=orders_csv,
            settlements_csv=settlements_csv,
            profile_path=_find_profile("marketplace_default.json"),
            output_xlsx=out_xlsx,
            as_of_date=date(2026, 12, 24),
        )
        self.assertEqual(res["totals"]["claimable_leakage"], "50.00")
        self.assertEqual(res["totals"]["overpaid_total"], "50.00")
        self.assertEqual(res["status_counts"].get("SHORT_PAID"), 1)
        self.assertEqual(res["status_counts"].get("OVERPAID"), 1)

    def test_book_math_mismatch_and_unparseable_account_row_fail_closed(self):
        d = tempfile.mkdtemp()
        self._tmpdirs.append(d)

        orders_csv = self._make_csv(
            d, "orders.csv",
            ["order_id", "order_date", "delivery_date", "channel", "order_status",
             "gross_amount", "expected_deductions", "expected_net", "declared_weight_g"],
            [
                ["ORD-BAD-BOOK", "2026-12-15", "2026-12-17", "Blinkit", "DELIVERED", "1000.00", "100.00", "850.00", "500"],
            ],
        )
        settlements_csv = self._make_csv(
            d, "settlements.csv",
            ["order_id", "settlement_date", "batch_reference", "txn_type", "settled_amount",
             "commission_fee", "shipping_fee", "tds_amount", "gst_tcs_amount", "penalty_other", "billed_weight_g"],
            [
                ["ORD-BAD-BOOK", "2026-12-19", "B1", "SETTLED", "850.00", "50.00", "50.00", "0.00", "0.00", "0.00", "500"],
                ["", "2026-12-19", "AD-BAD", "AD_SPEND", "4.0588e+07", "0.00", "0.00", "0.00", "0.00", "0.00", "0"],
            ],
        )
        out_xlsx = os.path.join(d, "out.xlsx")

        res = reconcile(
            orders_csv=orders_csv,
            settlements_csv=settlements_csv,
            profile_path=_find_profile("marketplace_default.json"),
            output_xlsx=out_xlsx,
            as_of_date=date(2026, 12, 24),
        )
        self.assertEqual(res["status_counts"].get("PARSE_ERROR"), 1)
        self.assertEqual(res["totals"]["account_level_total"], "0.00")

    def test_money_guard_writes_large_values_as_text(self):
        d = tempfile.mkdtemp()
        self._tmpdirs.append(d)

        orders_csv = self._make_csv(
            d, "orders.csv",
            ["order_id", "order_date", "delivery_date", "channel", "order_status",
             "gross_amount", "expected_deductions", "expected_net", "declared_weight_g"],
            [
                ["ORD-HUGE", "2026-12-15", "2026-12-17", "Blinkit", "DELIVERED",
                 "1000000000100.00", "100.00", "1000000000000.00", "500"],
            ],
        )
        settlements_csv = self._make_csv(
            d, "settlements.csv",
            ["order_id", "settlement_date", "batch_reference", "txn_type", "settled_amount",
             "commission_fee", "shipping_fee", "tds_amount", "gst_tcs_amount", "penalty_other", "billed_weight_g"],
            [
                ["ORD-HUGE", "2026-12-19", "B1", "SETTLED", "1000000000000.00",
                 "100.00", "0.00", "0.00", "0.00", "0.00", "500"],
            ],
        )
        out_xlsx = os.path.join(d, "huge.xlsx")
        reconcile(orders_csv, settlements_csv, _find_profile("marketplace_default.json"), out_xlsx, as_of_date=date(2026, 12, 24))

        wb = openpyxl.load_workbook(out_xlsx, data_only=True)
        try:
            ws = wb["Reconciled_Ledger"]
            rows = list(ws.iter_rows(values_only=True))
            ci = {h: i for i, h in enumerate(rows[0])}
            self.assertIsInstance(rows[1][ci["Actual_Settled"]], str)
            self.assertEqual(rows[1][ci["Actual_Settled"]], "1000000000000.00")
            self.assertEqual(rows[1][ci["Recon_Status"]], "EXACT_MATCH")
        finally:
            wb.close()

    def test_custom_column_profile_and_shiprocket_profile(self):
        d = tempfile.mkdtemp()
        self._tmpdirs.append(d)

        custom_profile = {
            "channel_name": "Custom_Courier_X",
            "file_a_columns": {
                "order_id": "AWB_Order_Ref",
                "order_date": "Created_On",
                "delivery_date": "Delivered_On",
                "channel": "Source",
                "order_status": "State",
                "gross_amount": "Invoice_Total",
                "expected_deductions": "Expected_Freight",
                "expected_net": "Expected_COD",
                "declared_weight_g": "Pkg_Weight",
            },
            "file_b_columns": {
                "order_id": "AWB_Order_Ref",
                "settlement_date": "Remit_Date",
                "batch_reference": "CRF_ID",
                "txn_type": "Type",
                "settled_amount": "Courier_Remitted_Amt",
                "shipping_fee": "Charged_Freight",
                "billed_weight_g": "Charged_Weight",
            },
            "dispute_window_days": {"UNPAID_DELIVERED": 7, "WEIGHT_OVERCHARGE": 7, "SHORT_PAID": 7},
            "weight_tolerance_g": 50,
            "default_tolerance": "0.00",
        }
        prof_path = os.path.join(d, "custom.json")
        with open(prof_path, "w", encoding="utf-8") as f:
            json.dump(custom_profile, f)

        orders_csv = self._make_csv(
            d, "orders.csv",
            ["AWB_Order_Ref", "Created_On", "Delivered_On", "Source", "State",
             "Invoice_Total", "Expected_Freight", "Expected_COD", "Pkg_Weight"],
            [["AWB-101", "2026-12-15", "2026-12-17", "CourierX", "DELIVERED", "800.00", "60.00", "740.00", "500"]],
        )
        settlements_csv = self._make_csv(
            d, "settlements.csv",
            ["AWB_Order_Ref", "Remit_Date", "CRF_ID", "Type", "Courier_Remitted_Amt", "Charged_Freight", "Charged_Weight"],
            [["AWB-101", "2026-12-20", "CRF-99", "SETTLED", "740.00", "60.00", "500"]],
        )
        out_xlsx = os.path.join(d, "out.xlsx")

        res = reconcile(orders_csv, settlements_csv, prof_path, out_xlsx, as_of_date=date(2026, 12, 24))
        self.assertEqual(res["status_counts"].get("EXACT_MATCH"), 1)
        self.assertEqual(res["dispute_count"], 0)
        self.assertEqual(res["batch_totals"].get("CRF-99"), "740.00")

        gen_dir = os.path.join(d, "gen_sr")
        generate_dataset(seed=7, out_dir=gen_dir, total_rows=25)
        sr_out = os.path.join(d, "sr.xlsx")
        sr_res = reconcile(
            os.path.join(gen_dir, "orders.csv"),
            os.path.join(gen_dir, "settlements.csv"),
            _find_profile("shiprocket_cod.json"),
            sr_out,
            as_of_date=date(2026, 12, 24),
        )
        self.assertEqual(sr_res["totals"]["tie_out_variance"], "0.00")

    def test_cli_rejects_bad_dates_and_negative_tolerance(self):
        d = tempfile.mkdtemp()
        self._tmpdirs.append(d)
        generate_dataset(seed=42, out_dir=d, total_rows=25)
        engine_py = os.path.join(BASE_DIR, "recon_engine.py")
        prof = _find_profile("marketplace_default.json")
        out_xlsx = os.path.join(d, "out.xlsx")

        bad_arg_sets = [
            ["--as-of-date", "24-12-2026"],
            ["--start-date", "2026-12-20", "--end-date", "2026-12-10"],
            ["--tolerance", "-0.01"],
            ["--tolerance", "abc"],
        ]
        for extra in bad_arg_sets:
            proc = subprocess.run(
                [
                    sys.executable, engine_py,
                    "--orders", os.path.join(d, "orders.csv"),
                    "--settlements", os.path.join(d, "settlements.csv"),
                    "--profile", prof,
                    "--output", out_xlsx,
                ] + extra,
                capture_output=True, text=True,
            )
            self.assertEqual(proc.returncode, 1, f"Expected exit 1 for args {extra}")
            self.assertIn("[FATAL]", proc.stdout)


if __name__ == "__main__":
    unittest.main(verbosity=2)
