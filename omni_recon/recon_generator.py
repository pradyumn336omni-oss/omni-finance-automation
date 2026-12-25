#!/usr/bin/env python3
"""
OMNI_Recon Step 1: Deterministic D2C Settlement & COD Chaos Generator
Stdlib only. Emits byte-identical orders.csv, settlements.csv, and expected_manifest.json
for any given --seed.
"""

import argparse
import csv
import json
import os
import random
from datetime import date, timedelta
from decimal import Decimal, ROUND_HALF_UP

TWO_DP = Decimal("0.01")
TDS_RATE = Decimal("0.001")      # 0.1% u/s 393(1) (earlier 194-O)
GST_TCS_RATE = Decimal("0.005")  # 0.5% u/s 52 CGST (GSTR-8)
ANCHOR_AS_OF_DATE = date(2026, 12, 24)


def q2(val: Decimal) -> Decimal:
    return val.quantize(TWO_DP, rounding=ROUND_HALF_UP)


def fmt(val: Decimal) -> str:
    return f"{q2(val):.2f}"


def generate_dataset(seed: int, out_dir: str, total_rows: int) -> dict:
    if total_rows < 20:
        raise ValueError("--rows must be at least 20 to fit all pinned golden edge cases.")

    rng = random.Random(seed)
    os.makedirs(out_dir, exist_ok=True)

    orders = []
    settlements = []

    status_counts = {
        "EXACT_MATCH": 0,
        "SHORT_PAID": 0,
        "OVERPAID": 0,
        "WEIGHT_OVERCHARGE": 0,
        "UNPAID_DELIVERED": 0,
        "PENDING_SETTLEMENT": 0,
        "RTO_SETTLED": 0,
        "RETURN_REFUNDED": 0,
        "DUPLICATE_BOOK_ID": 0,
        "MISSING_IN_BOOKS": 0,
        "PARSE_ERROR": 0,
    }
    golden_expectations = {}

    gross_settled_total = Decimal("0.00")
    tds_total = Decimal("0.00")
    gst_tcs_total = Decimal("0.00")
    claimable_leakage_total = Decimal("0.00")
    account_level_total = Decimal("0.00")

    def add_settlement(row: dict):
        nonlocal gross_settled_total, tds_total, gst_tcs_total, account_level_total
        settlements.append(row)
        try:
            s_amt = Decimal(row["settled_amount"])
            t_amt = Decimal(row["tds_amount"])
            g_amt = Decimal(row["gst_tcs_amount"])
            gross_settled_total += s_amt
            tds_total += t_amt
            gst_tcs_total += g_amt
            if row["order_id"] == "":
                account_level_total += s_amt
        except Exception:
            pass  # Deliberate fail-closed PARSE_ERROR row

    # ------------------------------------------------------------------
    # 1. PINNED GOLDEN EDGE CASES (all 11 scenarios + GL + COD batch)
    # ------------------------------------------------------------------

    # 1) ORD-EDGE-SHORTPAID: 125.50 shortfall (settled Dec 19 -> 2d left -> URGENT)
    orders.append({
        "order_id": "ORD-EDGE-SHORTPAID",
        "order_date": "2026-12-15",
        "delivery_date": "2026-12-17",
        "channel": "Blinkit",
        "order_status": "DELIVERED",
        "gross_amount": "1500.00",
        "expected_deductions": "225.00",
        "expected_net": "1275.00",
        "declared_weight_g": "500",
    })
    tds_sp = q2(Decimal("1500.00") * TDS_RATE)
    tcs_sp = q2(Decimal("1500.00") * GST_TCS_RATE)
    add_settlement({
        "order_id": "ORD-EDGE-SHORTPAID",
        "settlement_date": "2026-12-19",
        "batch_reference": "BLK-SET-20261219",
        "txn_type": "SETTLED",
        "settled_amount": "1140.50",
        "commission_fee": "150.00",
        "shipping_fee": "75.00",
        "tds_amount": fmt(tds_sp),
        "gst_tcs_amount": fmt(tcs_sp),
        "penalty_other": "125.50",
        "billed_weight_g": "500",
    })
    status_counts["SHORT_PAID"] += 1
    claimable_leakage_total += Decimal("125.50")
    golden_expectations["ORD-EDGE-SHORTPAID"] = {
        "expected_status": "SHORT_PAID",
        "expected_claimable": "125.50",
        "expected_urgency": "URGENT",
    }

    # 2) ORD-EDGE-WEIGHT: Shiprocket COD weight overcharge (+65.00, 1d left -> CRITICAL)
    orders.append({
        "order_id": "ORD-EDGE-WEIGHT",
        "order_date": "2026-12-14",
        "delivery_date": "2026-12-16",
        "channel": "Shiprocket_COD",
        "order_status": "DELIVERED",
        "gross_amount": "999.00",
        "expected_deductions": "80.00",
        "expected_net": "919.00",
        "declared_weight_g": "500",
    })
    add_settlement({
        "order_id": "ORD-EDGE-WEIGHT",
        "settlement_date": "2026-12-18",
        "batch_reference": "SR_COD_20261218_001",
        "txn_type": "WEIGHT_ADJ",
        "settled_amount": "854.00",
        "commission_fee": "0.00",
        "shipping_fee": "145.00",
        "tds_amount": "0.00",
        "gst_tcs_amount": "0.00",
        "penalty_other": "0.00",
        "billed_weight_g": "1000",
    })
    status_counts["WEIGHT_OVERCHARGE"] += 1
    claimable_leakage_total += Decimal("65.00")
    golden_expectations["ORD-EDGE-WEIGHT"] = {
        "expected_status": "WEIGHT_OVERCHARGE",
        "expected_claimable": "65.00",
        "expected_urgency": "CRITICAL",
    }

    # 3) ORD-EDGE-DUP: Duplicate order_id in File A -> DUPLICATE_BOOK_ID
    for _ in range(2):
        orders.append({
            "order_id": "ORD-EDGE-DUP",
            "order_date": "2026-12-12",
            "delivery_date": "2026-12-14",
            "channel": "Amazon",
            "order_status": "DELIVERED",
            "gross_amount": "800.00",
            "expected_deductions": "120.00",
            "expected_net": "680.00",
            "declared_weight_g": "400",
        })
    add_settlement({
        "order_id": "ORD-EDGE-DUP",
        "settlement_date": "2026-12-16",
        "batch_reference": "AMZ-SET-20261216",
        "txn_type": "SETTLED",
        "settled_amount": "675.20",
        "commission_fee": "80.00",
        "shipping_fee": "40.00",
        "tds_amount": "0.80",
        "gst_tcs_amount": "4.00",
        "penalty_other": "0.00",
        "billed_weight_g": "400",
    })
    status_counts["DUPLICATE_BOOK_ID"] += 1
    golden_expectations["ORD-EDGE-DUP"] = {
        "expected_status": "DUPLICATE_BOOK_ID",
        "expected_claimable": "0.00",
    }

    # 4) ORD-EDGE-UNPAID: Delivered Dec 18, absent from File B -> 1d left -> CRITICAL
    orders.append({
        "order_id": "ORD-EDGE-UNPAID",
        "order_date": "2026-12-15",
        "delivery_date": "2026-12-18",
        "channel": "Shiprocket_COD",
        "order_status": "DELIVERED",
        "gross_amount": "1299.00",
        "expected_deductions": "99.00",
        "expected_net": "1200.00",
        "declared_weight_g": "500",
    })
    status_counts["UNPAID_DELIVERED"] += 1
    claimable_leakage_total += Decimal("1200.00")
    golden_expectations["ORD-EDGE-UNPAID"] = {
        "expected_status": "UNPAID_DELIVERED",
        "expected_claimable": "1200.00",
        "expected_urgency": "CRITICAL",
    }

    # 5) ORD-EDGE-INTRANSIT: Still in transit -> PENDING_SETTLEMENT
    orders.append({
        "order_id": "ORD-EDGE-INTRANSIT",
        "order_date": "2026-12-23",
        "delivery_date": "",
        "channel": "Shiprocket_COD",
        "order_status": "IN_TRANSIT",
        "gross_amount": "750.00",
        "expected_deductions": "60.00",
        "expected_net": "690.00",
        "declared_weight_g": "300",
    })
    status_counts["PENDING_SETTLEMENT"] += 1
    golden_expectations["ORD-EDGE-INTRANSIT"] = {
        "expected_status": "PENDING_SETTLEMENT",
        "expected_claimable": "0.00",
    }

    # 6) ORD-EDGE-RTO: Courier Return to Origin -> RTO_SETTLED
    orders.append({
        "order_id": "ORD-EDGE-RTO",
        "order_date": "2026-12-10",
        "delivery_date": "",
        "channel": "Shiprocket_COD",
        "order_status": "RTO",
        "gross_amount": "650.00",
        "expected_deductions": "70.00",
        "expected_net": "580.00",
        "declared_weight_g": "400",
    })
    add_settlement({
        "order_id": "ORD-EDGE-RTO",
        "settlement_date": "2026-12-17",
        "batch_reference": "SR_COD_20261218_001",
        "txn_type": "RTO",
        "settled_amount": "-95.00",
        "commission_fee": "0.00",
        "shipping_fee": "95.00",
        "tds_amount": "0.00",
        "gst_tcs_amount": "0.00",
        "penalty_other": "0.00",
        "billed_weight_g": "400",
    })
    status_counts["RTO_SETTLED"] += 1
    golden_expectations["ORD-EDGE-RTO"] = {
        "expected_status": "RTO_SETTLED",
        "expected_claimable": "0.00",
    }

    # 7) ORD-EDGE-RETURN: Post-delivery customer return -> RETURN_REFUNDED
    orders.append({
        "order_id": "ORD-EDGE-RETURN",
        "order_date": "2026-12-08",
        "delivery_date": "2026-12-10",
        "channel": "Blinkit",
        "order_status": "DELIVERED",
        "gross_amount": "1100.00",
        "expected_deductions": "165.00",
        "expected_net": "935.00",
        "declared_weight_g": "500",
    })
    add_settlement({
        "order_id": "ORD-EDGE-RETURN",
        "settlement_date": "2026-12-15",
        "batch_reference": "BLK-SET-20261219",
        "txn_type": "RETURN_REFUND",
        "settled_amount": "-1100.00",
        "commission_fee": "0.00",
        "shipping_fee": "0.00",
        "tds_amount": "0.00",
        "gst_tcs_amount": "0.00",
        "penalty_other": "0.00",
        "billed_weight_g": "500",
    })
    status_counts["RETURN_REFUNDED"] += 1
    golden_expectations["ORD-EDGE-RETURN"] = {
        "expected_status": "RETURN_REFUNDED",
        "expected_claimable": "0.00",
    }

    # 8) ORD-EDGE-SPLIT: Paid cleanly across 2 settlement rows -> EXACT_MATCH
    orders.append({
        "order_id": "ORD-EDGE-SPLIT",
        "order_date": "2026-12-11",
        "delivery_date": "2026-12-13",
        "channel": "Amazon",
        "order_status": "DELIVERED",
        "gross_amount": "2000.00",
        "expected_deductions": "300.00",
        "expected_net": "1700.00",
        "declared_weight_g": "800",
    })
    add_settlement({
        "order_id": "ORD-EDGE-SPLIT",
        "settlement_date": "2026-12-15",
        "batch_reference": "AMZ-SET-20261216",
        "txn_type": "SETTLED",
        "settled_amount": "1000.00",
        "commission_fee": "200.00",
        "shipping_fee": "0.00",
        "tds_amount": "2.00",
        "gst_tcs_amount": "10.00",
        "penalty_other": "0.00",
        "billed_weight_g": "800",
    })
    add_settlement({
        "order_id": "ORD-EDGE-SPLIT",
        "settlement_date": "2026-12-16",
        "batch_reference": "AMZ-SET-20261216",
        "txn_type": "SETTLED",
        "settled_amount": "688.00",
        "commission_fee": "0.00",
        "shipping_fee": "100.00",
        "tds_amount": "0.00",
        "gst_tcs_amount": "0.00",
        "penalty_other": "0.00",
        "billed_weight_g": "800",
    })
    status_counts["EXACT_MATCH"] += 1
    golden_expectations["ORD-EDGE-SPLIT"] = {
        "expected_status": "EXACT_MATCH",
        "expected_claimable": "0.00",
    }

    # 9) ORD-EDGE-OVERPAID: Paid +50.00 above expected -> OVERPAID (never silently netted)
    orders.append({
        "order_id": "ORD-EDGE-OVERPAID",
        "order_date": "2026-12-12",
        "delivery_date": "2026-12-14",
        "channel": "Zepto",
        "order_status": "DELIVERED",
        "gross_amount": "1000.00",
        "expected_deductions": "150.00",
        "expected_net": "850.00",
        "declared_weight_g": "500",
    })
    add_settlement({
        "order_id": "ORD-EDGE-OVERPAID",
        "settlement_date": "2026-12-18",
        "batch_reference": "ZEP-SET-20261218",
        "txn_type": "SETTLED",
        "settled_amount": "894.00",
        "commission_fee": "100.00",
        "shipping_fee": "50.00",
        "tds_amount": "1.00",
        "gst_tcs_amount": "5.00",
        "penalty_other": "0.00",
        "billed_weight_g": "500",
    })
    status_counts["OVERPAID"] += 1
    golden_expectations["ORD-EDGE-OVERPAID"] = {
        "expected_status": "OVERPAID",
        "expected_claimable": "0.00",
    }

    # 10) ORD-EDGE-PARSE: Corrupted leading comma ",407.60" -> PARSE_ERROR (fail-closed)
    orders.append({
        "order_id": "ORD-EDGE-PARSE",
        "order_date": "2026-12-13",
        "delivery_date": "2026-12-15",
        "channel": "Blinkit",
        "order_status": "DELIVERED",
        "gross_amount": "1600.00",
        "expected_deductions": "192.40",
        "expected_net": "1407.60",
        "declared_weight_g": "600",
    })
    add_settlement({
        "order_id": "ORD-EDGE-PARSE",
        "settlement_date": "2026-12-18",
        "batch_reference": "BLK-SET-20261219",
        "txn_type": "SETTLED",
        "settled_amount": ",407.60",
        "commission_fee": "120.00",
        "shipping_fee": "72.40",
        "tds_amount": "1.60",
        "gst_tcs_amount": "8.00",
        "penalty_other": "0.00",
        "billed_weight_g": "600",
    })
    status_counts["PARSE_ERROR"] += 1
    golden_expectations["ORD-EDGE-PARSE"] = {
        "expected_status": "PARSE_ERROR",
        "expected_claimable": "0.00",
    }

    # 11) ORD-EDGE-ORPHAN: Exists only in File B -> MISSING_IN_BOOKS
    add_settlement({
        "order_id": "ORD-EDGE-ORPHAN",
        "settlement_date": "2026-12-19",
        "batch_reference": "BLK-SET-20261219",
        "txn_type": "PENALTY",
        "settled_amount": "-250.00",
        "commission_fee": "0.00",
        "shipping_fee": "0.00",
        "tds_amount": "0.00",
        "gst_tcs_amount": "0.00",
        "penalty_other": "250.00",
        "billed_weight_g": "0",
    })
    status_counts["MISSING_IN_BOOKS"] += 1
    claimable_leakage_total += Decimal("250.00")
    golden_expectations["ORD-EDGE-ORPHAN"] = {
        "expected_status": "MISSING_IN_BOOKS",
        "expected_claimable": "250.00",
    }

    # 12) Blank order_id account-level row -> Account_Level_Adjustments (NEEDS_GL_REVIEW)
    add_settlement({
        "order_id": "",
        "settlement_date": "2026-12-20",
        "batch_reference": "CN_DEC2026_AD_SPEND_001",
        "txn_type": "AD_SPEND",
        "settled_amount": "-4500.00",
        "commission_fee": "0.00",
        "shipping_fee": "0.00",
        "tds_amount": "0.00",
        "gst_tcs_amount": "0.00",
        "penalty_other": "4500.00",
        "billed_weight_g": "0",
    })

    # 13) Batch COD cluster (5 delivered orders under SR_COD_20261220_BATCH)
    batch_cod_sum = Decimal("0.00")
    for idx in range(1, 6):
        oid = f"ORD-COD-BATCH-{idx:02d}"
        gross = q2(Decimal(500 + idx * 100))
        ded = Decimal("65.00")
        net = gross - ded
        orders.append({
            "order_id": oid,
            "order_date": "2026-12-14",
            "delivery_date": "2026-12-16",
            "channel": "Shiprocket_COD",
            "order_status": "DELIVERED",
            "gross_amount": fmt(gross),
            "expected_deductions": fmt(ded),
            "expected_net": fmt(net),
            "declared_weight_g": "500",
        })
        add_settlement({
            "order_id": oid,
            "settlement_date": "2026-12-20",
            "batch_reference": "SR_COD_20261220_BATCH",
            "txn_type": "SETTLED",
            "settled_amount": fmt(net),
            "commission_fee": "0.00",
            "shipping_fee": fmt(ded),
            "tds_amount": "0.00",
            "gst_tcs_amount": "0.00",
            "penalty_other": "0.00",
            "billed_weight_g": "500",
        })
        batch_cod_sum += net
        status_counts["EXACT_MATCH"] += 1

    # ------------------------------------------------------------------
    # 2. SYNTHETIC BACKGROUND ORDERS (seeded, deterministic)
    # ------------------------------------------------------------------
    channels = ["Blinkit", "Zepto", "Amazon", "Shiprocket_COD"]
    remaining = max(0, total_rows - len(orders))
    base_date = date(2026, 12, 1)

    for i in range(1, remaining + 1):
        oid = f"ORD-2026-{10000 + i}"
        ch = rng.choice(channels)
        o_dt = base_date + timedelta(days=rng.randint(0, 16))
        d_dt = o_dt + timedelta(days=rng.randint(1, 3))
        s_dt = d_dt + timedelta(days=rng.randint(2, 4))

        gross = q2(Decimal(rng.randint(299, 3499)))
        is_marketplace = ch != "Shiprocket_COD"
        comm = q2(gross * Decimal("0.10")) if is_marketplace else Decimal("0.00")
        ship = q2(Decimal(rng.choice([55, 65, 75, 85])))
        exp_ded = comm + ship
        exp_net = gross - exp_ded
        decl_w = rng.choice([250, 500, 750, 1000])

        tds = q2(gross * TDS_RATE) if is_marketplace else Decimal("0.00")
        tcs = q2(gross * GST_TCS_RATE) if is_marketplace else Decimal("0.00")
        expected_cash = exp_net - tds - tcs

        orders.append({
            "order_id": oid,
            "order_date": o_dt.isoformat(),
            "delivery_date": d_dt.isoformat(),
            "channel": ch,
            "order_status": "DELIVERED",
            "gross_amount": fmt(gross),
            "expected_deductions": fmt(exp_ded),
            "expected_net": fmt(exp_net),
            "declared_weight_g": str(decl_w),
        })

        roll = rng.random()
        if roll < 0.85:
            add_settlement({
                "order_id": oid,
                "settlement_date": s_dt.isoformat(),
                "batch_reference": f"{ch[:3].upper()}-SET-{s_dt.strftime('%Y%m%d')}",
                "txn_type": "SETTLED",
                "settled_amount": fmt(expected_cash),
                "commission_fee": fmt(comm),
                "shipping_fee": fmt(ship),
                "tds_amount": fmt(tds),
                "gst_tcs_amount": fmt(tcs),
                "penalty_other": "0.00",
                "billed_weight_g": str(decl_w),
            })
            status_counts["EXACT_MATCH"] += 1
        elif roll < 0.93:
            shortfall = q2(Decimal(rng.randint(20, 180)))
            add_settlement({
                "order_id": oid,
                "settlement_date": s_dt.isoformat(),
                "batch_reference": f"{ch[:3].upper()}-SET-{s_dt.strftime('%Y%m%d')}",
                "txn_type": "SETTLED",
                "settled_amount": fmt(expected_cash - shortfall),
                "commission_fee": fmt(comm),
                "shipping_fee": fmt(ship),
                "tds_amount": fmt(tds),
                "gst_tcs_amount": fmt(tcs),
                "penalty_other": fmt(shortfall),
                "billed_weight_g": str(decl_w),
            })
            status_counts["SHORT_PAID"] += 1
            claimable_leakage_total += shortfall
        elif roll < 0.97:
            surcharge = q2(Decimal(rng.choice([35, 50, 75])))
            add_settlement({
                "order_id": oid,
                "settlement_date": s_dt.isoformat(),
                "batch_reference": f"{ch[:3].upper()}-SET-{s_dt.strftime('%Y%m%d')}",
                "txn_type": "WEIGHT_ADJ",
                "settled_amount": fmt(expected_cash - surcharge),
                "commission_fee": fmt(comm),
                "shipping_fee": fmt(ship + surcharge),
                "tds_amount": fmt(tds),
                "gst_tcs_amount": fmt(tcs),
                "penalty_other": "0.00",
                "billed_weight_g": str(decl_w + 500),
            })
            status_counts["WEIGHT_OVERCHARGE"] += 1
            claimable_leakage_total += surcharge
        else:
            status_counts["UNPAID_DELIVERED"] += 1
            claimable_leakage_total += exp_net

    # ------------------------------------------------------------------
    # 3. WRITE BYTE-DETERMINISTIC OUTPUTS (UTF-8, LF line endings)
    # ------------------------------------------------------------------
    order_fields = [
        "order_id", "order_date", "delivery_date", "channel",
        "order_status", "gross_amount", "expected_deductions",
        "expected_net", "declared_weight_g",
    ]
    settlement_fields = [
        "order_id", "settlement_date", "batch_reference", "txn_type",
        "settled_amount", "commission_fee", "shipping_fee",
        "tds_amount", "gst_tcs_amount", "penalty_other", "billed_weight_g",
    ]

    with open(os.path.join(out_dir, "orders.csv"), "w", encoding="utf-8", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=order_fields, lineterminator="\n")
        writer.writeheader()
        writer.writerows(orders)

    with open(os.path.join(out_dir, "settlements.csv"), "w", encoding="utf-8", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=settlement_fields, lineterminator="\n")
        writer.writeheader()
        writer.writerows(settlements)

    manifest = {
        "seed": seed,
        "anchor_as_of_date": ANCHOR_AS_OF_DATE.isoformat(),
        "order_rows_written": len(orders),
        "settlement_rows_written": len(settlements),
        "status_counts": status_counts,
        "totals": {
            "gross_settled": fmt(gross_settled_total),
            "tds_total": fmt(tds_total),
            "gst_tcs_total": fmt(gst_tcs_total),
            "claimable_leakage": fmt(claimable_leakage_total),
            "account_level_total": fmt(account_level_total),
            "cod_batch_cluster_total": fmt(batch_cod_sum),
        },
        "golden_expectations": golden_expectations,
    }

    with open(os.path.join(out_dir, "expected_manifest.json"), "w", encoding="utf-8", newline="\n") as f:
        json.dump(manifest, f, indent=2, sort_keys=True)
        f.write("\n")

    return manifest


def main():
    parser = argparse.ArgumentParser(description="OMNI_Recon deterministic test data generator")
    parser.add_argument("--seed", type=int, default=42, help="Random seed (default: 42)")
    parser.add_argument("--out-dir", default="generated", help="Output directory (default: generated)")
    parser.add_argument("--rows", type=int, default=200, help="Target File A order rows (default: 200)")
    args = parser.parse_args()

    manifest = generate_dataset(args.seed, args.out_dir, args.rows)
    print(
        f"[GENERATED] seed={args.seed} orders={manifest['order_rows_written']} "
        f"settlements={manifest['settlement_rows_written']} "
        f"claimable_leakage={manifest['totals']['claimable_leakage']}"
    )


if __name__ == "__main__":
    main()
