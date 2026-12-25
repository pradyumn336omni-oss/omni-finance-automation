"""Deterministic synthetic stress-test generator for OMNI_Audit V6.2.

Usage (both positional and flag forms supported):
  python generator.py 10000 42
  python generator.py --output messy_input.csv --rows 10000 --seed 42
"""
import argparse
import csv
import datetime
import random
import sys


def generate_stress_test_csv(filename="messy_input.csv", num_rows=10000, seed=None):
    rng = random.Random(seed)
    print(f"[SYNTHESIZER] Generating {num_rows} rows (seed={seed}) -> {filename}...")

    clients = [
        "Alpha Corp", "Beta LLC", "Gamma Systems",
        "Delta Logistics", "Epsilon Tech", "Zeta Global",
    ]
    # Clean currency & spacing formatting variations (no accidental leading comma)
    valid_artifacts = ["$", "€", "£", "₹", "USD ", "EUR ", "INR ", " ", ""]

    with open(filename, mode="w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["invoice_id", "date", "client_name", "subtotal", "tax", "total"])

        base_date = datetime.date(2023, 1, 1)

        for i in range(1, num_rows + 1):
            inv_id = f"INV-{100000 + i}"
            days_offset = rng.randint(0, 365)
            trans_date = (base_date + datetime.timedelta(days=days_offset)).strftime("%Y-%m-%d")
            client = rng.choice(clients)

            sub = round(rng.uniform(10.0, 5000.0), 2)
            tax_rate = rng.choice([0.05, 0.10, 0.15, 0.20])
            tax = round(sub * tax_rate, 2)
            total = round(sub + tax, 2)

            roll = rng.random()
            # 1. Valid multi-currency OCR formatting (30%)
            if roll < 0.30:
                art = rng.choice(valid_artifacts)
                sub_str = f"{art}{sub:,.2f} "
                tax_str = f" {art}{tax:,.2f}"
                total_str = f"{art}{total:,.2f}"
            # 2. Missing / Null OCR records (7%)
            elif roll < 0.37:
                sub_str, tax_str, total_str = "N/A", "", "None"
            # 3. Deliberate malformed OCR corruption (3%) — tests strict whitelist
            elif roll < 0.40:
                corrupt = rng.choice(["abc123", "1O0.00", f",{sub:,.2f}", "$$123.45"])
                sub_str, tax_str, total_str = corrupt, str(tax), str(total)
            # 4. Plain decimal rows (60%)
            else:
                sub_str, tax_str, total_str = str(sub), str(tax), str(total)

            # 5. Arithmetic corruption (15% of rows -> CRITICAL_MISMATCH)
            if rng.random() < 0.15:
                sabotaged_total = round(total + rng.uniform(-150.0, 150.0), 2)
                total_str = str(sabotaged_total)

            writer.writerow([inv_id, trans_date, client, sub_str, tax_str, total_str])

    print(f"[SUCCESS] {filename} created.")


def _parse_args(argv):
    # Support legacy positional invocation: python generator.py [rows] [seed]
    if argv and not argv[0].startswith("-"):
        rows = int(argv[0])
        seed_val = int(argv[1]) if len(argv) > 1 else None
        return "messy_input.csv", rows, seed_val

    parser = argparse.ArgumentParser(description="Generate reproducible OMNI_Audit stress CSV.")
    parser.add_argument("--output", default="messy_input.csv", help="Output CSV filename")
    parser.add_argument("--rows", type=int, default=10000, help="Number of rows")
    parser.add_argument("--seed", type=int, default=None, help="Random seed for reproducibility")
    args = parser.parse_args(argv)
    return args.output, args.rows, args.seed


if __name__ == "__main__":
    out_file, rows, seed_val = _parse_args(sys.argv[1:])
    generate_stress_test_csv(out_file, num_rows=rows, seed=seed_val)