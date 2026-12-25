# OMNI Finance Automation Suite

Deterministic, local-first Python financial audit and Indian D2C reconciliation engines built with exact `Decimal` arithmetic, fail-closed parsing, $O(1)$ streaming Excel compilation (`xlsxwriter`), and `n8n` workflow automation.

> **Why zero-LLM?** Probabilistic AI models guess numbers and drift on large ledgers. Both engines run 100% deterministic `Decimal` arithmetic locally—never exposing financial CSVs to cloud LLMs and never silently converting corrupted cells into `0.00`.

---

## Visual Proof

### 1. OMNI_Recon — 7-Day Dispute Action Queue (`recon_seed42.xlsx`)
Flags short-paid payouts, courier weight overcharges, unpaid delivered COD orders, duplicate book IDs, and parse errors with deterministic `CRITICAL` / `URGENT` / `EXPIRED` dispute deadlines.

![OMNI_Recon Dispute Action Queue](assets/omni_recon_dispute.png)

### 2. OMNI_Audit V6.3 — 50,000-Row Forensic Audit Summary (`audit_50k_v63.xlsx`)
Enforces exact `subtotal + tax - discount == total` arithmetic, strict ISO-4217 currency validation, and suppresses blended cross-currency grand totals in favor of isolated per-currency breakdowns.

![OMNI_Audit V6.3 Summary](assets/omni_audit_summary.png)

### 3. Automated Alert Pipeline (`n8n` + FastAPI Bridge)
Triggering `OMNI_Audit` via a secured local FastAPI microservice (`X-Bridge-Token` + Pydantic v2 strict validation), branching Clean vs. Quarantined runs, and emailing the formatted `.xlsx` report automatically when anomalies are detected.

![n8n OMNI_Audit Pipeline](assets/omni_audit_n8n.png)

---

## Suite Architecture

```text
omni-finance-automation/
├── omni_audit/                  # Single-ledger invoice math & currency auditor (V6.3)
│   ├── engine.py                # Streaming Decimal auditor + 3-tab Excel compiler
│   ├── test_engine.py           # 74 unit & openpyxl workbook integration tests
│   ├── generator.py             # Deterministic multi-currency chaos CSV generator
│   ├── api_bridge.py            # Secured FastAPI bridge for n8n orchestration
│   └── n8n/
│       └── OMNI_Audit_Pipeline.json
├── omni_recon/                  # 2-Way / 3-Way Indian D2C settlement & COD reconciler (V1.1)
│   ├── recon_engine.py          # Config-driven reconciler + 4-tab Excel compiler
│   ├── recon_generator.py       # Byte-deterministic (SHA-256) seeded D2C generator
│   ├── test_recon.py            # 15 unit, Step 4 & openpyxl workbook verification tests
│   ├── profiles/
│   │   ├── marketplace_default.json
│   │   └── shiprocket_cod.json
│   └── sample_output/
│       └── recon_seed42.xlsx
├── assets/                      # Verified output screenshots
├── requirements.txt
└── .gitignore
```

---

## Module 1: `OMNI_Audit` (V6.3)

A streaming forensic invoice ledger auditor engineered to run flat-memory on constrained hardware (tested on a 4 GB RAM dual-core laptop).

### Key Capabilities
- **Exact `Decimal` Gate:** Checks `subtotal + tax - discount == total` with `0.00` default tolerance (backward-compatible when no `discount` column exists) and enforces accounting bounds (`0 <= discount <= subtotal`).
- **Strict Fail-Closed Parsing:** Handles US/EU number conventions (`1,234.56` vs. `1.234,56`), accounting negatives (`($1,234.56)`), single-character and multi-character currency prefixes (`$`, `€`, `£`, `₹`, `¥`, `C$`, `US$`, `A$`, `Rs.`), while rejecting clipped leading commas (`,2,038.01`), double negatives, and lossy scientific notation (`4.0588e+07` → `SCIENTIFIC_NOTATION_LOSSY`).
- **Currency Integrity & Isolation:** Validates dedicated ISO-4217 currency columns, cross-checks against inline money symbols, quarantines mixed-currency rows (`CURRENCY_MISMATCH`), and suppresses blended cross-currency grand totals in `Audit Summary`.
- **Precision & I/O Safety:** Serializes values exceeding `999,999,999,999` (`MONEY_GUARD`) as text to avoid IEEE-754 float drift, streams rows via `xlsxwriter(constant_memory=True)`, and promotes `.tmp` artifacts atomically.
- **3-Tab Workbook Output:** `Master Audit Ledger`, `Quarantine Vault`, and `Audit Summary` with `ACTION_QUEUE` (`NONE` / `ACCOUNTING_REVIEW` / `DATA_REMEDIATION`) and `IMPLIED_TAX_RATE`.

### Verified Benchmarks (V6.3)
| Test / Dataset | Result | Runtime |
| :--- | :--- | :--- |
| **Unit & Openpyxl Suite** (`test_engine.py`) | **74 / 74 passed** | `5.9s` |
| **10,000-Row Multi-Currency Stress CSV** (`tolerance=0.00`) | `7,567` verified, `2,433` quarantined, `0` ambiguous | `10.5s` |
| **50,000-Row Ground-Truth Benchmark** (`tolerance=0.00`) | **0.0% clean false positives** (`26,377 / 26,377`), **100.0% quarantine precision** (`13,012 / 13,012`), **100.0% catch rate** on total math (`5,329`), bad discount (`4,165`), bad currency (`4,293`), blank (`193`), and junk summary (`197`) rows | `92.1s` |

### Quick Start (`OMNI_Audit`)
```bash
cd omni_audit
python test_engine.py
python engine.py messy_input.csv outputs/audit_report.xlsx
```

---

## Module 2: `OMNI_Recon` (V1.1)

A config-driven 2-way and 3-way reconciliation engine built for Indian D2C brands selling across quick-commerce/marketplaces (Blinkit, Zepto, Amazon) and courier COD partners (Shiprocket, Delhivery).

### Key Capabilities
- **Config-Driven Channel Profiles (`profiles/*.json`):** Column mappings, transaction vocabularies, dispute windows, and statutory tax labels live in JSON configuration—zero hardcoded channel schemas.
- **Statutory Tax Credit Isolation:** Separates recoverable E-commerce TDS (`u/s 393(1)` / earlier `194-O`, 0.1% → Form 168 / 26AS) and Marketplace GST TCS (`u/s 52 CGST`, 0.5% → GSTR-8) from claimable vendor leakage.
- **7-Day Dispute Clock:** Deterministic `--as-of-date` anchor computes exact integer `Days_Remaining` and routes actionable disputes into `EXPIRED`, `CRITICAL`, `URGENT`, `OPEN`, or `UNKNOWN_DATE`.
- **Evidence-Preserving Accounting Controls:**
  - Aggregates 1-to-many split settlements cleanly (`ORD-EDGE-SPLIT`).
  - Isolates `OVERPAID` orders (never silently netting overpayments against `SHORT_PAID` leakage).
  - Routes blank `order_id` rows (e.g., ad spend debit notes) to `Account_Level_Adjustments` (`NEEDS_GL_REVIEW`) while preserving a `0.00` `CASH TIE-OUT VARIANCE`.
  - Applies `--start-date`/`--end-date` to File A cohorts only, classifying prior-period payouts as `OUT_OF_PERIOD_SETTLEMENT` instead of false orphans.
- **Optional 3-Way Extensions:**
  - `--returns returns.csv`: Bridges separate `return_id` credit notes back to `original_order_id` and flags excess refund clawbacks.
  - `--bank-batches bank_batches.csv`: Verifies `SUM(File B per batch_reference) == bank total_remitted` (`CRF`/`UTR` tie-out) without ever fabricating synthetic per-order rows.
- **4-Tab Workbook Output:** `Reconciled_Ledger`, `Dispute_Action_Queue`, `Deduction_Breakdown`, and `Executive_Summary`.

### Verified Benchmarks (V1.1)
| Test / Dataset | Result |
| :--- | :--- |
| **Unit, Step 4 & Openpyxl Suite** (`test_recon.py`) | **15 / 15 passed** |
| **Cross-Platform Determinism (`--seed 42`)** | Byte-identical SHA-256 hashes across runs and OSes |
| **200-Row Golden Seed Dataset (`--as-of-date 2026-12-24`)** | `200` audited, `166` exact, `30` disputes, `₹12,973.60` claimable leakage, `-₹4,500.00` GL adjustments, **`0.00` cash tie-out variance** (`1.24s`) |
| **10,000-Row Stress Test (`--seed 42`)** | `10,000` audited, `8,518` exact, `1,478` disputes, `₹620,695.10` claimable leakage, **`0.00` cash tie-out variance** (`7.65s`) |

### Quick Start (`OMNI_Recon`)
```bash
cd omni_recon
python test_recon.py
python recon_generator.py --seed 42 --out-dir generated
python recon_engine.py --orders generated/orders.csv --settlements generated/settlements.csv --profile profiles/marketplace_default.json --output outputs/recon_seed42.xlsx --as-of-date 2026-12-24
```

---

## Installation

```bash
pip install -r requirements.txt
```

To run the local `OMNI_Audit` FastAPI bridge for `n8n`:
```bash
cd omni_audit
set "OMNI_BRIDGE_TOKEN=your-local-secret"
python -m uvicorn api_bridge:app --host 127.0.0.1 --port 8000
```

---

## Honest Scope & Known Limitations
- **Structured CSV Input Only:** Neither engine performs raw PDF/OCR extraction yet; upstream exports must be structured CSV files.
- **Audit Scope Separation:** `OMNI_Audit` deliberately scopes to **monetary arithmetic and currency integrity** (explicitly documented in `Audit Summary`). Non-monetary ERP workflow fields (e.g., vendor master spelling, PO validation, payment status enums) are outside its scope.
- **Roadmap:** Next milestone is adding a `/recon` endpoint to `api_bridge.py` and wiring `OMNI_Recon` into a dedicated `n8n` weekly dispute alert workflow.

---

## Copyright and Usage

© 2026 Pradyumn Shukla. All Rights Reserved. This repository is published strictly for portfolio demonstration and hiring evaluation; unauthorized copying, redistribution, or commercial use is not permitted.
