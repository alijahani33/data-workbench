# Data Workbench End-to-End Workflows

Three concrete, copy-pasteable workflow recipes using the `data-workbench` CLI scripts (`scripts/profile_data.py`, `scripts/clean_transform.py`, `scripts/excel_formatter.py`, `scripts/db_bridge.py`).

Run commands from the skill directory or replace `scripts/...` with the full path to the skill's `scripts/` folder.

---

## Workflow 1: Messy Excel -> Clean Formatted Executive Report

**Scenario**: You receive `raw_sales.xlsx` (sheet `Q1 Raw`) with inconsistent headers, mixed date formats, currency strings (`$1,250.50`), duplicate rows, missing values, and untrusted user notes. You need a clean, presentation-ready `.xlsx` report with a KPI summary tab and an audit trail of dropped rows.

### Step 1 — Profile the Raw Workbook
```powershell
python scripts/profile_data.py raw_sales.xlsx --sheet "Q1 Raw" --format md --output profile_before.md
```
Inspect `profile_before.md` for null rates, duplicate count, mixed types, and formula-injection warnings.

### Step 2 — Clean, Deduplicate & Reconcile (Non-Destructive)
```powershell
python scripts/clean_transform.py raw_sales.xlsx `
  --sheet "Q1 Raw" `
  --output cleaned_sales.csv `
  --config examples/cleaning-config.example.json `
  --audit-dropped dropped_sales_audit.csv `
  --report-output reconciliation_report.json
```
Verify `reconciliation_report.json`: `rows_in == rows_out + rows_dropped_missing + duplicates_removed + rows_filtered_out`.

### Step 3 — Format into a Publication-Grade Excel Workbook
```powershell
python scripts/excel_formatter.py cleaned_sales.csv `
  --output Q1_Sales_Executive_Report.xlsx `
  --sheet-name "Cleaned Sales" `
  --currency-columns total,unit_price `
  --date-columns order_date `
  --safe-formulas `
  --summary
```

### Step 4 — Post-Clean Verification Profile
```powershell
python scripts/profile_data.py Q1_Sales_Executive_Report.xlsx --sheet "Cleaned Sales" --format md
```

---

## Workflow 2: Multi-CSV -> Normalized SQLite DB + SQL Analytics -> Excel Export

**Scenario**: You have two CSV exports (`customers.csv` and `orders.csv`) that need cleaning, relational loading into `analytics.db` with primary keys and indexes, schema validation, PostgreSQL DDL generation for production handoff, and an aggregated SQL-to-Excel report.

### Step 1 — Profile & Clean Both Source Files
```powershell
python scripts/profile_data.py customers.csv --format md
python scripts/profile_data.py orders.csv --format md

python scripts/clean_transform.py customers.csv -o customers_clean.csv `
  --trim --collapse-spaces --normalize-columns --deduplicate --dedup-subset customer_id --sanitize-formulas

python scripts/clean_transform.py orders.csv -o orders_clean.csv `
  --trim --collapse-spaces --normalize-columns --date-columns auto --numeric-columns auto `
  --deduplicate --dedup-subset order_id --sanitize-formulas
```

### Step 2 — Generate Production DDL (Optional Handoff)
```powershell
python scripts/db_bridge.py ddl orders_clean.csv `
  --table orders --dialect postgres --pk order_id --not-null order_id,customer_id,order_date `
  --output orders_postgres.sql
```

### Step 3 — Import into SQLite with Keys & Indexes
```powershell
python scripts/db_bridge.py import customers_clean.csv `
  --db analytics.db --table customers --mode replace --pk customer_id --index region

python scripts/db_bridge.py import orders_clean.csv `
  --db analytics.db --table orders --mode replace --pk order_id --index customer_id,order_date
```

### Step 4 — Inspect & Validate Integrity
```powershell
python scripts/db_bridge.py inspect analytics.db --format md
python scripts/db_bridge.py validate analytics.db --table orders --pk order_id --not-null order_id,customer_id
```

### Step 5 — Run Read-Only Analytical SQL & Export Styled Excel
```powershell
python scripts/db_bridge.py query analytics.db `
  --sql "SELECT c.region, COUNT(o.order_id) AS orders, ROUND(SUM(o.amount), 2) AS total_revenue FROM orders o JOIN customers c ON o.customer_id = c.customer_id GROUP BY c.region ORDER BY total_revenue DESC" `
  --format csv --output regional_revenue.csv

python scripts/excel_formatter.py regional_revenue.csv `
  --output Regional_Revenue_Report.xlsx `
  --sheet-name "By Region" `
  --currency-columns total_revenue `
  --safe-formulas `
  --summary
```

---

## Workflow 3: Persian / RTL Sales Sheet Cleaning & Deduplication

**Scenario**: A Persian CRM export (`foroush_raw.csv`, UTF-8 or Windows-1256) contains mixed Arabic/Persian characters (`علی كریمي` vs `علی کریمی`), Persian/Arabic-Indic digits (`۱۲۵۰۰۰۰` / `١٢٥٠٠٠٠`), duplicate invoices, missing city values, and formula-like text. You need a deduplicated Excel workbook with RTL sheet view and UTF-8 BOM CSV backup.

### Step 1 — Profile for Persian/Arabic & Encoding Anomalies
```powershell
python scripts/profile_data.py foroush_raw.csv --format md
```
Check the `persian_arabic_anomalies` and `encoding` sections in the profile output.

### Step 2 — Normalize Persian/Arabic Text & Digits, Deduplicate, and Audit
```powershell
python scripts/clean_transform.py foroush_raw.csv `
  --output foroush_clean.csv `
  --output-encoding utf-8-sig `
  --trim --collapse-spaces --normalize-columns --normalize-persian `
  --numeric-columns auto --date-columns auto `
  --missing-strategy fill --fill-value "نامشخص" `
  --deduplicate --dedup-keep first `
  --audit-dropped foroush_duplicates.csv `
  --sanitize-formulas `
  --report-output foroush_reconciliation.json
```

### Step 3 — Generate Styled RTL Excel Workbook
```powershell
python scripts/excel_formatter.py foroush_clean.csv `
  --output Foroush_Clean_RTL.xlsx `
  --sheet-name "فروش" `
  --rtl `
  --safe-formulas `
  --summary
```
The resulting workbook opens right-to-left in Microsoft Excel with frozen headers, auto-filter, zebra striping, neutralized formulas, and a `Summary` KPI tab.
