---
name: data-workbench
description: >-
  Profiles, cleans, deduplicates, normalizes, formats, and transforms tabular and relational data
  across Excel (.xlsx), CSV, TSV, JSON/JSONL, and SQLite/PostgreSQL/MySQL databases using
  deterministic Python CLI scripts. Handles UTF-8/BOM encoding, formula-injection sanitization,
  Persian/Arabic Unicode and digit normalization, RTL Excel layouts, schema validation, SQL DDL
  generation, and end-to-end ETL. Use whenever the user asks to inspect, clean, deduplicate,
  reformat, merge, query, validate, or convert spreadsheets, delimited text files, JSON datasets,
  or SQL databases.
---

# Data Workbench

Deterministic, script-backed workflow for inspecting, cleaning, formatting, and migrating Excel, CSV/TSV, JSON, and SQL database assets. All four bundled CLI scripts run on pure Python 3 stdlib (including OOXML `.xlsx` read/write and styling) and automatically use `openpyxl` when installed.

## Core Non-Negotiable Safety & Quality Rules

1. **Never overwrite raw source files:** Always write outputs to a new path via `--output` (`-o`). Pass `--in-place` only when the user explicitly requests in-place mutation.
2. **Profile before mutating:** Run [profile_data.py](./scripts/profile_data.py) first to inspect encoding, delimiters, sheets/tables, null sentinels, duplicates, mixed types, Persian/Arabic anomalies, and formula-injection risks before writing any cleaning rule.
3. **Reconcile every transformation:** Capture and report before/after counts (`rows_in`, `rows_out`, `nulls_fixed`, `duplicates_removed`, `formulas_neutralized`) from [clean_transform.py](./scripts/clean_transform.py) and export dropped duplicates with `--audit-dropped`.
4. **Enforce UTF-8/BOM & formula safety:** Write Excel-bound CSVs with `--output-encoding utf-8-sig` so Excel renders Unicode/Persian text cleanly. Neutralize cells starting with `=`, `+`, `@`, `\t`, `\r`, or non-numeric `-` using `--sanitize-formulas` (cleaning) and `--safe-formulas` (Excel export).
5. **Keep database queries read-only by default:** [db_bridge.py](./scripts/db_bridge.py) `query` opens SQLite in read-only mode (`?mode=ro` + `PRAGMA query_only=ON`). Never pass `--allow-write` unless the user explicitly approves mutating SQL.
6. **Preserve multilingual & Persian/Arabic fidelity:** Use `--normalize-persian` to unify Arabic `ي`/`ى` to `ی`, `ك` to `ک`, and Persian/Arabic digits (`۰-۹`, `٠-٩`) to ASCII `0-9` where needed. Use `--rtl` in [excel_formatter.py](./scripts/excel_formatter.py) for RTL workbooks.

## Routing Matrix

| User Intent | Primary Script | Reference / Example to Load |
| :--- | :--- | :--- |
| Inspect unknown CSV/TSV/XLSX/JSON/SQLite, detect encoding, nulls, duplicates, outliers, or anomalies | [profile_data.py](./scripts/profile_data.py) | [data-cleaning-and-quality.md](./references/data-cleaning-and-quality.md) |
| Clean messy tables, trim whitespace, standardize dates/numbers, normalize Persian/Arabic text, deduplicate, filter, rename | [clean_transform.py](./scripts/clean_transform.py) | [data-cleaning-and-quality.md](./references/data-cleaning-and-quality.md), [cleaning-config.example.json](./examples/cleaning-config.example.json) |
| Build styled, executive-ready `.xlsx` reports (frozen header, auto-filter, zebra striping, KPI summary, RTL, safe formulas) | [excel_formatter.py](./scripts/excel_formatter.py) | [excel-and-csv-playbook.md](./references/excel-and-csv-playbook.md) |
| Import files to SQLite, inspect schemas, run analytical SQL exports, generate SQLite/PostgreSQL/MySQL DDL, validate keys/FKs | [db_bridge.py](./scripts/db_bridge.py) | [database-and-sql-patterns.md](./references/database-and-sql-patterns.md) |
| End-to-end multi-step pipelines (messy Excel -> report, multi-CSV -> SQLite -> Excel, Persian RTL sales cleaning) | All scripts in sequence | [workflows.md](./examples/workflows.md) |

## Standard 5-Stage Data Workbench Pipeline

Follow these five stages in order for any non-trivial data task:

1. **Profile & Diagnose:** Run `profile_data.py` on every input file or database table (`--format md` for human review, `--format json` for programmatic inspection). Note encoding, sheet names, null rates, duplicate counts, mixed types, Persian/Arabic character drift, and formula-injection flags.
2. **Plan & Confirm Schema:** Define target column names (`snake_case`), data types (ISO-8601 dates, numeric columns), missing-value strategy (`drop`, `fill`, `median`, `mode`), deduplication key/survivorship (`first` vs `last`), and primary/foreign keys. For repeatable jobs, encode rules in a JSON config modeled on [cleaning-config.example.json](./examples/cleaning-config.example.json).
3. **Clean & Transform:** Run `clean_transform.py` with `--output`, `--audit-dropped`, and `--report-output` (or capture stdout JSON). Never mutate the raw source file.
4. **Load / Query / Format:**
   - For relational workflows: load cleaned tables via `db_bridge.py import` (`replace`, `append`, or `upsert`), generate target DDL via `db_bridge.py ddl`, and extract analytical views via read-only `db_bridge.py query`.
   - For spreadsheet deliverables: generate styled `.xlsx` workbooks via `excel_formatter.py` with `--safe-formulas`, `--summary`, appropriate number/date/currency formatting, and `--rtl` when required.
5. **Reconcile & Verify:** Compare `rows_in`, `rows_out`, `duplicates_removed`, and `nulls_fixed` against Stage 1 expectations. Run `db_bridge.py validate` on SQLite targets and re-profile the final artifact if schema or encoding changed.

## Quick-Start Command Templates

Run scripts from the skill directory (or pass the absolute path to `./scripts/<script>.py`).

### 1. Profile Data (`scripts/profile_data.py`)

```powershell
# Markdown profile of a CSV/TSV/XLSX/JSON/JSONL/SQLite source
python scripts/profile_data.py input.csv --format md

# JSON profile of a specific Excel sheet or SQLite table, saved to disk
python scripts/profile_data.py workbook.xlsx --sheet Sales --format json --output profile.json --max-rows 50000 --sample-values 5
```

Key flags: `--sheet NAME`, `--encoding ENC`, `--delimiter DELIM`, `--format json|md`, `--output/-o PATH`, `--max-rows N`, `--sample-values N`.

### 2. Clean & Transform (`scripts/clean_transform.py`)

```powershell
# Flag-driven cleaning with Persian normalization, deduplication, and dropped-row audit
python scripts/clean_transform.py raw.csv --output cleaned.csv --output-encoding utf-8-sig `
  --trim --collapse-spaces --normalize-columns --normalize-persian `
  --date-columns auto --numeric-columns auto --sanitize-formulas `
  --missing-strategy mode --deduplicate --dedup-keep first `
  --audit-dropped dropped_dups.csv --report-output reconcile.json

# Config-driven repeatable cleaning pipeline
python scripts/clean_transform.py raw.xlsx --sheet RawData --config examples/cleaning-config.example.json `
  --output cleaned.xlsx --output-sheet Cleaned --report-output reconcile.json
```

Key flags: `--output/-o PATH`, `--in-place`, `--config/-c PATH`, `--sheet NAME`, `--output-sheet NAME`, `--encoding ENC`, `--delimiter DELIM`, `--output-encoding utf-8-sig`, `--trim`, `--collapse-spaces`, `--normalize-columns`, `--normalize-persian`, `--date-columns COLS|auto`, `--numeric-columns COLS|auto`, `--missing-strategy none|drop|fill|median|mode`, `--fill-value VAL`, `--deduplicate`, `--dedup-subset COLS`, `--dedup-keep first|last`, `--audit-dropped PATH`, `--select-columns COLS`, `--rename-columns JSON`, `--filter EXPR`, `--sanitize-formulas`, `--report-output PATH`.

### 3. Format Publication-Grade Excel (`scripts/excel_formatter.py`)

```powershell
# Styled Excel report with KPI summary, currency/date formatting, and formula safety
python scripts/excel_formatter.py cleaned.csv --output report.xlsx --sheet-name Sales `
  --summary --safe-formulas --currency-columns total_amount --currency-symbol "$" `
  --percent-columns margin_pct --date-columns order_date --header-color 1F4E78

# RTL Persian/Arabic workbook or SQLite query export with extra sheets
python scripts/excel_formatter.py analytics.db --query "SELECT * FROM sales_summary" `
  --output persian_report.xlsx --sheet-name Summary --rtl --safe-formulas --summary `
  --extra-sheet Raw=cleaned.csv
```

Key flags: `--output/-o OUT.xlsx`, `--sheet-name Data`, `--input-sheet NAME`, `--query SQL`, `--all-sheets`, `--extra-sheet NAME=PATH`, `--rtl`, `--safe-formulas`, `--summary`, `--no-zebra`, `--no-freeze`, `--no-autofilter`, `--currency-columns COLS`, `--currency-symbol $`, `--percent-columns COLS`, `--date-columns COLS`, `--header-color 1F4E78`, `--engine auto|openpyxl|stdlib`.

### 4. SQLite & SQL Bridge (`scripts/db_bridge.py`)

```powershell
# Inspect database tables, schemas, and row counts
python scripts/db_bridge.py inspect warehouse.db --format md --sample 5

# Import CSV/XLSX/JSON into SQLite with PK, indexes, and upsert/replace mode
python scripts/db_bridge.py import cleaned.csv --db warehouse.db --table sales `
  --mode replace --pk order_id --index customer_id,order_date --normalize-columns

# Read-only SQL query exported directly to XLSX, CSV, JSON, or Markdown
python scripts/db_bridge.py query warehouse.db --sql "SELECT customer_id, SUM(amount) AS total FROM sales GROUP BY customer_id" `
  --format xlsx --output customer_totals.xlsx --limit 1000

# Generate CREATE TABLE DDL for sqlite, postgres, or mysql
python scripts/db_bridge.py ddl cleaned.csv --table sales --dialect postgres --pk order_id --not-null order_id,order_date --normalize-columns --output schema.sql

# Validate PK uniqueness, NOT NULL constraints, and foreign keys (exit 0 = pass, 1 = violations)
python scripts/db_bridge.py validate warehouse.db --table sales --pk order_id --not-null order_id,order_date --format md
```

Subcommands: `inspect` (`--format`, `--sample`), `import` (`--db`, `--table`, `--sheet`, `--mode replace|append|upsert`, `--pk`, `--index`, `--normalize-columns`, `--batch-size`), `query` (`--sql` | `--sql-file`, `--allow-write`, `--format json|csv|md|xlsx`, `--output/-o`, `--limit`), `ddl` (`--table`, `--sheet`, `--dialect sqlite|postgres|mysql`, `--pk`, `--not-null`, `--normalize-columns`, `--output/-o`), `validate` (`--table`, `--pk`, `--not-null`, `--format json|md`).

## Skill Resources

- **Scripts:** [profile_data.py](./scripts/profile_data.py), [clean_transform.py](./scripts/clean_transform.py), [excel_formatter.py](./scripts/excel_formatter.py), [db_bridge.py](./scripts/db_bridge.py)
- **References:** [excel-and-csv-playbook.md](./references/excel-and-csv-playbook.md), [data-cleaning-and-quality.md](./references/data-cleaning-and-quality.md), [database-and-sql-patterns.md](./references/database-and-sql-patterns.md)
- **Examples:** [cleaning-config.example.json](./examples/cleaning-config.example.json), [workflows.md](./examples/workflows.md)

## Verification Gate

Do not declare a data task complete until every applicable check passes:

- [ ] **Source integrity:** Raw input files remain unmodified (unless `--in-place` was explicitly requested).
- [ ] **Row & column reconciliation:** `rows_in - rows_dropped_missing - duplicates_removed - rows_filtered_out == rows_out`, and dropped records were audited if rows were removed.
- [ ] **Encoding & locale check:** Output CSVs open cleanly in Excel (`utf-8-sig`), Persian/Arabic characters and digits are consistent, and RTL sheets have `--rtl` applied when requested.
- [ ] **Security check:** Potential formula-injection payloads (`=`, `+`, `@`, `\t`, `\r`, non-numeric `-`) are neutralized in exported spreadsheets.
- [ ] **Database integrity (if applicable):** `db_bridge.py validate` exits `0` with zero PK, NOT NULL, or foreign-key violations.
- [ ] **Artifact usability:** Final `.xlsx`/`.csv`/`.json`/`.db` outputs were re-inspected (via `profile_data.py` or `db_bridge.py inspect`) and confirmed non-empty and well-formed.
