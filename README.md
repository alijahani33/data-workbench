[English](README.md) | [فارسی (Persian)](README.fa.md)

# Data Workbench

**Deterministic, zero-dependency Agent Skill & Python CLI suite for profiling, cleaning, formatting, and migrating Excel (`.xlsx`), CSV/TSV, JSON/JSONL, and SQL databases.**

[![CI](https://github.com/alijahani33/data-workbench/actions/workflows/ci.yml/badge.svg)](https://github.com/alijahani33/data-workbench/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE)
[![Python 3.10+](https://img.shields.io/badge/Python-3.10%2B-3776AB.svg?logo=python&logoColor=white)](https://www.python.org/)
[![Dependencies: Zero](https://img.shields.io/badge/Dependencies-Zero%20(Stdlib%20Only)-2EA44F.svg)](#installation)
[![Agent Skills Spec](https://img.shields.io/badge/Agent%20Skills-Compatible-6E56CF.svg)](SKILL.md)

---

## Why `data-workbench`?

LLMs are great at planning data workflows, but ad-hoc generated scripts often silently corrupt encodings, overwrite raw files, drop rows without an audit trail, or break on Excel/Persian edge cases. **`data-workbench`** pairs an Agent Skill specification ([`SKILL.md`](SKILL.md)) with four battle-tested, deterministic Python CLI scripts:

- **Zero-Dependency, Stdlib-First:** Runs out of the box on Python 3.10+ with **zero external packages** — including native OOXML `.xlsx` reading, writing, and styling. Automatically leverages `openpyxl` when installed for enhanced workbook fidelity.
- **Non-Destructive Safety & Reconciliation:** Never overwrites raw inputs unless `--in-place` is explicitly passed. Emits machine-readable before/after reconciliation metrics (`rows_in`, `rows_out`, `nulls_fixed`, `duplicates_removed`, `formulas_neutralized`) and exports dropped duplicates via `--audit-dropped`.
- **OWASP Formula-Injection Defense:** Detects and neutralizes spreadsheet formula payloads (`=`, `+`, `@`, `\t`, `\r`, and non-numeric `-`) during cleaning (`--sanitize-formulas`) and Excel generation (`--safe-formulas`).
- **Read-Only SQLite Queries by Default:** [`db_bridge.py`](scripts/db_bridge.py) opens SQLite in strict read-only mode (`?mode=ro` + `PRAGMA query_only=ON`). Mutating SQL requires an explicit `--allow-write` flag.
- **First-Class Persian/Arabic & RTL Excel Support:** Unifies Arabic/Persian Unicode drift (`ي`/`ى` → `ی`, `ك` → `ک`), normalizes Persian/Arabic-Indic digits (`۰-۹`, `٠-٩` → `0-9`), writes Excel-safe UTF-8 BOM CSVs (`--output-encoding utf-8-sig`), and generates native right-to-left `.xlsx` sheets (`--rtl`).
- **Progressive-Disclosure Agent Skill Architecture:** Keeps context lean by routing agents from [`SKILL.md`](SKILL.md) to targeted scripts, domain playbooks in [`references/`](references/), and repeatable recipes in [`examples/`](examples/).

---

## Architecture & Pipeline

`data-workbench` follows a strict 5-stage deterministic pipeline so every transformation is diagnosed before execution and verified afterward:

```mermaid
flowchart LR
    A["1. Profile & Diagnose (profile_data.py)"] --> B["2. Plan & Schema Config (cleaning-config.json)"]
    B --> C["3. Clean & Transform (clean_transform.py)"]
    C --> D1["4a. SQLite / SQL ETL (db_bridge.py)"]
    C --> D2["4b. Styled Excel Report (excel_formatter.py)"]
    D1 --> D2
    D1 --> E["5. Reconcile & Verify (validate / re-profile)"]
    D2 --> E
```

---

## Installation

`data-workbench` follows the open [**Agent Skills**](https://agentskills.io) standard (`SKILL.md` + `scripts/` + `references/` + `examples/`). It works out of the box with **all Agent Skills-compatible AI assistants** (Claude Code, Cursor, OpenAI Codex, Gemini CLI, GitHub Copilot, Windsurf, OpenCode, Antigravity, and more) — and also runs directly as a **standalone Python CLI**.

### Option 1: Universal One-Command Install (Recommended)

Install into any detected AI coding agent automatically:

```bash
npx skills add alijahani33/data-workbench
```

### Option 2: Manual Install (`git clone`)

Clone the repository into your AI assistant's skills directory (global or project-level):

| AI Assistant / Platform | Project-Level Path | Global Path |
| :--- | :--- | :--- |
| **Universal / Standard** | `.agents/skills/data-workbench` | — |
| **Claude Code** | `.claude/skills/data-workbench` | `~/.claude/skills/data-workbench` |
| **Cursor** | `.cursor/skills/data-workbench` | `~/.cursor/skills/data-workbench` |
| **OpenAI Codex** | `.codex/skills/data-workbench` | `~/.codex/skills/data-workbench` |
| **GitHub Copilot (VS Code)** | `.github/skills/data-workbench` | `~/.copilot/skills/data-workbench` |
| **Gemini CLI / Antigravity** | `.agents/skills/data-workbench` | `~/.gemini/skills/data-workbench` *(or `~/.gemini/config/skills/data-workbench`)* |
| **Windsurf** | `.windsurf/skills/data-workbench` | `~/.codeium/windsurf/skills/data-workbench` |

Example:

```bash
git clone https://github.com/alijahani33/data-workbench.git <your-skills-dir>/data-workbench
```

### Option 3: Standalone Python CLI (No AI Agent Required)

You can also use the four scripts directly from any terminal without an AI agent:

```bash
git clone https://github.com/alijahani33/data-workbench.git
cd data-workbench
python scripts/profile_data.py your_file.xlsx --format md
```

### Optional `openpyxl` Enhancement

All four CLI scripts work **100% without third-party dependencies** using Python's standard library (including built-in OOXML `.xlsx` support). If you want `openpyxl` as the Excel backend, install it optionally:

```bash
pip install openpyxl
```

You can force either engine explicitly with `excel_formatter.py --engine auto|openpyxl|stdlib`.

---

## Quick Start & CLI Reference

Run commands from the `data-workbench` directory (or reference the full path to `scripts/<script>.py`).

| Script | Purpose | Key Flags / Subcommands |
| :--- | :--- | :--- |
| [`scripts/profile_data.py`](scripts/profile_data.py) | Inspect CSV/TSV/XLSX/JSON/JSONL/SQLite encoding, delimiters, nulls, duplicates, mixed types, Persian/Arabic anomalies, and formula-injection risks | `--sheet`, `--encoding`, `--delimiter`, `--format json\|md`, `--output/-o`, `--max-rows`, `--sample-values` |
| [`scripts/clean_transform.py`](scripts/clean_transform.py) | Trim whitespace, standardize columns/dates/numbers, normalize Persian/Arabic text, impute nulls, deduplicate with audit trail, filter, and sanitize formulas | `--output/-o`, `--in-place`, `--config/-c`, `--output-encoding utf-8-sig`, `--trim`, `--collapse-spaces`, `--normalize-columns`, `--normalize-persian`, `--date-columns`, `--numeric-columns`, `--missing-strategy`, `--deduplicate`, `--dedup-subset`, `--dedup-keep`, `--audit-dropped`, `--sanitize-formulas`, `--report-output` |
| [`scripts/excel_formatter.py`](scripts/excel_formatter.py) | Generate executive-ready `.xlsx` workbooks with frozen headers, auto-filter, zebra striping, KPI summary tab, currency/percent/date formats, RTL view, and formula safety | `--output/-o`, `--sheet-name`, `--input-sheet`, `--query`, `--all-sheets`, `--extra-sheet`, `--rtl`, `--safe-formulas`, `--summary`, `--currency-columns`, `--currency-symbol`, `--percent-columns`, `--date-columns`, `--header-color`, `--engine` |
| [`scripts/db_bridge.py`](scripts/db_bridge.py) | Inspect SQLite databases, import files with PKs/indexes (`replace`/`append`/`upsert`), run read-only SQL exports, generate multi-dialect DDL, and validate constraints | Subcommands: `inspect`, `import`, `query`, `ddl`, `validate` (`--dialect sqlite\|postgres\|mysql`, `--allow-write`, `--format json\|csv\|md\|xlsx`) |

### Copy-Pasteable Examples

#### 1. Profile an unknown dataset

```bash
python scripts/profile_data.py raw_sales.csv --format md
python scripts/profile_data.py workbook.xlsx --sheet Sales --format json --output profile.json --max-rows 50000
```

#### 2. Clean, normalize Persian/Arabic text, deduplicate & reconcile

```bash
python scripts/clean_transform.py raw.csv \
  --output cleaned.csv \
  --output-encoding utf-8-sig \
  --trim --collapse-spaces --normalize-columns --normalize-persian \
  --date-columns auto --numeric-columns auto --sanitize-formulas \
  --missing-strategy mode --deduplicate --dedup-keep first \
  --audit-dropped dropped_dups.csv \
  --report-output reconcile.json
```

Or drive repeatable pipelines from a JSON configuration file ([`examples/cleaning-config.example.json`](examples/cleaning-config.example.json)):

```bash
python scripts/clean_transform.py raw.xlsx \
  --sheet RawData \
  --config examples/cleaning-config.example.json \
  --output cleaned.xlsx \
  --output-sheet Cleaned \
  --report-output reconcile.json
```

#### 3. Build a styled, formula-safe (or RTL) Excel report

```bash
python scripts/excel_formatter.py cleaned.csv \
  --output report.xlsx \
  --sheet-name Sales \
  --summary --safe-formulas \
  --currency-columns total_amount --currency-symbol "$" \
  --percent-columns margin_pct \
  --date-columns order_date \
  --header-color 1F4E78
```

For Persian/Arabic RTL workbooks or SQLite query exports:

```bash
python scripts/excel_formatter.py analytics.db \
  --query "SELECT * FROM sales_summary" \
  --output persian_report.xlsx \
  --sheet-name Summary \
  --rtl --safe-formulas --summary \
  --extra-sheet Raw=cleaned.csv
```

#### 4. Load into SQLite, validate integrity, generate DDL & export SQL

```bash
# Import cleaned CSV into SQLite with PK and indexes
python scripts/db_bridge.py import cleaned.csv \
  --db warehouse.db --table sales \
  --mode replace --pk order_id --index customer_id,order_date --normalize-columns

# Inspect schema and validate PK / NOT NULL / FK constraints (exit 0 = pass, 1 = violations)
python scripts/db_bridge.py inspect warehouse.db --format md --sample 5
python scripts/db_bridge.py validate warehouse.db --table sales --pk order_id --not-null order_id,order_date --format md

# Generate PostgreSQL / MySQL / SQLite CREATE TABLE DDL
python scripts/db_bridge.py ddl cleaned.csv \
  --table sales --dialect postgres --pk order_id --not-null order_id,order_date \
  --normalize-columns --output schema.sql

# Read-only analytical SQL query exported directly to Excel
python scripts/db_bridge.py query warehouse.db \
  --sql "SELECT customer_id, SUM(amount) AS total FROM sales GROUP BY customer_id" \
  --format xlsx --output customer_totals.xlsx --limit 1000
```

See [`examples/workflows.md`](examples/workflows.md) for three complete end-to-end recipes (Messy Excel → Executive Report, Multi-CSV → SQLite → SQL Analytics, and Persian RTL Sales Cleaning).

---

## Repository Structure

```text
data-workbench/
├── SKILL.md                                  # Agent Skill entrypoint, rules, routing & pipeline
├── README.md                                 # English documentation
├── README.fa.md                              # Persian (فارسی) documentation
├── CONTRIBUTING.md                           # Contributor guidelines & PR checklist
├── CHANGELOG.md                              # Release history
├── LICENSE                                   # MIT License
├── scripts/
│   ├── profile_data.py                       # Data profiling & anomaly detection CLI
│   ├── clean_transform.py                    # Non-destructive cleaning, normalization & dedup CLI
│   ├── excel_formatter.py                    # Styled OOXML / openpyxl Excel report generator
│   └── db_bridge.py                          # SQLite ETL, read-only query, DDL & validator CLI
├── references/
│   ├── data-cleaning-and-quality.md          # Data quality, imputation, dedup & Persian rules
│   ├── excel-and-csv-playbook.md             # UTF-8/BOM, RTL Excel, styling & OWASP formula safety
│   └── database-and-sql-patterns.md          # SQLite/PostgreSQL/MySQL DDL, indexing & validation
├── examples/
│   ├── cleaning-config.example.json          # Repeatable JSON cleaning pipeline config
│   └── workflows.md                          # End-to-end multi-step workflow recipes
└── tests/
    └── test_data_workbench.py                # Zero-dependency stdlib unittest suite
```

Quick links: [`SKILL.md`](SKILL.md) · [`scripts/`](scripts/) · [`references/`](references/) · [`examples/`](examples/) · [`tests/`](tests/) · [`CONTRIBUTING.md`](CONTRIBUTING.md) · [`CHANGELOG.md`](CHANGELOG.md) · [`LICENSE`](LICENSE)

---

## Running Tests

The test suite uses Python's built-in `unittest` module with isolated temporary directories and requires no external packages:

```bash
python -m unittest discover -s tests -v
```

CI automatically runs the full test matrix across Linux, Windows, and macOS on Python 3.10, 3.11, 3.12, and 3.13.

---

## Contributing

Contributions are welcome! Please read [`CONTRIBUTING.md`](CONTRIBUTING.md) before opening a pull request. In short:

1. Preserve the **zero-dependency stdlib-first** principle (any optional library must gracefully fall back to stdlib).
2. Keep transformations non-destructive and reproducible.
3. Add or update unit tests in [`tests/test_data_workbench.py`](tests/test_data_workbench.py) and verify `python -m unittest discover -s tests -v` passes.

---

## License

Released under the [MIT License](LICENSE). Copyright (c) 2026 AliJahani33.
