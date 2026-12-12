# Changelog

All notable changes to this project will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [1.0.0] - 2026-12-12

### Added

- **Core Skill Specification (`SKILL.md`)**: Complete 5-stage deterministic Data Workbench pipeline, routing matrix, quick-start templates, and verification gate.
- **Zero-Dependency Python CLI Scripts (`scripts/`)**:
  - `scripts/profile_data.py`: Comprehensive data profiler for CSV, TSV, XLSX, JSON/JSONL, and SQLite with encoding/BOM/delimiter detection, schema & type inference, null & duplicate metrics, IQR outlier stats, Persian/Arabic Unicode & digit anomaly detection, and formula-injection risk scanning (JSON and Markdown output).
  - `scripts/clean_transform.py`: Non-destructive cleaning and transformation pipeline supporting CLI flags and JSON config files, header normalization (`snake_case`), Persian/Arabic character (`ي`/`ى` -> `ی`, `ك` -> `ک`) and digit (`۰-۹`/`٠-٩` -> `0-9`) normalization, ISO-8601 date standardization, currency/numeric coercion, missing-value imputation (`drop`, `fill`, `median`, `mode`), deduplication with `--audit-dropped` export, row filtering, formula neutralization, and JSON reconciliation reporting.
  - `scripts/excel_formatter.py`: Publication-grade `.xlsx` generator (pure-stdlib OOXML engine with optional `openpyxl` acceleration) featuring styled headers, frozen panes (`A2`), auto-filter, smart capped column widths, zebra striping, currency/percent/date number formats, executive `--summary` KPI sheet, multi-sheet assembly, `--rtl` Right-to-Left worksheet views, and `--safe-formulas` neutralization.
  - `scripts/db_bridge.py`: Bidirectional CSV/TSV/XLSX/JSON <-> SQLite bridge with `inspect`, `import` (`replace`, `append`, `upsert` with PKs and indexes), read-only `query` (exporting to JSON, CSV, XLSX, or Markdown), `ddl` generator for SQLite, PostgreSQL, and MySQL, and `validate` for PK uniqueness, `NOT NULL`, foreign-key, and database integrity checks.
- **Reference Playbooks (`references/`)**:
  - `references/excel-and-csv-playbook.md`
  - `references/data-cleaning-and-quality.md`
  - `references/database-and-sql-patterns.md`
- **Examples (`examples/`)**:
  - `examples/cleaning-config.example.json`: Reusable JSON cleaning configuration template.
  - `examples/workflows.md`: End-to-end multi-step pipeline recipes (including Persian RTL sales cleaning and multi-CSV to SQLite to Excel reporting).
- **Persian & RTL Support**: Native handling of `utf-8-sig` BOM exports, Arabic-to-Persian Yeh/Kaf unification, Persian/Arabic-Indic digit conversion, wide-character column width estimation, and OOXML `rightToLeft="1"` sheet views.
- **Security & Safety Guards**: Non-destructive output enforcement (`--output` required unless `--in-place`), spreadsheet formula-injection neutralization (`=`, `+`, `@`, `\t`, `\r`, non-numeric `-`), and read-only SQLite query enforcement (`?mode=ro`, `PRAGMA query_only = ON`, and write-keyword blocking unless `--allow-write` is explicitly passed).
- **Automated Test Suite & CI**: Pure-stdlib `unittest` suite (`tests/test_data_workbench.py`) and cross-platform GitHub Actions CI matrix (`ubuntu-latest`, `windows-latest`, `macos-latest` on Python 3.10-3.13).
