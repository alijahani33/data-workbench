# Excel & CSV Playbook

Practical reference for diagnosing, cleaning, normalizing, and exporting messy spreadsheets and delimited text files.

## Table of Contents
- [1. Encoding, BOM & Delimiter Detection](#1-encoding-bom--delimiter-detection)
- [2. Messy Spreadsheet Layouts](#2-messy-spreadsheet-layouts)
- [3. Persian & Arabic Unicode & Digit Normalization](#3-persian--arabic-unicode--digit-normalization)
- [4. Date & Jalali (Shamsi) Handling](#4-date--jalali-shamsi-handling)
- [5. Formula Injection (OWASP CSV / Excel Injection) Defense](#5-formula-injection-owasp-csv--excel-injection-defense)
- [6. Publication-Grade Excel Styling Standards](#6-publication-grade-excel-styling-standards)
- [7. Large File Chunking & Memory Safety](#7-large-file-chunking--memory-safety)

---

## 1. Encoding, BOM & Delimiter Detection

| Symptom | Root Cause | Fix |
|---|---|---|
| Mojibake (`Ø³Ù„Ø§Ù…`, `Ã©`) in Excel | UTF-8 file opened in Excel without BOM (Excel defaults to Windows-1252/1256) | Write CSVs for Excel with `encoding="utf-8-sig"` and `newline=""` |
| Extra blank rows in CSV on Windows | Python `csv.writer` opened without `newline=""` writes `\r\r\n` | Always pass `newline=""` to `open(..., mode="w", encoding="utf-8-sig", newline="")` |
| First header reads `\ufeffid` | UTF-8 BOM not stripped on read | Open with `encoding="utf-8-sig"` in Python |
| Broken Persian/Arabic from legacy exports | `cp1256` (Windows-1256) or `iso-8859-6` encoding | Detect via BOM/fallback order: `utf-8-sig` -> `utf-8` -> `utf-16` -> `cp1256` -> `cp1252` -> `latin-1` |
| Entire row collapsed into column A | Wrong delimiter (`;` in European/Persian Excel locales, `\t` in TSV, `|` in ERP exports) | Sniff delimiter from first 5–20 non-empty lines (`csv.Sniffer` or candidate frequency check across `,`, `;`, `\t`, `|`) |
| Embedded commas/newlines split columns | Unquoted or malformed quotes inside text fields | Enforce `csv.QUOTE_MINIMAL` on write; verify field count per row on read |

**Delimiter Sniffing Rule**: Never assume `,`. Count consistent unquoted occurrences of `,`, `;`, `\t`, `|` across the first 20 non-blank lines; pick the delimiter with the highest consistent per-row count (>0 and low variance).

---

## 2. Messy Spreadsheet Layouts

Real-world `.xlsx` files rarely start at `A1` with clean flat headers.

### Common Hazards & Deterministic Fixes

1. **Banner/Metadata Rows Above Headers**
   - *Symptom*: Rows 1–4 contain report titles, export timestamps, or blank lines; actual headers start at row 5.
   - *Fix*: Scan top 20 rows for the first row with high non-null density and mostly unique string values; set `header_row` explicitly and preserve metadata separately if needed.
2. **Merged Cells (`ws.merged_cells.ranges`)**
   - *Symptom*: Only the top-left cell of a merged range holds the value; remaining cells read as `None`.
   - *Fix*: Before extracting tabular data, iterate over `list(ws.merged_cells.ranges)`, capture the top-left value, `ws.unmerge_cells(...)`, and forward-fill the value into all cells of that range (especially for grouped category columns or multi-row headers).
3. **Multi-Row / Hierarchical Headers**
   - *Symptom*: Row 1 = `Q1` (merged across cols B–C), Row 2 = `Units`, `Revenue`.
   - *Fix*: Unmerge & forward-fill Row 1, then concatenate levels with `_` -> `q1_units`, `q1_revenue`, then normalize to `snake_case`.
4. **Embedded Subtotals, Grand Totals & Footer Notes**
   - *Symptom*: Rows like `Total`, `Subtotal`, `جمع کل`, or `Generated on ...` mixed into data rows.
   - *Fix*: Filter out summary/footer rows *before* aggregations or DB imports (log dropped rows to an audit file).
5. **Hidden Rows/Columns & Cached Formula Values**
   - Always open workbooks with `data_only=True` when reading values so Excel formulas return cached results rather than formula strings (`=SUM(A2:A10)`). Warn the user if cached values are `None` (file was never saved/recalculated by Excel).

---

## 3. Persian & Arabic Unicode & Digit Normalization

Mixed Arabic/Persian keyboard layouts break joins, grouping, filtering, and deduplication (`علي` != `علی`, `کریم` != `كريم`, `۱۲۳` != `123`).

### Standard Normalization Map

| Category | Source Characters | Canonical Target |
|---|---|---|
| Arabic Yeh -> Persian Yeh | `ي` (U+064A), `ى` (U+0649), `ئ` (context-dependent — leave `ئ` unless explicit) | `ی` (U+06CC) |
| Arabic Kaf -> Persian Kaf | `ك` (U+0643) | `ک` (U+06A9) |
| Persian Digits | `۰ ۱ ۲ ۳ ۴ ۵ ۶ ۷ ۸ ۹` (U+06F0–U+06F9) | `0 1 2 3 4 5 6 7 8 9` |
| Arabic-Indic Digits | `٠ ١ ٢ ٣ ٤ ٥ ٦ ٧ ٨ ٩` (U+0660–U+0669) | `0 1 2 3 4 5 6 7 8 9` |
| Arabic Decimal / Thousands | `٫` (U+066B), `٬` (U+066C) | `.` and `,` (strip thousands sep before numeric cast) |
| Invisible / Control Chars | `\u200b` (ZWSP), `\ufeff` (BOM), `\u200e`/`\u200f` (LRM/RLM), `\u00a0` (NBSP) | Strip or convert NBSP -> normal space; **preserve** `\u200c` (ZWNJ / نیم‌فاصله) in Persian words like `می‌شود` unless collapsing |
| Kashida (Tatweel) | `ـ` (U+0640) | Strip (`""`) |

**Rule**: Apply Unicode NFC normalization + Persian/Arabic character & digit mapping *before* deduplication, date parsing, numeric coercion, or SQL joins.

---

## 4. Date & Jalali (Shamsi) Handling

- **Canonical Storage Format**: Always store dates as ISO-8601 (`YYYY-MM-DD`) and timestamps as `YYYY-MM-DDTHH:MM:SS` (UTC or explicit offset).
- **Ambiguity Warning**: `03/04/2025` is ambiguous (US `MM/DD/YYYY` vs EU `DD/MM/YYYY`). Inspect the entire column for values >12 in positions 1 or 2 before choosing a parser; never silently mix conventions.
- **Excel Serial Dates**: Excel stores dates as days since `1899-12-30` (accounting for the 1900 leap-year bug). Convert floats like `45662` via `datetime(1899, 12, 30) + timedelta(days=val)`.
- **Jalali (Persian) Dates**:
  - Detect years in `1300–1500` (e.g., `1403/08/15`, `۱۴۰۳-۰۸-۱۵`).
  - Normalize Persian/Arabic digits to ASCII first.
  - Keep canonical Jalali as `YYYY/MM/DD` (zero-padded) for display/sorting, or convert to Gregorian ISO-8601 (`YYYY-MM-DD`) via `jdatetime` when loading into SQL databases or joining with Gregorian datasets. Never run Gregorian parsers blindly on Jalali strings (e.g., `1403/02/31` is valid in Ordibehesht but invalid in Gregorian February).

---

## 5. Formula Injection (OWASP CSV / Excel Injection) Defense

Untrusted cell values starting with `=`, `+`, `-`, `@`, `\t`, or `\r` can execute arbitrary commands or DDE payloads when opened in Excel/LibreOffice (e.g., `=CMD|' /C calc'!A0`, `@SUM(1+1)*cmd|' /C calc'!A0`).

### Defense Policy
1. **Detection**: Flag any string cell matching `^[\t\r]*[=+\-@]` during profiling (excluding valid negative numbers like `-123.45` or phone numbers if typed as numeric).
2. **Sanitization on Export**: Prefix dangerous string cells with a single apostrophe (`'`) when writing CSV/XLSX (e.g., `'=CMD|...`). Excel hides the leading apostrophe in display mode and treats the cell as literal text.
3. **Preserve Intentional Formulas**: Only allow unescaped `=` formulas when explicitly generated by your own formatter (e.g., Summary/KPI sheet `=SUM(...)`, `=AVERAGE(...)`).

---

## 6. Publication-Grade Excel Styling Standards

When producing user-facing `.xlsx` workbooks:

| Element | Standard |
|---|---|
| **Header Row** | Bold white text on dark navy/slate fill (`#1F4E78`), centered/left-aligned, subtle bottom border, height ~24pt |
| **Freeze Panes** | Freeze top header row (`ws.freeze_panes = "A2"`) so headers stay visible while scrolling |
| **Auto-Filter** | Enable Excel AutoFilter over the full used table range (`A1:<last_col><last_row>`) |
| **Column Widths** | Auto-fit based on max string length (capped at e.g. `10` min, `45` max, plus `+4` padding) |
| **Zebra Striping** | Subtle alternating row fill (`#F7F9FC`) for scannability |
| **Number Formats** | Integers: `#,##0`; Decimals/Currency: `#,##0.00` or `$#,##0.00`; Percentages: `0.0%`; Dates: `yyyy-mm-dd` |
| **RTL Sheet View** | For Persian/Arabic datasets, set `ws.views.sheetView[0].rightToLeft = True` and right-align text cells |
| **Summary Sheet** | Put KPIs / row counts / totals on a dedicated `Summary` tab; keep raw/cleaned data tabs strictly tabular |

---

## 7. Large File Chunking & Memory Safety

| File Size | Recommended Strategy |
|---|---|
| `< 50 MB` | Standard in-memory processing (`csv`, `openpyxl`, `pandas`) |
| `50 MB – 500 MB` | Stream CSV line-by-line (`csv.reader`) or chunk (`chunksize=50_000`); use `openpyxl` with `read_only=True` / `write_only=True` |
| `> 500 MB` | Load directly into SQLite or DuckDB for filtering/aggregation; never materialize full `.xlsx` (Excel hard limit is 1,048,576 rows per sheet — export aggregated summaries or Parquet/CSV instead) |
