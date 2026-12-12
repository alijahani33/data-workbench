# Data Cleaning & Quality Reference

Systematic framework for profiling, cleaning, deduplicating, validating, and reconciling tabular datasets.

## Table of Contents
- [1. The Six Data Quality Dimensions](#1-the-six-data-quality-dimensions)
- [2. Profiling-First Workflow (Non-Negotiable)](#2-profiling-first-workflow-non-negotiable)
- [3. Deterministic Cleaning Recipes](#3-deterministic-cleaning-recipes)
- [4. Exact vs. Fuzzy Deduplication](#4-exact-vs-fuzzy-deduplication)
- [5. Outlier Detection & Handling](#5-outlier-detection--handling)
- [6. Schema Validation Contracts](#6-schema-validation-contracts)
- [7. Mandatory Before/After Reconciliation Checklist](#7-mandatory-beforeafter-reconciliation-checklist)

---

## 1. The Six Data Quality Dimensions

Before writing any transformation, diagnose issues across all six dimensions:

| Dimension | Question to Ask | Typical Signals |
|---|---|---|
| **Completeness** | Are required fields populated? | Null rates, empty strings `""`, sentinel strings (`N/A`, `null`, `-`, `نامشخص`) |
| **Uniqueness** | Are entities represented once? | Exact duplicate rows, duplicate business keys (e.g., same `order_id` or `email`) |
| **Validity** | Do values conform to type, format, and domain rules? | Mixed types in numeric cols (`$1,200`, `TBD`), invalid dates, out-of-range percentages |
| **Consistency** | Are identical concepts represented identically? | `Tehran` vs `tehran` vs `تهران`, `علي` vs `علی`, `2025/01/05` vs `05-01-2025` |
| **Accuracy** | Do values reflect reality / business invariants? | Negative ages/quantities, `end_date < start_date`, extreme statistical outliers |
| **Integrity** | Do cross-column and cross-table relationships hold? | Orphan foreign keys, `subtotal + tax != total` |

---

## 2. Profiling-First Workflow (Non-Negotiable)

Never clean blind. Always inspect first:

1. **Inspect raw file**: encoding, BOM, delimiter, sheet names, row/column counts.
2. **Column diagnostics**: inferred type, null count & %, distinct count, top values, min/max/mean/median.
3. **Anomaly scan**:
   - Leading/trailing whitespace or internal double spaces
   - Mixed-type columns (e.g., numeric column containing `"N/A"` or `"1,250$"`)
   - Persian/Arabic character (`ي`/`ی`, `ك`/`ک`) and digit (`۰-۹`/`٠-٩`) inconsistencies
   - Potential formula-injection cells (`=`, `+`, `-`, `@`)
   - Exact duplicate count and candidate primary key uniqueness
4. **Lock the cleaning plan**: Decide rules *explicitly* (especially for destructive operations like dropping rows or imputing values) before executing.

---

## 3. Deterministic Cleaning Recipes

Order matters! Apply cleaning transforms in this canonical sequence to maximize match rates and prevent cascading errors:

1. **Normalize Column Names**: Trim whitespace, strip BOM, lowercase, replace spaces/punctuation with `_` (`snake_case`), deduplicate colliding headers (`amount`, `amount_2`).
2. **Normalize Text & Unicode**: Strip invisible control chars, normalize Persian/Arabic chars & digits, trim leading/trailing whitespace, collapse repeated internal whitespace.
3. **Standardize Null Sentinels**: Map `""`, `"null"`, `"NULL"`, `"None"`, `"N/A"`, `"na"`, `"-"`, `"--"` to true `None`/`NULL` *before* type coercion.
4. **Coerce Types**:
   - **Numbers**: Strip currency symbols (`$`, `€`, `£`, `ریال`, `تومان`), thousands separators (`,`, `٬`), whitespace; convert parenthesized negatives `(120.50)` -> `-120.50`.
   - **Dates**: Parse with explicit format priority and emit ISO-8601 (`YYYY-MM-DD`). Log unparseable values rather than silently zeroing them.
   - **Booleans**: Map `{true, yes, y, 1, بله}` -> `True`, `{false, no, n, 0, خیر}` -> `False`.
5. **Handle Missing Values**:
   - **Drop**: Only when a required business key is null or row is completely empty.
   - **Fill (Constant)**: Explicit sentinel (e.g., `"Unknown"`, `0` for optional add-on fee).
   - **Statistical Imputation (`median`, `mean`, `mode`)**: Use `median` over `mean` for skewed numeric distributions; document imputed column and count in the reconciliation report.
6. **Deduplicate**: Run *after* text/date/number normalization so near-identical formatting variants collapse cleanly.
7. **Filter / Select / Reorder Columns**: Apply business filters last and always write to a **new** output path (never overwrite raw source unless explicitly authorized).

---

## 4. Exact vs. Fuzzy Deduplication

### Exact Deduplication
- **Full-row dedup**: Removes identical rows across all columns.
- **Key-based dedup**: Deduplicates on business key(s) (e.g., `["order_id"]` or `["customer_email", "order_date"]`).
- **Keep / Survivorship Policy**: Specify explicitly:
  - `first`: Keep earliest occurrence (default).
  - `last`: Keep most recent update (sort by `updated_at` ascending first!).
  - **Best-record (completeness)**: Prefer the row with fewest nulls when merging duplicates.
- **Audit Requirement**: Always export dropped duplicate rows to an audit file (`--audit-dropped`) when working on production or financial data.

### Fuzzy Deduplication (Near-Duplicates)
Use when typos or naming variants survive normalization (e.g., `"Acme Corp."` vs `"ACME Corporation"`):
1. **Canonicalize**: Lowercase, strip punctuation/legal suffixes (`Inc`, `LLC`, `Co`, `شرکت`), normalize Unicode.
2. **Block (Partition)**: Group by exact prefix, phonetic key, or city/country so you avoid $O(N^2)$ comparisons.
3. **Score**: Compute token-sort ratio / Levenshtein similarity within each block.
4. **Threshold & Human Review**:
   - `>= 0.95`: High-confidence merge candidate.
   - `0.80 – 0.95`: Flag for human review — **never** auto-merge silently.
   - `< 0.80`: Treat as distinct.

---

## 5. Outlier Detection & Handling

| Method | Formula / Rule | Best For |
|---|---|---|
| **IQR (Tukey's Fence)** | `< Q1 - 1.5*IQR` or `> Q3 + 1.5*IQR` | Skewed distributions (prices, salaries, durations) |
| **Z-Score** | `|x - mean| / std > 3.0` | Roughly symmetric / normal distributions |
| **Modified Z-Score (MAD)** | `0.6745 * |x - median| / MAD > 3.5` | Small or heavily contaminated datasets |
| **Domain Bounds** | `age < 0 or age > 120`, `discount > 100%` | Hard business invariants (always check first!) |

**Policy**: **Flag, do not silently delete** statistical outliers unless confirmed as data-entry errors. Add an `is_outlier` boolean column or quarantine suspicious rows into a review file.

---

## 6. Schema Validation Contracts

Define expected structure as an explicit contract before downstream loading:

- **Required Columns**: Must exist after header normalization (fail fast if missing).
- **Data Types**: `string`, `integer`, `float`, `boolean`, `date` (ISO-8601).
- **Nullability**: Primary keys and critical metrics must be `NOT NULL`.
- **Uniqueness**: Primary key / composite key must have 0 duplicates.
- **Domain Constraints**: Allowed enum values (e.g., `status IN ('paid', 'pending', 'refunded')`), numeric min/max bounds, regex patterns (email, phone, national ID).

---

## 7. Mandatory Before/After Reconciliation Checklist

Never declare a cleaning job done without reporting these numbers:

- [ ] **Row Conservation**: `rows_in == rows_out + rows_dropped_empty + rows_dropped_duplicates + rows_dropped_filtered`
- [ ] **Column Accounting**: List any renamed, added, or dropped columns.
- [ ] **Null Delta**: Null count per column before vs. after (confirm no unexpected nulls introduced by failed type coercion!).
- [ ] **Numeric Control Totals**: Sum of key monetary/quantity columns before vs. after (explain any delta via removed duplicates or fixed formatting).
- [ ] **Source Integrity**: Confirm raw input file was NOT modified (unless `--in-place` was explicitly requested).
- [ ] **Audit Trail**: Link to dropped-rows audit file and JSON reconciliation report.
