# Database & SQL Patterns

Practical guide for normalizing flat files into relational tables, mapping types across SQL dialects, running safe ETL loads, deduplicating with SQL, and exporting clean analytical results.

## Table of Contents
- [1. Normalization Pragmatics (1NF – 3NF)](#1-normalization-pragmatics-1nf--3nf)
- [2. Cross-Dialect Type Mapping](#2-cross-dialect-type-mapping)
- [3. Safe ETL Pattern: Stage -> Validate -> Upsert](#3-safe-etl-pattern-stage---validate---upsert)
- [4. Indexing Essentials](#4-indexing-essentials)
- [5. SQL Deduplication & Analytical Idioms](#5-sql-deduplication--analytical-idioms)
- [6. SQLite (OLTP) vs. DuckDB (OLAP)](#6-sqlite-oltp-vs-duckdb-olap)
- [7. Read-Only Safety & Clean Analytical Exports](#7-read-only-safety--clean-analytical-exports)

---

## 1. Normalization Pragmatics (1NF – 3NF)

Flat CSV/Excel exports are usually denormalized (repeated customer/product attributes on every transaction row).

| Normal Form | Rule | Practical Action on Flat Files |
|---|---|---|
| **1NF (Atomic)** | One value per cell; no repeating column groups (`tag1, tag2, tag3` or `"a,b,c"`) | Split multi-value cells into a child bridge table (`item_tags(item_id, tag)`) |
| **2NF (Full Key Dep.)** | Non-key columns depend on the *entire* primary key | Separate line-item attributes (`quantity`, `unit_price`) from order-level attributes (`order_date`, `customer_id`) |
| **3NF (No Transitive Dep.)** | Non-key columns depend only on the key, not another non-key column | Extract lookup/dimension tables (`customers`, `products`, `categories`) referenced via foreign keys |

**When to Stop**: Aim for **3NF** for transactional/master tables; use **denormalized views** (`CREATE VIEW`) or star-schema fact/dimension tables for BI and Excel reporting.

---

## 2. Cross-Dialect Type Mapping

| Logical Type | SQLite | PostgreSQL | MySQL 8+ | Notes |
|---|---|---|---|---|
| **Integer / ID** | `INTEGER` | `BIGINT` (or `INTEGER`) | `BIGINT` (or `INT`) | Use `BIGINT` for external IDs / large counts |
| **Decimal / Money** | `REAL` (or `INTEGER` cents / `TEXT`) | `NUMERIC(18, 2)` | `DECIMAL(18, 2)` | Never use `FLOAT`/`REAL` for exact financial math in Postgres/MySQL |
| **Float / Metric** | `REAL` | `DOUBLE PRECISION` | `DOUBLE` | Appropriate for scientific/statistical measures |
| **Short String** | `TEXT` | `VARCHAR(255)` or `TEXT` | `VARCHAR(255)` | Postgres treats `TEXT` and `VARCHAR` identically in performance |
| **Long Text** | `TEXT` | `TEXT` | `TEXT` | Use UTF-8 (`utf8mb4` in MySQL) for Persian/Arabic/Emoji |
| **Boolean** | `INTEGER` (`0`/`1`) | `BOOLEAN` | `TINYINT(1)` | Normalize strings before load |
| **Date** | `TEXT` (`YYYY-MM-DD`) | `DATE` | `DATE` | ISO-8601 strings sort lexicographically in SQLite |
| **Timestamp** | `TEXT` (ISO-8601 UTC) | `TIMESTAMPTZ` | `DATETIME` | Always standardize timezone before load |

---

## 3. Safe ETL Pattern: Stage -> Validate -> Upsert

Never load raw untrusted files directly into production tables. Follow the 3-step staging pattern:

```sql
-- 1. STAGE: Load raw cleaned rows into a staging table
CREATE TEMP TABLE stg_orders (
    order_id TEXT,
    customer_id TEXT,
    order_date TEXT,
    amount REAL
);

-- 2. VALIDATE: Fail or quarantine before touching target
-- Check null keys
SELECT COUNT(*) AS null_keys FROM stg_orders WHERE order_id IS NULL;
-- Check duplicate keys in batch
SELECT order_id, COUNT(*) AS cnt FROM stg_orders GROUP BY order_id HAVING COUNT(*) > 1;
-- Check orphan foreign keys
SELECT COUNT(*) AS orphans
FROM stg_orders s
LEFT JOIN customers c ON s.customer_id = c.customer_id
WHERE c.customer_id IS NULL;

-- 3. UPSERT: Atomic transaction into target table (SQLite / PostgreSQL syntax)
BEGIN TRANSACTION;

INSERT INTO orders (order_id, customer_id, order_date, amount)
SELECT order_id, customer_id, order_date, amount
FROM stg_orders
WHERE order_id IS NOT NULL
ON CONFLICT(order_id) DO UPDATE SET
    customer_id = excluded.customer_id,
    order_date  = excluded.order_date,
    amount      = excluded.amount;

COMMIT;
```

**SQLite Foreign Key Reminder**: SQLite disables FK enforcement by default per connection! Always execute `PRAGMA foreign_keys = ON;` before loading or validating relational integrity.

---

## 4. Indexing Essentials

- **Always Index**: Primary keys (automatic), foreign key columns (not automatic in SQLite/Postgres!), and columns frequently used in `WHERE`, `JOIN ON`, `GROUP BY`, or `ORDER BY`.
- **Composite Index Order**: Put equality filters (`=`) first, range filters (`>`, `<`, `BETWEEN`) second (e.g., `CREATE INDEX idx_orders_cust_date ON orders(customer_id, order_date);`).
- **Bulk Load Performance**: Drop secondary indexes before loading >100k rows, bulk insert inside a single `BEGIN ... COMMIT` transaction, then recreate indexes.

---

## 5. SQL Deduplication & Analytical Idioms

### Keep Latest Record per Business Key (`ROW_NUMBER()`)
```sql
WITH ranked AS (
    SELECT
        *,
        ROW_NUMBER() OVER (
            PARTITION BY customer_id, order_date
            ORDER BY updated_at DESC, rowid DESC
        ) AS rn
    FROM raw_orders
)
SELECT * FROM ranked WHERE rn = 1;
```

### Find Duplicate Keys for Audit
```sql
SELECT order_id, COUNT(*) AS dup_count
FROM raw_orders
GROUP BY order_id
HAVING COUNT(*) > 1
ORDER BY dup_count DESC;
```

### Safe Division & Null-Safe Aggregation
```sql
SELECT
    region,
    COUNT(*) AS orders,
    ROUND(SUM(COALESCE(revenue, 0)), 2) AS total_revenue,
    ROUND(
        100.0 * SUM(COALESCE(profit, 0)) / NULLIF(SUM(COALESCE(revenue, 0)), 0),
        2
    ) AS margin_pct
FROM orders
GROUP BY region
ORDER BY total_revenue DESC;
```

---

## 6. SQLite (OLTP) vs. DuckDB (OLAP)

Choose the right local engine for the workload:

| Capability | SQLite (`sqlite3`, stdlib) | DuckDB (`duckdb`, optional) |
|---|---|---|
| **Best For** | Transactional storage, primary/foreign key enforcement, upserts, zero-dependency portability | Fast analytical aggregations over large CSV/Parquet/JSON files (>100 MB) |
| **Multi-File Schema Drift** | Manual Python alignment before import | `read_csv('data/*.csv', union_by_name=true)` |
| **Instant Profiling** | Custom SQL / `profile_data.py` | `SUMMARIZE SELECT * FROM 'file.csv';` and `sniff_csv('file.csv')` |
| **Interop** | Native `.db`/`.sqlite` files | Attach SQLite directly (`ATTACH 'app.db' AS sq (TYPE SQLITE, READ_ONLY);`) |
| **Agent Safety** | Open URI `file:db.sqlite?mode=ro` | Query immutable files or read-only attached views |

---

## 7. Read-Only Safety & Clean Analytical Exports

1. **Read-Only by Default**: Analytical queries should run in read-only mode (`sqlite3` URI `?mode=ro` or rejecting DDL/DML keywords `DROP`, `DELETE`, `UPDATE`, `INSERT`, `ALTER`, `ATTACH`) unless writes are explicitly requested.
2. **Deterministic Ordering**: Always include an explicit `ORDER BY` (with a tie-breaker) on exported queries so diffs and reports are reproducible.
3. **Explicit Column Lists**: Avoid `SELECT *` in production exports; alias columns cleanly for downstream CSV/Excel reports.
4. **Export Pipeline**: Run aggregations in SQLite -> export to CSV/JSON or directly into `excel_formatter.py` for styled multi-sheet executive reports.
