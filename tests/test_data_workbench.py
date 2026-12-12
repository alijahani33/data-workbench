#!/usr/bin/env python3
"""Self-contained pure-stdlib unittest suite for Data Workbench."""

from __future__ import annotations

import csv
import json
import os
import re
import sqlite3
import subprocess
import sys
import tempfile
import unittest
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
SCRIPTS_DIR = REPO_ROOT / "scripts"
EXAMPLES_DIR = REPO_ROOT / "examples"
SKILL_MD = REPO_ROOT / "SKILL.md"


def run_script(script_name: str, args: list[str], cwd: Path | None = None) -> subprocess.CompletedProcess[str]:
    """Execute a bundled CLI script in a UTF-8 subprocess."""
    env = os.environ.copy()
    env["PYTHONUTF8"] = "1"
    env["PYTHONIOENCODING"] = "utf-8"
    cmd = [sys.executable, str(SCRIPTS_DIR / script_name), *args]
    return subprocess.run(
        cmd,
        cwd=str(cwd or REPO_ROOT),
        env=env,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        check=False,
    )


class TestSkillIntegrity(unittest.TestCase):
    """Verify SKILL.md frontmatter, relative links, scripts, and example JSON configs."""

    def test_skill_frontmatter_and_name(self) -> None:
        self.assertTrue(SKILL_MD.is_file(), "SKILL.md must exist at repository root")
        text = SKILL_MD.read_text(encoding="utf-8")
        match = re.match(r"^---\r?\n(.*?)\r?\n---", text, flags=re.DOTALL)
        self.assertIsNotNone(match, "SKILL.md must start with YAML frontmatter delimited by ---")
        frontmatter = match.group(1)
        self.assertRegex(frontmatter, r"(?m)^name:\s*data-workbench\s*$")
        self.assertRegex(frontmatter, r"(?m)^description:\s*.+$")

    def test_skill_relative_links_exist(self) -> None:
        text = SKILL_MD.read_text(encoding="utf-8")
        links = re.findall(r"\[[^\]]+\]\((\./[^)#]+)\)", text)
        self.assertGreater(len(links), 0, "SKILL.md should contain relative links to resources")
        for rel_path in links:
            target = (REPO_ROOT / rel_path).resolve()
            self.assertTrue(target.exists(), f"Broken relative link in SKILL.md: {rel_path}")

    def test_example_cleaning_config_is_valid_json(self) -> None:
        cfg_path = EXAMPLES_DIR / "cleaning-config.example.json"
        self.assertTrue(cfg_path.is_file(), "examples/cleaning-config.example.json must exist")
        data = json.loads(cfg_path.read_text(encoding="utf-8-sig"))
        self.assertIsInstance(data, dict)
        for key in ("trim", "normalize_columns", "normalize_persian", "sanitize_formulas", "missing", "deduplicate"):
            self.assertIn(key, data)

    def test_all_four_scripts_exist(self) -> None:
        for name in ("profile_data.py", "clean_transform.py", "excel_formatter.py", "db_bridge.py"):
            self.assertTrue((SCRIPTS_DIR / name).is_file(), f"Missing script: scripts/{name}")


class TestProfileData(unittest.TestCase):
    """Tests for scripts/profile_data.py across CSV (UTF-8 BOM + Persian), JSON, XLSX, and SQLite."""

    def test_profile_utf8_bom_csv_with_persian_duplicates_and_formulas(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            csv_path = Path(tmp) / "messy_persian.csv"
            rows = [
                ["Order ID", "Customer Name", "Amount", "Note"],
                ["۱۰۱", "  علي   كريمي ", "$1,250.50", "=CMD|'/C calc'!A0"],
                ["۱۰۱", "  علي   كريمي ", "$1,250.50", "=CMD|'/C calc'!A0"],
                ["١٠٢", "سارا محمدی", "-42.50", "+SUM(1,2)"],
                ["103", "رضا", "N/A", "Normal note"],
            ]
            with open(csv_path, "w", encoding="utf-8-sig", newline="") as f:
                csv.writer(f).writerows(rows)

            res_json = run_script("profile_data.py", [str(csv_path), "--format", "json"])
            self.assertEqual(res_json.returncode, 0, msg=res_json.stderr)
            report = json.loads(res_json.stdout)

            self.assertEqual(report["status"], "ok")
            self.assertEqual(report["file"]["encoding"], "utf-8-sig")
            self.assertTrue(report["file"]["has_bom"])
            self.assertEqual(report["summary"]["row_count"], 4)
            self.assertEqual(report["summary"]["column_count"], 4)
            self.assertEqual(report["summary"]["duplicate_row_count"], 1)
            self.assertGreaterEqual(report["summary"]["total_nulls"], 1)

            pa = report["anomalies"]["persian_arabic_issues"]
            self.assertGreaterEqual(pa["arabic_yeh_kaf_cells"], 2)
            self.assertGreaterEqual(pa["persian_digit_cells"], 2)
            self.assertGreaterEqual(pa["arabic_indic_digit_cells"], 1)

            # Formula risks: 2 copies of =CMD... and 1 +SUM(1,2); -42.50 must NOT be flagged
            formula_risks = report["anomalies"]["formula_injection_risks"]
            self.assertEqual(formula_risks["count"], 3)
            flagged_vals = [item["value"] for item in formula_risks["samples"]]
            self.assertNotIn("-42.50", flagged_vals)

            # Markdown output saved to file
            md_out = Path(tmp) / "profile.md"
            res_md = run_script("profile_data.py", [str(csv_path), "--format", "md", "--output", str(md_out)])
            self.assertEqual(res_md.returncode, 0, msg=res_md.stderr)
            md_text = md_out.read_text(encoding="utf-8")
            self.assertIn("# Data Profile Report:", md_text)
            self.assertIn("Detected Anomalies", md_text)

    def test_profile_json_xlsx_and_sqlite(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tmp_dir = Path(tmp)

            # 1. JSON
            json_path = tmp_dir / "items.json"
            json_records = [
                {"id": 1, "name": "Widget", "price": 19.99},
                {"id": 2, "name": "Gadget", "price": 49.50},
            ]
            json_path.write_text(json.dumps(json_records), encoding="utf-8")
            res_j = run_script("profile_data.py", [str(json_path), "--format", "json"])
            self.assertEqual(res_j.returncode, 0, msg=res_j.stderr)
            rep_j = json.loads(res_j.stdout)
            self.assertEqual(rep_j["file"]["format"], "json")
            self.assertEqual(rep_j["summary"]["row_count"], 2)
            self.assertEqual(rep_j["summary"]["column_count"], 3)

            # 2. XLSX (generated via excel_formatter.py using pure stdlib engine)
            xlsx_path = tmp_dir / "items.xlsx"
            res_fmt = run_script(
                "excel_formatter.py",
                [str(json_path), "--output", str(xlsx_path), "--sheet-name", "Catalog", "--engine", "stdlib"],
            )
            self.assertEqual(res_fmt.returncode, 0, msg=res_fmt.stderr)
            res_x = run_script("profile_data.py", [str(xlsx_path), "--sheet", "Catalog", "--format", "json"])
            self.assertEqual(res_x.returncode, 0, msg=res_x.stderr)
            rep_x = json.loads(res_x.stdout)
            self.assertEqual(rep_x["file"]["format"], "xlsx")
            self.assertEqual(rep_x["file"]["active_sheet_or_table"], "Catalog")
            self.assertEqual(rep_x["summary"]["row_count"], 2)

            # 3. SQLite
            db_path = tmp_dir / "store.db"
            conn = sqlite3.connect(str(db_path))
            try:
                conn.execute("CREATE TABLE products (id INTEGER PRIMARY KEY, sku TEXT, qty INTEGER)")
                conn.executemany(
                    "INSERT INTO products VALUES (?, ?, ?)",
                    [(1, "A-100", 10), (2, "B-200", 25), (3, "C-300", 5)],
                )
                conn.commit()
            finally:
                conn.close()

            res_db = run_script("profile_data.py", [str(db_path), "--sheet", "products", "--format", "json"])
            self.assertEqual(res_db.returncode, 0, msg=res_db.stderr)
            rep_db = json.loads(res_db.stdout)
            self.assertEqual(rep_db["file"]["format"], "sqlite")
            self.assertEqual(rep_db["file"]["active_sheet_or_table"], "products")
            self.assertEqual(rep_db["summary"]["row_count"], 3)


class TestCleanTransform(unittest.TestCase):
    """Tests for scripts/clean_transform.py (guards, CLI flags, and config-driven mode)."""

    def test_non_destructive_guard(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            raw_path = Path(tmp) / "raw.csv"
            original_content = "id,name\n1,Alice\n"
            raw_path.write_text(original_content, encoding="utf-8")

            # Missing --output and --in-place -> must fail with exit code 2
            res_missing = run_script("clean_transform.py", [str(raw_path), "--trim"])
            self.assertEqual(res_missing.returncode, 2)
            self.assertEqual(raw_path.read_text(encoding="utf-8"), original_content)

            # --output pointing to same file without --in-place -> must fail with exit code 2
            res_same = run_script("clean_transform.py", [str(raw_path), "--output", str(raw_path), "--trim"])
            self.assertEqual(res_same.returncode, 2)
            self.assertEqual(raw_path.read_text(encoding="utf-8"), original_content)

    def test_clean_with_cli_flags_and_audit_export(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tmp_dir = Path(tmp)
            in_csv = tmp_dir / "raw_sales.csv"
            out_csv = tmp_dir / "cleaned_sales.csv"
            audit_csv = tmp_dir / "dropped.csv"
            report_json = tmp_dir / "reconcile.json"

            rows = [
                ["Order ID", "Customer Name", "Order Date", "Total Amount", "Note"],
                ["۱۰۱", "  علي   كريمي ", "2026/01/05", "$1,250.50", "=SUM(A1:A2)"],
                ["۱۰۱", "  علي   كريمي ", "2026/01/05", "$1,250.50", "=SUM(A1:A2)"],
                ["١٠٢", "مریم   رضایی", "02/14/2026", "(50.00)", "OK"],
                ["103", "سارا", "Mar 10, 2026", "$300.00", "N/A"],
            ]
            with open(in_csv, "w", encoding="utf-8-sig", newline="") as f:
                csv.writer(f).writerows(rows)

            res = run_script(
                "clean_transform.py",
                [
                    str(in_csv),
                    "--output",
                    str(out_csv),
                    "--trim",
                    "--collapse-spaces",
                    "--normalize-columns",
                    "--normalize-persian",
                    "--date-columns",
                    "auto",
                    "--numeric-columns",
                    "auto",
                    "--sanitize-formulas",
                    "--missing-strategy",
                    "mode",
                    "--deduplicate",
                    "--dedup-keep",
                    "first",
                    "--audit-dropped",
                    str(audit_csv),
                    "--report-output",
                    str(report_json),
                ],
            )
            self.assertEqual(res.returncode, 0, msg=res.stderr)

            report = json.loads(report_json.read_text(encoding="utf-8"))
            self.assertEqual(report["status"], "ok")
            self.assertEqual(report["rows_in"], 4)
            self.assertEqual(report["rows_out"], 3)
            self.assertEqual(report["duplicates_removed"], 1)
            self.assertGreaterEqual(report["formulas_neutralized"], 1)
            self.assertGreaterEqual(report["nulls_fixed"], 1)

            # Verify UTF-8 BOM on output CSV
            raw_out = out_csv.read_bytes()
            self.assertTrue(raw_out.startswith(b"\xef\xbb\xbf"), "Default CSV output must include UTF-8 BOM")

            # Verify cleaned values
            with open(out_csv, "r", encoding="utf-8-sig", newline="") as f:
                cleaned_rows = list(csv.DictReader(f))
            self.assertEqual(len(cleaned_rows), 3)
            self.assertEqual(
                list(cleaned_rows[0].keys()),
                ["order_id", "customer_name", "order_date", "total_amount", "note"],
            )
            self.assertEqual(cleaned_rows[0]["order_id"], "101")
            self.assertEqual(cleaned_rows[0]["customer_name"], "علی کریمی")
            self.assertEqual(cleaned_rows[0]["order_date"], "2026-01-05")
            self.assertEqual(cleaned_rows[0]["total_amount"], "1250.5")
            self.assertEqual(cleaned_rows[0]["note"], "'=SUM(A1:A2)")

            self.assertEqual(cleaned_rows[1]["order_id"], "102")
            self.assertEqual(cleaned_rows[1]["order_date"], "2026-02-14")
            self.assertAlmostEqual(float(cleaned_rows[1]["total_amount"]), -50.0)

            self.assertEqual(cleaned_rows[2]["order_date"], "2026-03-10")
            self.assertNotEqual(cleaned_rows[2]["note"], "")

            # Verify dropped duplicate audit export
            with open(audit_csv, "r", encoding="utf-8-sig", newline="") as f:
                dropped_rows = list(csv.DictReader(f))
            self.assertEqual(len(dropped_rows), 1)
            self.assertIn("_drop_reason", dropped_rows[0])
            self.assertIn("duplicate", dropped_rows[0]["_drop_reason"].lower())

    def test_clean_with_example_config_json(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tmp_dir = Path(tmp)
            in_csv = tmp_dir / "config_input.csv"
            out_json = tmp_dir / "config_output.json"

            rows = [
                ["Cust Name", "Order Date", "Total USD", "Amount", "Formula"],
                ["  علي   كريمي ", "2026/05/01", "$100.00", "10", "=1+1"],
                ["  علي   كريمي ", "2026/05/01", "$100.00", "10", "=1+1"],
                ["سارا", "2026/05/02", "$200.00", "30", "safe"],
                ["رضا", "2026/05/03", "$300.00", "N/A", "safe"],
            ]
            with open(in_csv, "w", encoding="utf-8-sig", newline="") as f:
                csv.writer(f).writerows(rows)

            res = run_script(
                "clean_transform.py",
                [
                    str(in_csv),
                    "--config",
                    str(EXAMPLES_DIR / "cleaning-config.example.json"),
                    "--output",
                    str(out_json),
                ],
            )
            self.assertEqual(res.returncode, 0, msg=res.stderr)
            report = json.loads(res.stdout)
            self.assertEqual(report["rows_in"], 4)
            self.assertEqual(report["rows_out"], 3)
            self.assertEqual(report["duplicates_removed"], 1)

            records = json.loads(out_json.read_text(encoding="utf-8"))
            self.assertEqual(len(records), 3)
            # Renamed via cleaning-config.example.json: cust_name -> customer_name, total_usd -> total_amount
            self.assertIn("customer_name", records[0])
            self.assertIn("total_amount", records[0])
            self.assertEqual(records[0]["customer_name"], "علی کریمی")
            self.assertEqual(records[0]["formula"], "'=1+1")
            # Missing amount filled with median of [10, 10, 30] or [10, 30] -> numeric value present
            self.assertIsInstance(records[2]["amount"], (int, float))


class TestExcelFormatter(unittest.TestCase):
    """Tests for scripts/excel_formatter.py (RTL, summary sheet, formula safety, OOXML structure)."""

    def test_rtl_summary_safe_formulas_and_ooxml_structure(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tmp_dir = Path(tmp)
            in_csv = tmp_dir / "sales.csv"
            out_xlsx = tmp_dir / "persian_report.xlsx"

            rows = [
                ["order_id", "customer_name", "order_date", "total_amount", "margin_pct", "note"],
                ["101", "علی کریمی", "2026-01-15", "1250.5", "0.25", "=HYPERLINK(\"http://evil\")"],
                ["102", "سارا محمدی", "2026-01-16", "840.0", "0.18", "@cmd"],
                ["103", "رضا احمدی", "2026-01-17", "-15.5", "0.10", "سفارش عادی"],
            ]
            with open(in_csv, "w", encoding="utf-8-sig", newline="") as f:
                csv.writer(f).writerows(rows)

            res = run_script(
                "excel_formatter.py",
                [
                    str(in_csv),
                    "--output",
                    str(out_xlsx),
                    "--sheet-name",
                    "Sales",
                    "--rtl",
                    "--summary",
                    "--safe-formulas",
                    "--currency-columns",
                    "total_amount",
                    "--percent-columns",
                    "margin_pct",
                    "--date-columns",
                    "order_date",
                    "--engine",
                    "stdlib",
                ],
            )
            self.assertEqual(res.returncode, 0, msg=res.stderr)
            meta = json.loads(res.stdout)
            self.assertEqual(meta["status"], "ok")
            self.assertEqual(meta["formulas_neutralized"], 2)
            self.assertEqual(meta["sheets"][0]["name"], "Summary")
            self.assertEqual(meta["sheets"][1]["name"], "Sales")

            # Inspect OOXML archive directly
            self.assertTrue(zipfile.is_zipfile(out_xlsx))
            with zipfile.ZipFile(out_xlsx, "r") as zf:
                names = set(zf.namelist())
                for required in (
                    "[Content_Types].xml",
                    "_rels/.rels",
                    "xl/workbook.xml",
                    "xl/_rels/workbook.xml.rels",
                    "xl/styles.xml",
                    "xl/sharedStrings.xml",
                    "xl/worksheets/sheet1.xml",
                    "xl/worksheets/sheet2.xml",
                ):
                    self.assertIn(required, names, f"Missing OOXML part: {required}")

                # Verify workbook sheets order
                wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
                sheet_names = [
                    elem.attrib.get("name")
                    for elem in wb_root.iter()
                    if elem.tag.endswith("}sheet") or elem.tag == "sheet"
                ]
                self.assertEqual(sheet_names, ["Summary", "Sales"])

                # Verify styles.xml is well-formed and contains custom formats + cellXfs
                styles_root = ET.fromstring(zf.read("xl/styles.xml"))
                num_fmts = [e for e in styles_root.iter() if e.tag.endswith("}numFmt") or e.tag == "numFmt"]
                cell_xfs = [e for e in styles_root.iter() if e.tag.endswith("}xf") or e.tag == "xf"]
                self.assertGreaterEqual(len(num_fmts), 3)
                self.assertGreaterEqual(len(cell_xfs), 14)

                # Verify RTL, frozen pane, and autoFilter on worksheet
                ws2_xml = zf.read("xl/worksheets/sheet2.xml").decode("utf-8")
                self.assertIn('rightToLeft="1"', ws2_xml)
                self.assertIn('state="frozen"', ws2_xml)
                self.assertIn("<autoFilter ", ws2_xml)

                # Verify formulas were neutralized in sharedStrings.xml
                ss_xml = zf.read("xl/sharedStrings.xml").decode("utf-8")
                self.assertIn("'=HYPERLINK(", ss_xml)
                self.assertIn("'@cmd", ss_xml)
                self.assertIn("علی کریمی", ss_xml)


class TestDbBridge(unittest.TestCase):
    """Tests for scripts/db_bridge.py (import, inspect, read-only query, export, ddl, validate)."""

    def test_import_inspect_query_export_ddl_and_validate(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tmp_dir = Path(tmp)
            csv_path = tmp_dir / "orders.csv"
            db_path = tmp_dir / "warehouse.db"

            rows = [
                ["Order ID", "Customer ID", "Order Date", "Amount"],
                ["1", "10", "2026-01-01", "100.5"],
                ["2", "20", "2026-01-02", "250.0"],
                ["3", "10", "2026-01-03", "75.25"],
            ]
            with open(csv_path, "w", encoding="utf-8-sig", newline="") as f:
                csv.writer(f).writerows(rows)

            # 1. Import (replace + PK + indexes + normalize columns)
            res_imp = run_script(
                "db_bridge.py",
                [
                    "import",
                    str(csv_path),
                    "--db",
                    str(db_path),
                    "--table",
                    "orders",
                    "--mode",
                    "replace",
                    "--pk",
                    "order_id",
                    "--index",
                    "customer_id,order_date",
                    "--normalize-columns",
                ],
            )
            self.assertEqual(res_imp.returncode, 0, msg=res_imp.stderr)
            imp_report = json.loads(res_imp.stdout)
            self.assertEqual(imp_report["rows_imported"], 3)
            self.assertEqual(imp_report["rows_total_in_table"], 3)
            self.assertEqual(imp_report["primary_key"], ["order_id"])
            self.assertEqual(len(imp_report["indexes"]), 2)

            # 2. Inspect (JSON & Markdown)
            res_insp = run_script("db_bridge.py", ["inspect", str(db_path), "--format", "json", "--sample", "2"])
            self.assertEqual(res_insp.returncode, 0, msg=res_insp.stderr)
            insp_report = json.loads(res_insp.stdout)
            self.assertEqual(insp_report["table_count"], 1)
            self.assertEqual(insp_report["tables"][0]["name"], "orders")
            self.assertEqual(insp_report["tables"][0]["row_count"], 3)

            res_insp_md = run_script("db_bridge.py", ["inspect", str(db_path), "--format", "md"])
            self.assertEqual(res_insp_md.returncode, 0, msg=res_insp_md.stderr)
            self.assertIn("# SQLite Database Inspection:", res_insp_md.stdout)

            # 3. Read-only query rejects DELETE and DROP
            res_del = run_script("db_bridge.py", ["query", str(db_path), "--sql", "DELETE FROM orders"])
            self.assertNotEqual(res_del.returncode, 0)
            res_drop = run_script("db_bridge.py", ["query", str(db_path), "--sql", "DROP TABLE orders"])
            self.assertNotEqual(res_drop.returncode, 0)

            # 4. Read-only SELECT exported to CSV and XLSX
            q_sql = "SELECT customer_id, SUM(amount) AS total_amount FROM orders GROUP BY customer_id ORDER BY customer_id"
            out_csv = tmp_dir / "totals.csv"
            out_xlsx = tmp_dir / "totals.xlsx"

            res_q_csv = run_script(
                "db_bridge.py",
                ["query", str(db_path), "--sql", q_sql, "--format", "csv", "--output", str(out_csv)],
            )
            self.assertEqual(res_q_csv.returncode, 0, msg=res_q_csv.stderr)
            with open(out_csv, "r", encoding="utf-8-sig", newline="") as f:
                q_rows = list(csv.DictReader(f))
            self.assertEqual(len(q_rows), 2)
            self.assertEqual(q_rows[0]["customer_id"], "10")
            self.assertAlmostEqual(float(q_rows[0]["total_amount"]), 175.75)

            res_q_xlsx = run_script(
                "db_bridge.py",
                ["query", str(db_path), "--sql", q_sql, "--format", "xlsx", "--output", str(out_xlsx)],
            )
            self.assertEqual(res_q_xlsx.returncode, 0, msg=res_q_xlsx.stderr)
            self.assertTrue(zipfile.is_zipfile(out_xlsx))

            # 5. DDL generation for sqlite, postgres, mysql
            for dialect, expected_tokens in (
                ("sqlite", ['CREATE TABLE "orders"', "INTEGER", "REAL", "PRIMARY KEY"]),
                ("postgres", ['CREATE TABLE "orders"', "BIGINT", "DOUBLE PRECISION", "DATE", "NOT NULL"]),
                ("mysql", ["CREATE TABLE `orders`", "BIGINT", "DOUBLE", "DATE", "NOT NULL"]),
            ):
                res_ddl = run_script(
                    "db_bridge.py",
                    [
                        "ddl",
                        str(csv_path),
                        "--table",
                        "orders",
                        "--dialect",
                        dialect,
                        "--pk",
                        "order_id",
                        "--not-null",
                        "order_id,order_date",
                        "--normalize-columns",
                    ],
                )
                self.assertEqual(res_ddl.returncode, 0, msg=res_ddl.stderr)
                for token in expected_tokens:
                    self.assertIn(token, res_ddl.stdout, f"Missing '{token}' in {dialect} DDL")

            # 6. Validate exit 0 (clean DB)
            res_val_ok = run_script(
                "db_bridge.py",
                [
                    "validate",
                    str(db_path),
                    "--table",
                    "orders",
                    "--pk",
                    "order_id",
                    "--not-null",
                    "order_id,order_date",
                    "--format",
                    "json",
                ],
            )
            self.assertEqual(res_val_ok.returncode, 0, msg=res_val_ok.stderr)
            val_ok = json.loads(res_val_ok.stdout)
            self.assertEqual(val_ok["violation_count"], 0)

            # 7. Validate exit 1 (corrupted constraints: duplicate PK + NULL in required column)
            bad_db = tmp_dir / "bad.db"
            conn = sqlite3.connect(str(bad_db))
            try:
                conn.execute("CREATE TABLE bad_orders (order_id INTEGER, order_date TEXT)")
                conn.executemany(
                    "INSERT INTO bad_orders VALUES (?, ?)",
                    [(1, "2026-01-01"), (1, "2026-01-02"), (2, None)],
                )
                conn.commit()
            finally:
                conn.close()

            res_val_fail = run_script(
                "db_bridge.py",
                [
                    "validate",
                    str(bad_db),
                    "--table",
                    "bad_orders",
                    "--pk",
                    "order_id",
                    "--not-null",
                    "order_id,order_date",
                    "--format",
                    "json",
                ],
            )
            self.assertEqual(res_val_fail.returncode, 1)
            val_fail = json.loads(res_val_fail.stdout)
            self.assertGreaterEqual(val_fail["violation_count"], 2)


if __name__ == "__main__":
    unittest.main()
