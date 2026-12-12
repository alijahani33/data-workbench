#!/usr/bin/env python3
"""profile_data.py - Comprehensive data profiler for CSV, TSV, XLSX, JSON/JSONL, and SQLite.

Zero required external dependencies (pure Python 3 stdlib with optional openpyxl acceleration).
Outputs structured JSON or Markdown profiling reports including encoding/BOM/delimiter detection,
schema & type inference, null rates, distinct counts, duplicate rows, numeric stats & IQR outliers,
whitespace/mixed-type anomalies, Persian/Arabic Unicode & digit inconsistencies, and formula-injection risks.
"""

from __future__ import annotations

import argparse
import csv
import io
import json
import math
import os
import re
import sqlite3
import statistics
import sys
import xml.etree.ElementTree as ET
import zipfile
from collections import Counter
from datetime import datetime, timedelta
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

# Ensure UTF-8 output on Windows PowerShell
for _stream_name in ("stdout", "stderr"):
    _stream = getattr(sys, _stream_name, None)
    if _stream is not None and hasattr(_stream, "reconfigure"):
        try:
            _stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass

NULL_TOKENS = {"", "null", "none", "nan", "na", "n/a", "nil", "#n/a", "nat", "-"}
BOOL_TRUE = {"true", "yes", "y", "1", "on"}
BOOL_FALSE = {"false", "no", "n", "0", "off"}

RE_INT = re.compile(r"^[+-]?\d+$")
RE_FLOAT = re.compile(r"^[+-]?(?:\d+\.\d*|\.\d+|\d+)(?:[eE][+-]?\d+)?$")
RE_CURRENCY = re.compile(
    r"^[+-]?\s*(?:[$€£¥₹﷼]|USD|EUR|GBP|IRR|IRT)?\s*[+-]?\d{1,3}(?:,\d{3})*(?:\.\d+)?\s*(?:[$€£¥₹﷼%]|USD|EUR|GBP|IRR|IRT|تومان|ریال)?$",
    re.IGNORECASE,
)
RE_NUMBER_WITH_COMMAS = re.compile(r"^[+-]?\d{1,3}(?:,\d{3})+(?:\.\d+)?$")
RE_DATE_PATTERNS = [
    re.compile(r"^\d{4}[-/]\d{1,2}[-/]\d{1,2}(?:[T\s]\d{1,2}:\d{2}(?::\d{2})?(?:\.\d+)?(?:Z|[+-]\d{2}:?\d{2})?)?$"),
    re.compile(r"^\d{1,2}[-/]\d{1,2}[-/]\d{2,4}$"),
    re.compile(r"^(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\s+\d{1,2},?\s+\d{4}$", re.IGNORECASE),
    re.compile(r"^\d{1,2}\s+(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\s+\d{4}$", re.IGNORECASE),
]

RE_ARABIC_YEH_KAF = re.compile(r"[\u064A\u0643\u0649]")  # ي ك ى
RE_PERSIAN_DIGITS = re.compile(r"[\u06F0-\u06F9]")  # ۰-۹
RE_ARABIC_DIGITS = re.compile(r"[\u0660-\u0669]")  # ٠-٩
RE_ZWNJ = re.compile(r"\u200c")  # Zero-width non-joiner
RE_PERSIAN_TEXT = re.compile(r"[\u0600-\u06FF]")
RE_MULTI_SPACE = re.compile(r"[ \t]{2,}")
RE_SNAKE_CASE = re.compile(r"^[a-z][a-z0-9_]*$")
RE_CELL_REF = re.compile(r"^([A-Za-z]+)(\d+)$")

FORMULA_TRIGGERS = ("=", "+", "-", "@", "\t", "\r")


def emit_error(message: str, code: int = 1) -> None:
    err = {"status": "error", "error": message}
    sys.stderr.write(json.dumps(err, ensure_ascii=False) + "\n")
    sys.exit(code)


def is_null_value(val: Any) -> bool:
    if val is None:
        return True
    if isinstance(val, float) and math.isnan(val):
        return True
    if isinstance(val, str):
        return val.strip().lower() in NULL_TOKENS
    return False


def is_formula_injection_risk(val: Any) -> bool:
    if not isinstance(val, str):
        return False
    if not val:
        return False
    stripped = val.lstrip(" ")
    if not stripped:
        return False
    first = stripped[0]
    if first not in FORMULA_TRIGGERS:
        return False
    # Allow plain signed numbers like -42, -12.50, +3.14, -$1,200.00
    if first in ("+", "-"):
        cleaned = stripped.replace(",", "").replace("$", "").replace("€", "").replace("£", "").replace("%", "").strip()
        if RE_FLOAT.match(cleaned) or RE_INT.match(cleaned):
            return False
    return True


def detect_encoding_and_bom(raw_bytes: bytes) -> Tuple[str, bool]:
    if raw_bytes.startswith(b"\xef\xbb\xbf"):
        return "utf-8-sig", True
    if raw_bytes.startswith(b"\xff\xfe"):
        return "utf-16-le", True
    if raw_bytes.startswith(b"\xfe\xff"):
        return "utf-16-be", True

    for enc in ("utf-8", "cp1256", "cp1252", "latin-1"):
        try:
            raw_bytes.decode(enc)
            return enc, False
        except UnicodeDecodeError:
            continue
    return "latin-1", False


def detect_delimiter(sample_text: str, ext: str) -> str:
    if ext == ".tsv":
        return "\t"
    lines = [ln for ln in sample_text.splitlines() if ln.strip()][:20]
    if not lines:
        return ","
    sample = "\n".join(lines)
    try:
        dialect = csv.Sniffer().sniff(sample, delimiters=",;\t|")
        return dialect.delimiter
    except csv.Error:
        counts = {d: sum(ln.count(d) for ln in lines) for d in (",", ";", "\t", "|")}
        best = max(counts.items(), key=lambda kv: kv[1])
        return best[0] if best[1] > 0 else ","


def col_letters_to_index(letters: str) -> int:
    idx = 0
    for ch in letters.upper():
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx - 1


def read_xlsx_stdlib(path: Path, sheet_name: Optional[str] = None, max_rows: int = 0) -> Tuple[List[str], str, List[str], List[List[Any]]]:
    """Pure-stdlib OOXML (.xlsx) reader handling sharedStrings, inlineStr, sparse cells, and sheet mapping."""
    with zipfile.ZipFile(path, "r") as zf:
        names = set(zf.namelist())
        if "xl/workbook.xml" not in names:
            raise ValueError("Invalid .xlsx file: missing xl/workbook.xml")

        # Parse shared strings
        shared_strings: List[str] = []
        if "xl/sharedStrings.xml" in names:
            ss_root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
            for si in ss_root.iter():
                if si.tag.endswith("}si") or si.tag == "si":
                    parts: List[str] = []
                    for elem in si.iter():
                        if elem.tag.endswith("}t") or elem.tag == "t":
                            if elem.text:
                                parts.append(elem.text)
                    shared_strings.append("".join(parts))

        # Parse workbook relationships
        rel_map: Dict[str, str] = {}
        if "xl/_rels/workbook.xml.rels" in names:
            rel_root = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
            for rel in rel_root:
                r_id = rel.attrib.get("Id", "")
                target = rel.attrib.get("Target", "")
                if r_id and target:
                    if not target.startswith("xl/"):
                        target = "xl/" + target.lstrip("/")
                    rel_map[r_id] = target

        # Parse sheets list
        wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
        sheets: List[Tuple[str, str]] = []
        for elem in wb_root.iter():
            if elem.tag.endswith("}sheet") or elem.tag == "sheet":
                s_name = elem.attrib.get("name", "Sheet1")
                r_id = None
                for k, v in elem.attrib.items():
                    if k.endswith("}id") or k == "r:id":
                        r_id = v
                        break
                target = rel_map.get(r_id or "", f"xl/worksheets/sheet{len(sheets) + 1}.xml")
                sheets.append((s_name, target))

        if not sheets:
            raise ValueError("No worksheets found in .xlsx file")

        sheet_names = [s[0] for s in sheets]
        if sheet_name is not None:
            matched = [s for s in sheets if s[0] == sheet_name]
            if not matched:
                raise ValueError(f"Sheet '{sheet_name}' not found. Available sheets: {sheet_names}")
            active_name, target_path = matched[0]
        else:
            active_name, target_path = sheets[0]

        if target_path not in names:
            raise ValueError(f"Worksheet XML '{target_path}' missing in archive")

        # Parse worksheet rows
        ws_root = ET.fromstring(zf.read(target_path))
        raw_rows: List[List[Any]] = []
        max_col = 0

        for row_elem in ws_root.iter():
            if not (row_elem.tag.endswith("}row") or row_elem.tag == "row"):
                continue
            row_dict: Dict[int, Any] = {}
            seq_col = 0
            for c_elem in row_elem:
                if not (c_elem.tag.endswith("}c") or c_elem.tag == "c"):
                    continue
                ref = c_elem.attrib.get("r", "")
                m = RE_CELL_REF.match(ref)
                if m:
                    col_idx = col_letters_to_index(m.group(1))
                else:
                    col_idx = seq_col
                seq_col = col_idx + 1
                max_col = max(max_col, col_idx + 1)

                cell_type = c_elem.attrib.get("t", "")
                val: Any = None
                if cell_type == "inlineStr":
                    parts = []
                    for t_elem in c_elem.iter():
                        if t_elem.tag.endswith("}t") or t_elem.tag == "t":
                            if t_elem.text:
                                parts.append(t_elem.text)
                    val = "".join(parts)
                else:
                    v_text: Optional[str] = None
                    for child in c_elem:
                        if child.tag.endswith("}v") or child.tag == "v":
                            v_text = child.text
                            break
                    if v_text is not None:
                        if cell_type == "s":
                            idx = int(v_text)
                            val = shared_strings[idx] if 0 <= idx < len(shared_strings) else ""
                        elif cell_type == "b":
                            val = v_text == "1"
                        elif cell_type in ("str", "e"):
                            val = v_text
                        else:
                            # Numeric
                            try:
                                fval = float(v_text)
                                val = int(fval) if fval.is_integer() and "." not in v_text and "e" not in v_text.lower() else fval
                            except ValueError:
                                val = v_text
                row_dict[col_idx] = val

            if row_dict:
                row_list = [row_dict.get(i, None) for i in range(max_col)]
                raw_rows.append(row_list)
                if max_rows > 0 and len(raw_rows) >= max_rows + 1:
                    break

        if not raw_rows:
            return sheet_names, active_name, [], []

        # Normalize row lengths
        width = max(len(r) for r in raw_rows)
        headers = [("" if h is None else str(h)) for h in (raw_rows[0] + [None] * (width - len(raw_rows[0])))]
        data_rows = [r + [None] * (width - len(r)) for r in raw_rows[1:]]
        return sheet_names, active_name, headers, data_rows


def read_xlsx(path: Path, sheet_name: Optional[str] = None, max_rows: int = 0) -> Tuple[List[str], str, List[str], List[List[Any]]]:
    try:
        import openpyxl  # type: ignore

        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        sheet_names = list(wb.sheetnames)
        if not sheet_names:
            wb.close()
            raise ValueError("No worksheets found in .xlsx file")
        active_name = sheet_name if sheet_name is not None else sheet_names[0]
        if active_name not in sheet_names:
            wb.close()
            raise ValueError(f"Sheet '{active_name}' not found. Available sheets: {sheet_names}")
        ws = wb[active_name]
        rows: List[List[Any]] = []
        for idx, row in enumerate(ws.iter_rows(values_only=True)):
            rows.append(list(row))
            if max_rows > 0 and idx >= max_rows:
                break
        wb.close()
        if not rows:
            return sheet_names, active_name, [], []
        width = max(len(r) for r in rows)
        headers = [("" if h is None else str(h)) for h in (rows[0] + [None] * (width - len(rows[0])))]
        data_rows = [r + [None] * (width - len(r)) for r in rows[1:]]
        return sheet_names, active_name, headers, data_rows
    except ImportError:
        return read_xlsx_stdlib(path, sheet_name=sheet_name, max_rows=max_rows)


def load_dataset(
    path: Path,
    sheet: Optional[str] = None,
    encoding_override: Optional[str] = None,
    delimiter_override: Optional[str] = None,
    max_rows: int = 0,
) -> Dict[str, Any]:
    if not path.exists():
        raise FileNotFoundError(f"Input file not found: {path}")

    ext = path.suffix.lower()
    size_bytes = path.stat().st_size
    meta: Dict[str, Any] = {
        "path": str(path),
        "format": ext.lstrip(".") or "unknown",
        "size_bytes": size_bytes,
        "encoding": None,
        "has_bom": False,
        "delimiter": None,
        "sheets_or_tables": [],
        "active_sheet_or_table": None,
    }

    if ext in (".csv", ".tsv", ".txt"):
        raw = path.read_bytes()
        detected_enc, has_bom = detect_encoding_and_bom(raw)
        enc = encoding_override or detected_enc
        text = raw.decode(enc, errors="replace")
        delim = delimiter_override or detect_delimiter(text[:8192], ext)
        meta["encoding"] = enc
        meta["has_bom"] = has_bom
        meta["delimiter"] = delim
        meta["format"] = "tsv" if delim == "\t" else "csv"

        reader = csv.reader(io.StringIO(text), delimiter=delim)
        rows_all = []
        for idx, row in enumerate(reader):
            if not row and idx == 0:
                continue
            rows_all.append(row)
            if max_rows > 0 and len(rows_all) >= max_rows + 1:
                break
        if not rows_all:
            return {"meta": meta, "headers": [], "rows": []}
        headers = [str(h) for h in rows_all[0]]
        width = len(headers)
        data_rows: List[List[Any]] = []
        for r in rows_all[1:]:
            if len(r) < width:
                r = r + [None] * (width - len(r))
            elif len(r) > width:
                r = r[:width]
            data_rows.append(r)
        return {"meta": meta, "headers": headers, "rows": data_rows}

    if ext == ".xlsx":
        sheet_names, active_name, headers, data_rows = read_xlsx(path, sheet_name=sheet, max_rows=max_rows)
        meta["format"] = "xlsx"
        meta["sheets_or_tables"] = sheet_names
        meta["active_sheet_or_table"] = active_name
        return {"meta": meta, "headers": headers, "rows": data_rows}

    if ext in (".json", ".jsonl", ".ndjson"):
        raw = path.read_bytes()
        detected_enc, has_bom = detect_encoding_and_bom(raw)
        enc = encoding_override or detected_enc
        text = raw.decode(enc, errors="replace").strip()
        meta["encoding"] = enc
        meta["has_bom"] = has_bom

        records: List[Dict[str, Any]] = []
        if ext in (".jsonl", ".ndjson") or (text and not text.startswith("[") and "\n" in text):
            meta["format"] = "jsonl"
            for line in text.splitlines():
                line = line.strip()
                if not line:
                    continue
                obj = json.loads(line)
                if isinstance(obj, dict):
                    records.append(obj)
                else:
                    records.append({"value": obj})
                if max_rows > 0 and len(records) >= max_rows:
                    break
        else:
            meta["format"] = "json"
            parsed = json.loads(text) if text else []
            if isinstance(parsed, dict):
                # Check if a single top-level key holds a list of dicts
                list_keys = [k for k, v in parsed.items() if isinstance(v, list)]
                if len(list_keys) == 1 and all(isinstance(x, dict) for x in parsed[list_keys[0]]):
                    records = parsed[list_keys[0]]
                else:
                    records = [parsed]
            elif isinstance(parsed, list):
                for item in parsed:
                    if isinstance(item, dict):
                        records.append(item)
                    else:
                        records.append({"value": item})
                    if max_rows > 0 and len(records) >= max_rows:
                        break

        headers_ordered: List[str] = []
        seen_h = set()
        for rec in records:
            for k in rec.keys():
                if k not in seen_h:
                    seen_h.add(k)
                    headers_ordered.append(str(k))

        data_rows = []
        for rec in records:
            row = []
            for h in headers_ordered:
                val = rec.get(h, None)
                if isinstance(val, (dict, list)):
                    val = json.dumps(val, ensure_ascii=False)
                row.append(val)
            data_rows.append(row)
        return {"meta": meta, "headers": headers_ordered, "rows": data_rows}

    if ext in (".sqlite", ".db", ".sqlite3"):
        meta["format"] = "sqlite"
        conn = sqlite3.connect(f"file:{path.as_posix()}?mode=ro", uri=True)
        try:
            cur = conn.cursor()
            cur.execute("SELECT name FROM sqlite_master WHERE type IN ('table','view') AND name NOT LIKE 'sqlite_%' ORDER BY name")
            tables = [r[0] for r in cur.fetchall()]
            meta["sheets_or_tables"] = tables
            if not tables:
                return {"meta": meta, "headers": [], "rows": []}
            active = sheet if sheet is not None else tables[0]
            if active not in tables:
                raise ValueError(f"Table '{active}' not found. Available tables: {tables}")
            meta["active_sheet_or_table"] = active
            safe_table = active.replace('"', '""')
            sql = f'SELECT * FROM "{safe_table}"'
            if max_rows > 0:
                sql += f" LIMIT {int(max_rows)}"
            cur.execute(sql)
            headers = [desc[0] for desc in cur.description] if cur.description else []
            data_rows = [list(r) for r in cur.fetchall()]
            return {"meta": meta, "headers": headers, "rows": data_rows}
        finally:
            conn.close()

    raise ValueError(f"Unsupported file format: {ext}. Supported: .csv, .tsv, .xlsx, .json, .jsonl, .sqlite/.db")


def parse_numeric(val: Any) -> Optional[float]:
    if isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        return None if math.isnan(val) else float(val)
    if not isinstance(val, str):
        return None
    s = val.strip()
    if not s:
        return None
    # Convert Persian/Arabic digits for numeric stats inspection
    trans = str.maketrans("۰۱۲۳۴۵۶۷۸۹٠١٢٣٤٥٦٧٨٩", "01234567890123456789")
    s_norm = s.translate(trans)
    cleaned = re.sub(r"[,$€£¥₹﷼%\s]", "", s_norm)
    cleaned = re.sub(r"(?:USD|EUR|GBP|IRR|IRT|تومان|ریال)$", "", cleaned, flags=re.IGNORECASE).strip()
    if not cleaned:
        return None
    try:
        f = float(cleaned)
        return None if math.isnan(f) or math.isinf(f) else f
    except ValueError:
        return None


def classify_value(val: Any) -> str:
    if isinstance(val, bool):
        return "boolean"
    if isinstance(val, int):
        return "integer"
    if isinstance(val, float):
        return "float"
    if isinstance(val, datetime):
        return "date"
    s = str(val).strip()
    if not s:
        return "empty"
    if s.lower() in ("true", "false"):
        return "boolean"
    trans = str.maketrans("۰۱۲۳۴۵۶۷۸۹٠١٢٣٤٥٦٧٨٩", "01234567890123456789")
    s_ascii = s.translate(trans)
    if RE_INT.match(s_ascii):
        return "integer"
    if RE_FLOAT.match(s_ascii):
        return "float"
    if RE_NUMBER_WITH_COMMAS.match(s_ascii) or (RE_CURRENCY.match(s_ascii) and any(ch.isdigit() for ch in s_ascii)):
        return "currency"
    for pat in RE_DATE_PATTERNS:
        if pat.match(s_ascii):
            return "date"
    return "string"


def compute_quartiles(sorted_nums: List[float]) -> Tuple[float, float, float]:
    n = len(sorted_nums)
    if n == 0:
        return 0.0, 0.0, 0.0
    if n == 1:
        return sorted_nums[0], sorted_nums[0], 0.0
    mid = n // 2
    lower = sorted_nums[:mid]
    upper = sorted_nums[mid:] if n % 2 == 0 else sorted_nums[mid + 1 :]
    q1 = statistics.median(lower) if lower else sorted_nums[0]
    q3 = statistics.median(upper) if upper else sorted_nums[-1]
    return q1, q3, q3 - q1


def profile_table(meta: Dict[str, Any], headers: List[str], rows: List[List[Any]], sample_values: int = 5) -> Dict[str, Any]:
    row_count = len(rows)
    col_count = len(headers)

    # Duplicate row detection (exact tuple of normalized string/None representations)
    row_hashes = Counter(tuple("" if v is None else str(v) for v in r) for r in rows)
    duplicate_row_count = sum(cnt - 1 for cnt in row_hashes.values() if cnt > 1)

    # Header anomalies
    header_issues: List[Dict[str, Any]] = []
    header_counts = Counter(headers)
    for idx, h in enumerate(headers):
        issues = []
        if not h.strip():
            issues.append("empty_header")
        if h != h.strip():
            issues.append("leading_or_trailing_whitespace")
        if h.strip() and not RE_SNAKE_CASE.match(h.strip()):
            issues.append("non_snake_case")
        if header_counts[h] > 1:
            issues.append("duplicate_header")
        if issues:
            header_issues.append({"index": idx, "name": h, "issues": issues})

    columns_profile: List[Dict[str, Any]] = []
    whitespace_anomalies: List[Dict[str, Any]] = []
    mixed_type_columns: List[Dict[str, Any]] = []
    formula_risks: List[Dict[str, Any]] = []
    persian_arabic_summary = {
        "arabic_yeh_kaf_cells": 0,
        "persian_digit_cells": 0,
        "arabic_indic_digit_cells": 0,
        "zwnj_cells": 0,
        "affected_columns": [],
        "samples": [],
    }

    total_nulls = 0
    empty_columns: List[str] = []
    constant_columns: List[str] = []

    for c_idx, col_name in enumerate(headers):
        col_vals = [r[c_idx] if c_idx < len(r) else None for r in rows]
        null_count = 0
        non_null_vals: List[Any] = []
        type_counts: Counter[str] = Counter()
        numeric_vals: List[float] = []
        str_lengths: List[int] = []
        ws_edge_count = 0
        ws_multi_count = 0
        col_has_pa_issue = False

        for r_idx, val in enumerate(col_vals):
            if is_null_value(val):
                null_count += 1
                continue
            non_null_vals.append(val)
            vtype = classify_value(val)
            type_counts[vtype] += 1

            if vtype in ("integer", "float", "currency"):
                num = parse_numeric(val)
                if num is not None:
                    numeric_vals.append(num)

            if isinstance(val, str):
                str_lengths.append(len(val))
                if val != val.strip():
                    ws_edge_count += 1
                if RE_MULTI_SPACE.search(val):
                    ws_multi_count += 1

                if is_formula_injection_risk(val):
                    if len(formula_risks) < 50:
                        formula_risks.append({"row": r_idx + 2, "column": col_name, "value": val[:120]})

                has_ayk = bool(RE_ARABIC_YEH_KAF.search(val))
                has_pd = bool(RE_PERSIAN_DIGITS.search(val))
                has_ad = bool(RE_ARABIC_DIGITS.search(val))
                has_zwnj = bool(RE_ZWNJ.search(val))
                if has_ayk:
                    persian_arabic_summary["arabic_yeh_kaf_cells"] += 1
                if has_pd:
                    persian_arabic_summary["persian_digit_cells"] += 1
                if has_ad:
                    persian_arabic_summary["arabic_indic_digit_cells"] += 1
                if has_zwnj:
                    persian_arabic_summary["zwnj_cells"] += 1
                if has_ayk or has_pd or has_ad:
                    col_has_pa_issue = True
                    if len(persian_arabic_summary["samples"]) < 15:
                        persian_arabic_summary["samples"].append(
                            {
                                "row": r_idx + 2,
                                "column": col_name,
                                "value": val[:80],
                                "arabic_yeh_kaf": has_ayk,
                                "persian_digits": has_pd,
                                "arabic_indic_digits": has_ad,
                            }
                        )

        if col_has_pa_issue:
            persian_arabic_summary["affected_columns"].append(col_name)

        total_nulls += null_count
        non_null_count = len(non_null_vals)
        distinct_counter = Counter(str(v) for v in non_null_vals)
        distinct_count = len(distinct_counter)

        if non_null_count == 0:
            inferred_type = "empty"
            empty_columns.append(col_name)
        else:
            if distinct_count == 1 and row_count > 1:
                constant_columns.append(col_name)
            # Determine inferred type
            distinct_types = set(type_counts.keys())
            if distinct_types <= {"integer"}:
                inferred_type = "integer"
            elif distinct_types <= {"integer", "float"}:
                inferred_type = "float"
            elif distinct_types <= {"integer", "float", "currency"}:
                inferred_type = "currency"
            elif len(distinct_types) == 1:
                inferred_type = next(iter(distinct_types))
            else:
                dominant, dom_cnt = type_counts.most_common(1)[0]
                if dom_cnt / non_null_count >= 0.9:
                    inferred_type = dominant
                else:
                    inferred_type = "mixed"
                mixed_type_columns.append(
                    {
                        "column": col_name,
                        "inferred_type": inferred_type,
                        "type_breakdown": dict(type_counts),
                    }
                )

        if ws_edge_count > 0 or ws_multi_count > 0:
            whitespace_anomalies.append(
                {
                    "column": col_name,
                    "leading_trailing_whitespace": ws_edge_count,
                    "multiple_internal_spaces": ws_multi_count,
                }
            )

        numeric_stats: Optional[Dict[str, Any]] = None
        if numeric_vals and inferred_type in ("integer", "float", "currency"):
            sorted_nums = sorted(numeric_vals)
            q1, q3, iqr = compute_quartiles(sorted_nums)
            low_fence = q1 - 1.5 * iqr
            high_fence = q3 + 1.5 * iqr
            outliers = [x for x in sorted_nums if x < low_fence or x > high_fence] if iqr > 0 else []
            numeric_stats = {
                "count": len(sorted_nums),
                "min": round(sorted_nums[0], 6),
                "max": round(sorted_nums[-1], 6),
                "mean": round(statistics.mean(sorted_nums), 6),
                "median": round(statistics.median(sorted_nums), 6),
                "stdev": round(statistics.stdev(sorted_nums), 6) if len(sorted_nums) > 1 else 0.0,
                "q1": round(q1, 6),
                "q3": round(q3, 6),
                "iqr": round(iqr, 6),
                "outlier_count": len(outliers),
            }

        col_entry: Dict[str, Any] = {
            "index": c_idx,
            "name": col_name,
            "inferred_type": inferred_type,
            "type_breakdown": dict(type_counts),
            "non_null_count": non_null_count,
            "null_count": null_count,
            "null_rate": round(null_count / row_count, 4) if row_count else 0.0,
            "distinct_count": distinct_count,
            "unique_rate": round(distinct_count / non_null_count, 4) if non_null_count else 0.0,
            "numeric_stats": numeric_stats,
            "string_stats": {
                "min_length": min(str_lengths) if str_lengths else 0,
                "max_length": max(str_lengths) if str_lengths else 0,
                "leading_trailing_whitespace": ws_edge_count,
                "multiple_internal_spaces": ws_multi_count,
            },
            "top_values": [{"value": k[:80], "count": v} for k, v in distinct_counter.most_common(sample_values)],
        }
        columns_profile.append(col_entry)

    total_cells = row_count * col_count
    return {
        "status": "ok",
        "file": meta,
        "summary": {
            "row_count": row_count,
            "column_count": col_count,
            "duplicate_row_count": duplicate_row_count,
            "duplicate_row_rate": round(duplicate_row_count / row_count, 4) if row_count else 0.0,
            "total_cells": total_cells,
            "total_nulls": total_nulls,
            "overall_null_rate": round(total_nulls / total_cells, 4) if total_cells else 0.0,
            "empty_columns": empty_columns,
            "constant_columns": constant_columns,
        },
        "columns": columns_profile,
        "anomalies": {
            "header_issues": header_issues,
            "whitespace_anomalies": whitespace_anomalies,
            "mixed_type_columns": mixed_type_columns,
            "persian_arabic_issues": persian_arabic_summary,
            "formula_injection_risks": {
                "count": len(formula_risks),
                "samples": formula_risks,
            },
        },
    }


def render_markdown(report: Dict[str, Any]) -> str:
    f = report["file"]
    s = report["summary"]
    a = report["anomalies"]
    lines: List[str] = []

    lines.append(f"# Data Profile Report: `{Path(f['path']).name}`")
    lines.append("")
    lines.append("## File & Dataset Overview")
    lines.append(f"- **Path**: `{f['path']}`")
    lines.append(f"- **Format**: `{f['format']}` | **Size**: {f['size_bytes']:,} bytes")
    if f.get("encoding"):
        lines.append(f"- **Encoding**: `{f['encoding']}` (BOM: `{f['has_bom']}`)")
    if f.get("delimiter"):
        delim_label = "TAB" if f["delimiter"] == "\t" else repr(f["delimiter"])
        lines.append(f"- **Delimiter**: `{delim_label}`")
    if f.get("sheets_or_tables"):
        lines.append(f"- **Sheets/Tables**: {', '.join(f'`{x}`' for x in f['sheets_or_tables'])} (active: `{f['active_sheet_or_table']}`)")
    lines.append(
        f"- **Shape**: **{s['row_count']:,} rows x {s['column_count']} columns** | "
        f"**Duplicates**: {s['duplicate_row_count']:,} ({s['duplicate_row_rate']*100:.1f}%) | "
        f"**Nulls**: {s['total_nulls']:,} ({s['overall_null_rate']*100:.1f}%)"
    )
    lines.append("")

    lines.append("## Column Summary")
    lines.append("| # | Column | Type | Non-Null | Nulls (%) | Distinct | Min / Max / Mean | Outliers |")
    lines.append("|---:|---|---|---:|---:|---:|---|---:|")
    for col in report["columns"]:
        ns = col.get("numeric_stats")
        if ns:
            stats_str = f"{ns['min']} / {ns['max']} / {ns['mean']}"
            out_str = str(ns["outlier_count"])
        else:
            stats_str = "-"
            out_str = "-"
        safe_name = col["name"].replace("|", "\\|")
        lines.append(
            f"| {col['index']+1} | `{safe_name}` | `{col['inferred_type']}` | "
            f"{col['non_null_count']} | {col['null_count']} ({col['null_rate']*100:.1f}%) | "
            f"{col['distinct_count']} | {stats_str} | {out_str} |"
        )
    lines.append("")

    lines.append("## Detected Anomalies")
    if a["header_issues"]:
        lines.append(f"- **Header Issues ({len(a['header_issues'])})**: " + ", ".join(f"`{x['name']}` ({'/'.join(x['issues'])})" for x in a["header_issues"]))
    else:
        lines.append("- **Header Issues**: None")

    if a["whitespace_anomalies"]:
        lines.append(
            f"- **Whitespace Anomalies ({len(a['whitespace_anomalies'])} cols)**: "
            + ", ".join(f"`{x['column']}` (edge={x['leading_trailing_whitespace']}, multi={x['multiple_internal_spaces']})" for x in a["whitespace_anomalies"])
        )
    else:
        lines.append("- **Whitespace Anomalies**: None")

    if a["mixed_type_columns"]:
        lines.append(
            f"- **Mixed-Type Columns ({len(a['mixed_type_columns'])})**: "
            + ", ".join(f"`{x['column']}` ({x['type_breakdown']})" for x in a["mixed_type_columns"])
        )
    else:
        lines.append("- **Mixed-Type Columns**: None")

    pa = a["persian_arabic_issues"]
    pa_total = pa["arabic_yeh_kaf_cells"] + pa["persian_digit_cells"] + pa["arabic_indic_digit_cells"]
    if pa_total > 0:
        lines.append(
            f"- **Persian/Arabic Inconsistencies**: Arabic `ي/ك/ى`={pa['arabic_yeh_kaf_cells']}, "
            f"Persian digits `۰-۹`={pa['persian_digit_cells']}, Arabic-Indic digits `٠-٩`={pa['arabic_indic_digit_cells']} "
            f"(columns: {', '.join(f'`{c}`' for c in pa['affected_columns'])})"
        )
    else:
        lines.append("- **Persian/Arabic Inconsistencies**: None")

    fi = a["formula_injection_risks"]
    if fi["count"] > 0:
        samples = ", ".join(f"R{x['row']} `{x['column']}`: `{x['value']}`" for x in fi["samples"][:5])
        lines.append(f"- **Formula-Injection Risks ({fi['count']})**: {samples}")
    else:
        lines.append("- **Formula-Injection Risks**: None")

    lines.append("")
    return "\n".join(lines)


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="profile_data.py",
        description="Profile CSV, TSV, Excel (.xlsx), JSON/JSONL, or SQLite tables and report schema, stats, and data quality anomalies.",
    )
    p.add_argument("input", help="Path to input file (.csv, .tsv, .xlsx, .json, .jsonl, .sqlite/.db)")
    p.add_argument("--sheet", help="Worksheet name (for .xlsx) or table name (for SQLite). Defaults to first.")
    p.add_argument("--encoding", help="Override auto-detected text encoding (e.g. utf-8-sig, cp1256).")
    p.add_argument("--delimiter", help="Override auto-detected CSV delimiter (e.g. ',', ';', '\\t').")
    p.add_argument("--format", choices=("json", "md"), default="md", help="Output format: json or md (default: md).")
    p.add_argument("--output", "-o", help="Write report to file path instead of stdout.")
    p.add_argument("--max-rows", type=int, default=0, help="Maximum data rows to profile (0 = all rows).")
    p.add_argument("--sample-values", type=int, default=5, help="Number of top values to record per column (default: 5).")
    return p


def main(argv: Optional[Sequence[str]] = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)

    delim = "\t" if args.delimiter == "\\t" else args.delimiter
    try:
        loaded = load_dataset(
            Path(args.input),
            sheet=args.sheet,
            encoding_override=args.encoding,
            delimiter_override=delim,
            max_rows=max(0, args.max_rows),
        )
        report = profile_table(loaded["meta"], loaded["headers"], loaded["rows"], sample_values=max(1, args.sample_values))
    except Exception as exc:
        emit_error(str(exc), code=1)
        return 1

    rendered = json.dumps(report, ensure_ascii=False, indent=2) if args.format == "json" else render_markdown(report)
    if args.output:
        out_path = Path(args.output)
        out_path.parent.mkdir(parents=True, exist_ok=True)
        out_path.write_text(rendered, encoding="utf-8")
    else:
        sys.stdout.write(rendered + ("\n" if not rendered.endswith("\n") else ""))
    return 0


if __name__ == "__main__":
    sys.exit(main())
