#!/usr/bin/env python3
"""clean_transform.py - Deterministic, non-destructive data cleaning and transformation pipeline.

Supports CSV, TSV, XLSX, JSON/JSONL, and SQLite inputs/outputs using pure Python 3 stdlib
(with optional openpyxl support). Driven by CLI flags and/or a JSON config file (--config).
Never overwrites the input file unless --in-place is explicitly specified.
Outputs a structured JSON reconciliation report.
"""

from __future__ import annotations

import argparse
import csv
import io
import json
import math
import re
import sqlite3
import statistics
import sys
import unicodedata
import xml.etree.ElementTree as ET
import zipfile
from collections import Counter
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple
from xml.sax.saxutils import escape as xml_escape

# Ensure UTF-8 output on Windows PowerShell
for _stream_name in ("stdout", "stderr"):
    _stream = getattr(sys, _stream_name, None)
    if _stream is not None and hasattr(_stream, "reconfigure"):
        try:
            _stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass

NULL_TOKENS = {"", "null", "none", "nan", "na", "n/a", "nil", "#n/a", "nat", "-"}
PERSIAN_CHAR_MAP = str.maketrans(
    {
        "\u064a": "\u06cc",  # ي -> ی
        "\u0649": "\u06cc",  # ى -> ی
        "\u0643": "\u06a9",  # ك -> ک
        "\u06f0": "0",
        "\u06f1": "1",
        "\u06f2": "2",
        "\u06f3": "3",
        "\u06f4": "4",
        "\u06f5": "5",
        "\u06f6": "6",
        "\u06f7": "7",
        "\u06f8": "8",
        "\u06f9": "9",
        "\u0660": "0",
        "\u0661": "1",
        "\u0662": "2",
        "\u0663": "3",
        "\u0664": "4",
        "\u0665": "5",
        "\u0666": "6",
        "\u0667": "7",
        "\u0668": "8",
        "\u0669": "9",
    }
)
RE_MULTI_SPACE = re.compile(r"[ \t\r\n]+")
RE_CELL_REF = re.compile(r"^([A-Za-z]+)(\d+)$")
RE_INT = re.compile(r"^[+-]?\d+$")
RE_FLOAT = re.compile(r"^[+-]?(?:\d+\.\d*|\.\d+|\d+)(?:[eE][+-]?\d+)?$")
FORMULA_TRIGGERS = ("=", "+", "-", "@", "\t", "\r")

DATE_FORMATS = [
    "%Y-%m-%d",
    "%Y/%m/%d",
    "%Y.%m.%d",
    "%d-%m-%Y",
    "%d/%m/%Y",
    "%m/%d/%Y",
    "%m-%d-%Y",
    "%d-%m-%y",
    "%d/%m/%y",
    "%m/%d/%y",
    "%b %d, %Y",
    "%B %d, %Y",
    "%b %d %Y",
    "%B %d %Y",
    "%d %b %Y",
    "%d %B %Y",
    "%Y-%m-%d %H:%M:%S",
    "%Y/%m/%d %H:%M:%S",
    "%Y-%m-%dT%H:%M:%S",
    "%Y-%m-%dT%H:%M:%SZ",
]


def emit_error(message: str, hint: Optional[str] = None, code: int = 1) -> None:
    payload: Dict[str, Any] = {"status": "error", "error": message}
    if hint:
        payload["hint"] = hint
    sys.stderr.write(json.dumps(payload, ensure_ascii=False) + "\n")
    sys.exit(code)


def is_null(val: Any) -> bool:
    if val is None:
        return True
    if isinstance(val, float) and math.isnan(val):
        return True
    if isinstance(val, str) and val.strip().lower() in NULL_TOKENS:
        return True
    return False


def detect_encoding(raw_bytes: bytes) -> str:
    if raw_bytes.startswith(b"\xef\xbb\xbf"):
        return "utf-8-sig"
    if raw_bytes.startswith(b"\xff\xfe"):
        return "utf-16-le"
    if raw_bytes.startswith(b"\xfe\xff"):
        return "utf-16-be"
    for enc in ("utf-8", "cp1256", "cp1252", "latin-1"):
        try:
            raw_bytes.decode(enc)
            return enc
        except UnicodeDecodeError:
            continue
    return "latin-1"


def detect_delimiter(sample_text: str, ext: str) -> str:
    if ext == ".tsv":
        return "\t"
    lines = [ln for ln in sample_text.splitlines() if ln.strip()][:20]
    if not lines:
        return ","
    try:
        return csv.Sniffer().sniff("\n".join(lines), delimiters=",;\t|").delimiter
    except csv.Error:
        counts = {d: sum(ln.count(d) for ln in lines) for d in (",", ";", "\t", "|")}
        best = max(counts.items(), key=lambda kv: kv[1])
        return best[0] if best[1] > 0 else ","


def col_letters_to_index(letters: str) -> int:
    idx = 0
    for ch in letters.upper():
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx - 1


def index_to_col_letters(idx: int) -> str:
    res = []
    n = idx + 1
    while n > 0:
        n, rem = divmod(n - 1, 26)
        res.append(chr(ord("A") + rem))
    return "".join(reversed(res))


def read_xlsx_stdlib(path: Path, sheet_name: Optional[str] = None) -> Tuple[str, List[str], List[List[Any]]]:
    with zipfile.ZipFile(path, "r") as zf:
        names = set(zf.namelist())
        shared_strings: List[str] = []
        if "xl/sharedStrings.xml" in names:
            ss_root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
            for si in ss_root.iter():
                if si.tag.endswith("}si") or si.tag == "si":
                    parts = [e.text for e in si.iter() if (e.tag.endswith("}t") or e.tag == "t") and e.text]
                    shared_strings.append("".join(parts))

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

        wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
        sheets: List[Tuple[str, str]] = []
        for elem in wb_root.iter():
            if elem.tag.endswith("}sheet") or elem.tag == "sheet":
                s_name = elem.attrib.get("name", "Sheet1")
                r_id = next((v for k, v in elem.attrib.items() if k.endswith("}id") or k == "r:id"), None)
                target = rel_map.get(r_id or "", f"xl/worksheets/sheet{len(sheets) + 1}.xml")
                sheets.append((s_name, target))

        if not sheets:
            raise ValueError("No worksheets found in .xlsx file")

        if sheet_name:
            matched = [s for s in sheets if s[0] == sheet_name]
            if not matched:
                raise ValueError(f"Sheet '{sheet_name}' not found. Available: {[s[0] for s in sheets]}")
            active_name, target_path = matched[0]
        else:
            active_name, target_path = sheets[0]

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
                col_idx = col_letters_to_index(m.group(1)) if m else seq_col
                seq_col = col_idx + 1
                max_col = max(max_col, col_idx + 1)
                cell_type = c_elem.attrib.get("t", "")
                val: Any = None
                if cell_type == "inlineStr":
                    val = "".join(e.text for e in c_elem.iter() if (e.tag.endswith("}t") or e.tag == "t") and e.text)
                else:
                    v_text = next((ch.text for ch in c_elem if ch.tag.endswith("}v") or ch.tag == "v"), None)
                    if v_text is not None:
                        if cell_type == "s":
                            idx = int(v_text)
                            val = shared_strings[idx] if 0 <= idx < len(shared_strings) else ""
                        elif cell_type == "b":
                            val = v_text == "1"
                        elif cell_type in ("str", "e"):
                            val = v_text
                        else:
                            try:
                                fv = float(v_text)
                                val = int(fv) if fv.is_integer() and "." not in v_text else fv
                            except ValueError:
                                val = v_text
                row_dict[col_idx] = val
            if row_dict:
                raw_rows.append([row_dict.get(i, None) for i in range(max_col)])

        if not raw_rows:
            return active_name, [], []
        width = max(len(r) for r in raw_rows)
        headers = [("" if h is None else str(h)) for h in (raw_rows[0] + [None] * (width - len(raw_rows[0])))]
        rows = [r + [None] * (width - len(r)) for r in raw_rows[1:]]
        return active_name, headers, rows


def write_xlsx_stdlib(path: Path, headers: List[str], rows: List[List[Any]], sheet_name: str = "cleaned_data") -> None:
    safe_sheet = re.sub(r"[\[\]:*?/\\]", "_", sheet_name)[:31] or "Sheet1"
    all_rows = [headers] + rows
    shared_strings: List[str] = []
    ss_index: Dict[str, int] = {}

    def get_ss(s: str) -> int:
        if s not in ss_index:
            ss_index[s] = len(shared_strings)
            shared_strings.append(s)
        return ss_index[s]

    sheet_lines = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">',
        "<sheetData>",
    ]
    for r_idx, row in enumerate(all_rows, start=1):
        cells_xml = []
        for c_idx, val in enumerate(row):
            if val is None or val == "":
                continue
            ref = f"{index_to_col_letters(c_idx)}{r_idx}"
            if isinstance(val, bool):
                cells_xml.append(f'<c r="{ref}" t="b"><v>{1 if val else 0}</v></c>')
            elif isinstance(val, (int, float)) and not (isinstance(val, float) and (math.isnan(val) or math.isinf(val))):
                cells_xml.append(f'<c r="{ref}"><v>{val}</v></c>')
            else:
                idx = get_ss(str(val))
                cells_xml.append(f'<c r="{ref}" t="s"><v>{idx}</v></c>')
        sheet_lines.append(f'<row r="{r_idx}">{"".join(cells_xml)}</row>')
    sheet_lines.append("</sheetData></worksheet>")

    ss_items = "".join(f'<si><t xml:space="preserve">{xml_escape(s)}</t></si>' for s in shared_strings)
    ss_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="{len(shared_strings)}" uniqueCount="{len(shared_strings)}">'
        f"{ss_items}</sst>"
    )
    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>'
        "</Types>"
    )
    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        "</Relationships>"
    )
    wb_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        f'<sheets><sheet name="{xml_escape(safe_sheet)}" sheetId="1" r:id="rId1"/></sheets>'
        "</workbook>"
    )
    wb_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>'
        "</Relationships>"
    )

    path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types.encode("utf-8"))
        zf.writestr("_rels/.rels", root_rels.encode("utf-8"))
        zf.writestr("xl/workbook.xml", wb_xml.encode("utf-8"))
        zf.writestr("xl/_rels/workbook.xml.rels", wb_rels.encode("utf-8"))
        zf.writestr("xl/sharedStrings.xml", ss_xml.encode("utf-8"))
        zf.writestr("xl/worksheets/sheet1.xml", "\n".join(sheet_lines).encode("utf-8"))


def load_input(path: Path, sheet: Optional[str], encoding_override: Optional[str], delimiter_override: Optional[str]) -> Tuple[List[str], List[List[Any]], str]:
    if not path.exists():
        raise FileNotFoundError(f"Input file not found: {path}")
    ext = path.suffix.lower()

    if ext in (".csv", ".tsv", ".txt"):
        raw = path.read_bytes()
        enc = encoding_override or detect_encoding(raw)
        text = raw.decode(enc, errors="replace")
        delim = delimiter_override or detect_delimiter(text[:8192], ext)
        rows_all = list(csv.reader(io.StringIO(text), delimiter=delim))
        if not rows_all:
            return [], [], "data"
        headers = [str(h) for h in rows_all[0]]
        if headers and headers[0].startswith("\ufeff"):
            headers[0] = headers[0].lstrip("\ufeff")
        width = len(headers)
        rows = [(r + [None] * (width - len(r)))[:width] for r in rows_all[1:]]
        return headers, rows, "data"

    if ext == ".xlsx":
        try:
            import openpyxl  # type: ignore

            wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
            active = sheet if sheet else wb.sheetnames[0]
            ws = wb[active]
            raw_rows = [list(r) for r in ws.iter_rows(values_only=True)]
            wb.close()
            if not raw_rows:
                return [], [], active
            width = max(len(r) for r in raw_rows)
            headers = [("" if h is None else str(h)) for h in (raw_rows[0] + [None] * (width - len(raw_rows[0])))]
            rows = [r + [None] * (width - len(r)) for r in raw_rows[1:]]
            return headers, rows, active
        except ImportError:
            active, headers, rows = read_xlsx_stdlib(path, sheet_name=sheet)
            return headers, rows, active

    if ext in (".json", ".jsonl", ".ndjson"):
        raw = path.read_bytes()
        enc = encoding_override or detect_encoding(raw)
        text = raw.decode(enc, errors="replace").strip()
        records: List[Dict[str, Any]] = []
        if ext in (".jsonl", ".ndjson") or (text and not text.startswith("[") and "\n" in text):
            for ln in text.splitlines():
                ln = ln.strip()
                if ln:
                    obj = json.loads(ln)
                    records.append(obj if isinstance(obj, dict) else {"value": obj})
        else:
            parsed = json.loads(text) if text else []
            if isinstance(parsed, dict):
                list_keys = [k for k, v in parsed.items() if isinstance(v, list)]
                if len(list_keys) == 1 and all(isinstance(x, dict) for x in parsed[list_keys[0]]):
                    records = parsed[list_keys[0]]
                else:
                    records = [parsed]
            elif isinstance(parsed, list):
                records = [x if isinstance(x, dict) else {"value": x} for x in parsed]

        headers: List[str] = []
        seen = set()
        for rec in records:
            for k in rec.keys():
                ks = str(k)
                if ks not in seen:
                    seen.add(ks)
                    headers.append(ks)
        rows = []
        for rec in records:
            row = []
            for h in headers:
                v = rec.get(h, None)
                if isinstance(v, (dict, list)):
                    v = json.dumps(v, ensure_ascii=False)
                row.append(v)
            rows.append(row)
        return headers, rows, "data"

    if ext in (".sqlite", ".db", ".sqlite3"):
        conn = sqlite3.connect(f"file:{path.as_posix()}?mode=ro", uri=True)
        try:
            cur = conn.cursor()
            cur.execute("SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%' ORDER BY name")
            tables = [r[0] for r in cur.fetchall()]
            if not tables:
                return [], [], "data"
            active = sheet if sheet else tables[0]
            if active not in tables:
                raise ValueError(f"Table '{active}' not found. Available: {tables}")
            cur.execute(f'SELECT * FROM "{active.replace(chr(34), chr(34)*2)}"')
            headers = [d[0] for d in cur.description] if cur.description else []
            rows = [list(r) for r in cur.fetchall()]
            return headers, rows, active
        finally:
            conn.close()

    raise ValueError(f"Unsupported input format: {ext}")


def write_output(path: Path, headers: List[str], rows: List[List[Any]], output_encoding: str, sheet_name: str) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    ext = path.suffix.lower()

    if ext in (".csv", ".tsv"):
        delim = "\t" if ext == ".tsv" else ","
        with open(path, "w", encoding=output_encoding, newline="") as f:
            writer = csv.writer(f, delimiter=delim)
            writer.writerow(headers)
            for row in rows:
                writer.writerow(["" if v is None else v for v in row])
        return

    if ext == ".xlsx":
        try:
            import openpyxl  # type: ignore

            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = re.sub(r"[\[\]:*?/\\]", "_", sheet_name)[:31] or "Sheet1"
            ws.append(headers)
            for row in rows:
                ws.append(row)
            wb.save(path)
        except ImportError:
            write_xlsx_stdlib(path, headers, rows, sheet_name=sheet_name)
        return

    if ext == ".json":
        records = [dict(zip(headers, row)) for row in rows]
        path.write_text(json.dumps(records, ensure_ascii=False, indent=2), encoding="utf-8")
        return

    if ext in (".jsonl", ".ndjson"):
        with open(path, "w", encoding="utf-8", newline="\n") as f:
            for row in rows:
                f.write(json.dumps(dict(zip(headers, row)), ensure_ascii=False) + "\n")
        return

    if ext in (".sqlite", ".db", ".sqlite3"):
        safe_table = re.sub(r"[^a-zA-Z0-9_]", "_", sheet_name) or "cleaned_data"
        conn = sqlite3.connect(str(path))
        try:
            cur = conn.cursor()
            cur.execute(f'DROP TABLE IF EXISTS "{safe_table}"')
            col_defs = ", ".join(f'"{h.replace(chr(34), chr(34)*2)}" TEXT' for h in headers)
            cur.execute(f'CREATE TABLE "{safe_table}" ({col_defs})')
            placeholders = ", ".join(["?"] * len(headers))
            cur.executemany(f'INSERT INTO "{safe_table}" VALUES ({placeholders})', rows)
            conn.commit()
        finally:
            conn.close()
        return

    raise ValueError(f"Unsupported output format: {ext}")


def to_snake_case(name: str) -> str:
    s = unicodedata.normalize("NFC", name.lstrip("\ufeff")).strip()
    s = s.translate(PERSIAN_CHAR_MAP)
    s = re.sub(r"([a-z0-9])([A-Z])", r"\1_\2", s)
    s = re.sub(r"[^\w\u0600-\u06FF]+", "_", s, flags=re.UNICODE)
    s = re.sub(r"_+", "_", s).strip("_").lower()
    return s or "column"


def normalize_headers(headers: List[str]) -> Tuple[List[str], Dict[str, str]]:
    seen: Counter[str] = Counter()
    new_headers: List[str] = []
    renamed: Dict[str, str] = {}
    for idx, h in enumerate(headers):
        base = to_snake_case(h)
        if base == "column" and not h.strip():
            base = f"column_{idx + 1}"
        seen[base] += 1
        final = base if seen[base] == 1 else f"{base}_{seen[base]}"
        new_headers.append(final)
        if final != h:
            renamed[h] = final
    return new_headers, renamed


def coerce_number(val: Any) -> Tuple[Any, bool]:
    if val is None or isinstance(val, bool):
        return val, False
    if isinstance(val, (int, float)):
        return val, False
    s = str(val).strip().translate(PERSIAN_CHAR_MAP)
    if not s or s.lower() in NULL_TOKENS:
        return None, False
    negative = False
    if s.startswith("(") and s.endswith(")"):
        negative = True
        s = s[1:-1].strip()
    cleaned = re.sub(r"[,٬$€£¥₹﷼%\s]", "", s)
    cleaned = re.sub(r"(?:USD|EUR|GBP|IRR|IRT|تومان|ریال)$", "", cleaned, flags=re.IGNORECASE).strip()
    if not cleaned:
        return val, False
    try:
        f = float(cleaned)
        if math.isnan(f) or math.isinf(f):
            return val, False
        if negative:
            f = -abs(f)
        out: Any = int(f) if f.is_integer() and "." not in cleaned else round(f, 6)
        return out, True
    except ValueError:
        return val, False


def parse_date_iso(val: Any) -> Tuple[Any, bool]:
    if val is None or isinstance(val, bool):
        return val, False
    if isinstance(val, datetime):
        return val.strftime("%Y-%m-%d"), True
    s = str(val).strip().translate(PERSIAN_CHAR_MAP)
    if not s or s.lower() in NULL_TOKENS:
        return None, False
    # Fast path for ISO prefix
    m_iso = re.match(r"^(\d{4})-(\d{2})-(\d{2})$", s)
    if m_iso:
        return s, False
    for fmt in DATE_FORMATS:
        try:
            dt = datetime.strptime(s, fmt)
            return dt.strftime("%Y-%m-%d"), True
        except ValueError:
            continue
    return val, False


def sanitize_formula(val: Any) -> Tuple[Any, bool]:
    if not isinstance(val, str) or not val:
        return val, False
    stripped = val.lstrip(" ")
    if not stripped or stripped[0] not in FORMULA_TRIGGERS:
        return val, False
    if stripped[0] in ("+", "-"):
        cleaned = stripped.replace(",", "").replace("$", "").replace("€", "").replace("£", "").replace("%", "").strip()
        if RE_FLOAT.match(cleaned) or RE_INT.match(cleaned):
            return val, False
    return "'" + val, True


def eval_filter(row_dict: Dict[str, Any], expr: str) -> bool:
    expr = expr.strip()
    if expr.endswith(":notnull"):
        col = expr[:-8].strip()
        return not is_null(row_dict.get(col))
    if expr.endswith(":isnull"):
        col = expr[:-7].strip()
        return is_null(row_dict.get(col))

    for op in ("~=", ">=", "<=", "!=", "==", ">", "<"):
        if op in expr:
            col, rhs = expr.split(op, 1)
            col = col.strip()
            rhs = rhs.strip()
            lhs = row_dict.get(col)
            if op == "~=":
                return bool(re.search(rhs, "" if lhs is None else str(lhs)))
            if op == "==":
                return str(lhs) == rhs if lhs is not None else rhs.lower() in ("null", "none", "")
            if op == "!=":
                return str(lhs) != rhs if lhs is not None else rhs.lower() not in ("null", "none", "")
            # Numeric comparisons
            lnum, _ = coerce_number(lhs)
            rnum, _ = coerce_number(rhs)
            if isinstance(lnum, (int, float)) and isinstance(rnum, (int, float)):
                if op == ">":
                    return lnum > rnum
                if op == ">=":
                    return lnum >= rnum
                if op == "<":
                    return lnum < rnum
                if op == "<=":
                    return lnum <= rnum
            return False
    raise ValueError(f"Invalid filter expression: '{expr}'. Expected col==val, col!=val, col>N, col~=regex, col:notnull, or col:isnull.")


def resolve_column_list(spec: Any, headers: List[str], auto_detector: Optional[Any] = None, rows: Optional[List[List[Any]]] = None) -> List[int]:
    if not spec:
        return []
    if isinstance(spec, str):
        items = [x.strip() for x in spec.split(",") if x.strip()]
    elif isinstance(spec, list):
        items = [str(x).strip() for x in spec if str(x).strip()]
    else:
        return []
    if len(items) == 1 and items[0].lower() == "auto" and auto_detector and rows is not None:
        return auto_detector(headers, rows)
    indices = []
    for name in items:
        if name in headers:
            indices.append(headers.index(name))
        else:
            snake = to_snake_case(name)
            if snake in headers:
                indices.append(headers.index(snake))
    return indices


def auto_detect_numeric_cols(headers: List[str], rows: List[List[Any]]) -> List[int]:
    idxs = []
    for c in range(len(headers)):
        non_null = [r[c] for r in rows if not is_null(r[c])]
        if not non_null:
            continue
        hits = 0
        for v in non_null:
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                hits += 1
            else:
                coerced, ok = coerce_number(v)
                if ok and isinstance(coerced, (int, float)):
                    hits += 1
        if hits / len(non_null) >= 0.7:
            idxs.append(c)
    return idxs


def auto_detect_date_cols(headers: List[str], rows: List[List[Any]]) -> List[int]:
    idxs = []
    for c in range(len(headers)):
        non_null = [r[c] for r in rows if not is_null(r[c])]
        if not non_null:
            continue
        hits = 0
        for v in non_null:
            parsed, ok = parse_date_iso(v)
            if ok or (isinstance(parsed, str) and re.match(r"^\d{4}-\d{2}-\d{2}$", parsed)):
                hits += 1
        if hits / len(non_null) >= 0.7:
            idxs.append(c)
    return idxs


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="clean_transform.py",
        description="Deterministic, non-destructive data cleaning & transformation CLI with JSON reconciliation report.",
    )
    p.add_argument("input", help="Input file path (.csv, .tsv, .xlsx, .json, .jsonl, .sqlite/.db)")
    p.add_argument("--output", "-o", help="Output file path. Required unless --in-place is passed.")
    p.add_argument("--in-place", action="store_true", help="Explicitly allow overwriting the input file.")
    p.add_argument("--config", "-c", help="Path to JSON cleaning configuration file.")
    p.add_argument("--sheet", help="Input sheet name (.xlsx) or table name (SQLite).")
    p.add_argument("--output-sheet", help="Output sheet/table name for .xlsx or SQLite (default: cleaned_data).")
    p.add_argument("--encoding", help="Override input encoding.")
    p.add_argument("--delimiter", help="Override input CSV delimiter.")
    p.add_argument("--output-encoding", default=None, help="CSV output encoding (default: utf-8-sig for Excel compatibility).")
    p.add_argument("--trim", action="store_true", help="Trim leading/trailing whitespace from all string cells.")
    p.add_argument("--collapse-spaces", action="store_true", help="Collapse repeated internal whitespace to a single space.")
    p.add_argument("--normalize-columns", action="store_true", help="Normalize column headers to snake_case.")
    p.add_argument("--normalize-persian", action="store_true", help="Normalize Arabic ي/ى/ك -> Persian ی/ک and ۰-۹/٠-٩ -> 0-9.")
    p.add_argument("--date-columns", help="Comma-separated columns (or 'auto') to standardize to ISO-8601 (YYYY-MM-DD).")
    p.add_argument("--numeric-columns", help="Comma-separated columns (or 'auto') to coerce to numeric (strips $, commas, etc.).")
    p.add_argument("--missing-strategy", choices=("none", "drop", "fill", "median", "mode"), default=None, help="Global missing-value strategy.")
    p.add_argument("--fill-value", default=None, help="Fill value when --missing-strategy fill is used.")
    p.add_argument("--deduplicate", action="store_true", help="Remove exact duplicate rows.")
    p.add_argument("--dedup-subset", help="Comma-separated column names for deduplication key.")
    p.add_argument("--dedup-keep", choices=("first", "last"), default=None, help="Which duplicate to keep (default: first).")
    p.add_argument("--audit-dropped", help="Path (.csv or .json) to export dropped rows with _drop_reason.")
    p.add_argument("--select-columns", help="Comma-separated column names to keep in final output.")
    p.add_argument("--rename-columns", help="JSON object mapping old column names to new names.")
    p.add_argument("--filter", dest="filters", action="append", help="Row filter expression (repeatable), e.g. 'total>0' or 'email:notnull'.")
    p.add_argument("--sanitize-formulas", action="store_true", help="Neutralize spreadsheet formula-injection strings by prefixing with single quote.")
    p.add_argument("--report-output", help="Optional file path to save the JSON reconciliation report.")
    return p


def main(argv: Optional[Sequence[str]] = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)

    in_path = Path(args.input).resolve()
    if args.output:
        out_path = Path(args.output).resolve()
    elif args.in_place:
        out_path = in_path
    else:
        emit_error(
            "No output path provided.",
            hint="Pass --output <path> to write a new file, or pass --in-place to explicitly overwrite the input file.",
            code=2,
        )
        return 2

    if out_path == in_path and not args.in_place:
        emit_error(
            f"Refusing to overwrite input file '{in_path}' without --in-place.",
            hint="Choose a different --output path or pass --in-place explicitly.",
            code=2,
        )
        return 2

    cfg: Dict[str, Any] = {}
    if args.config:
        cfg_path = Path(args.config)
        if not cfg_path.exists():
            emit_error(f"Config file not found: {cfg_path}", code=2)
            return 2
        try:
            cfg = json.loads(cfg_path.read_text(encoding="utf-8-sig"))
        except Exception as exc:
            emit_error(f"Invalid JSON config '{cfg_path}': {exc}", code=2)
            return 2

    # Merge config + CLI flags (CLI wins when provided)
    do_trim = bool(args.trim or cfg.get("trim", False))
    do_collapse = bool(args.collapse_spaces or cfg.get("collapse_spaces", False))
    do_norm_cols = bool(args.normalize_columns or cfg.get("normalize_columns", False))
    do_norm_persian = bool(args.normalize_persian or cfg.get("normalize_persian", False))
    do_sanitize = bool(args.sanitize_formulas or cfg.get("sanitize_formulas", False))
    output_encoding = args.output_encoding or cfg.get("output_encoding", "utf-8-sig")

    date_cols_spec = args.date_columns if args.date_columns is not None else cfg.get("date_columns")
    num_cols_spec = args.numeric_columns if args.numeric_columns is not None else cfg.get("numeric_columns")

    missing_cfg = cfg.get("missing", {}) if isinstance(cfg.get("missing"), dict) else {}
    missing_strategy = args.missing_strategy or missing_cfg.get("strategy", "none")
    fill_value = args.fill_value if args.fill_value is not None else missing_cfg.get("fill_value", "")
    missing_col_rules: Dict[str, Dict[str, Any]] = missing_cfg.get("columns", {}) if isinstance(missing_cfg.get("columns"), dict) else {}

    dedup_cfg = cfg.get("deduplicate", {})
    if isinstance(dedup_cfg, bool):
        dedup_enabled = args.deduplicate or dedup_cfg
        dedup_subset_spec = args.dedup_subset
        dedup_keep = args.dedup_keep or "first"
    else:
        dedup_enabled = bool(args.deduplicate or dedup_cfg.get("enabled", False))
        dedup_subset_spec = args.dedup_subset if args.dedup_subset is not None else dedup_cfg.get("subset")
        dedup_keep = args.dedup_keep or dedup_cfg.get("keep", "first")

    rename_map: Dict[str, str] = {}
    if isinstance(cfg.get("rename_columns"), dict):
        rename_map.update(cfg["rename_columns"])
    if args.rename_columns:
        try:
            rename_map.update(json.loads(args.rename_columns))
        except Exception as exc:
            emit_error(f"Invalid --rename-columns JSON: {exc}", code=2)
            return 2

    select_cols_spec = args.select_columns if args.select_columns is not None else cfg.get("select_columns")
    filters = list(cfg.get("filters", [])) if isinstance(cfg.get("filters"), list) else []
    if args.filters:
        filters.extend(args.filters)

    delim = "\t" if args.delimiter == "\\t" else args.delimiter

    try:
        headers, rows, detected_sheet = load_input(in_path, args.sheet, args.encoding, delim)
    except Exception as exc:
        emit_error(f"Failed to read input: {exc}", code=1)
        return 1

    rows_in = len(rows)
    cols_in = len(headers)
    columns_renamed: Dict[str, str] = {}

    # 1. Header normalization & renaming
    if do_norm_cols:
        headers, norm_renames = normalize_headers(headers)
        columns_renamed.update(norm_renames)

    if rename_map:
        new_headers = []
        for h in headers:
            if h in rename_map:
                new_h = str(rename_map[h])
                columns_renamed[h] = new_h
                new_headers.append(new_h)
            else:
                new_headers.append(h)
        headers = new_headers

    # Counters
    persian_cells_normalized = 0
    dates_standardized = 0
    numbers_coerced = 0
    nulls_fixed = 0
    rows_dropped_missing = 0
    duplicates_removed = 0
    rows_filtered_out = 0
    formulas_neutralized = 0
    dropped_audit: List[Dict[str, Any]] = []

    # 2. Cell-level text cleaning & null normalization
    cleaned_rows: List[List[Any]] = []
    for row in rows:
        new_row: List[Any] = []
        for val in row:
            if isinstance(val, str):
                s = val
                if do_norm_persian:
                    s_new = unicodedata.normalize("NFC", s).translate(PERSIAN_CHAR_MAP)
                    if s_new != s:
                        persian_cells_normalized += 1
                    s = s_new
                if do_trim:
                    s = s.strip()
                if do_collapse:
                    s = RE_MULTI_SPACE.sub(" ", s)
                if s.strip().lower() in NULL_TOKENS:
                    new_row.append(None)
                else:
                    new_row.append(s)
            elif is_null(val):
                new_row.append(None)
            else:
                new_row.append(val)
        cleaned_rows.append(new_row)
    rows = cleaned_rows

    # 3. Numeric coercion
    num_col_indices = resolve_column_list(num_cols_spec, headers, auto_detect_numeric_cols, rows)
    for c_idx in num_col_indices:
        for row in rows:
            val, changed = coerce_number(row[c_idx])
            row[c_idx] = val
            if changed:
                numbers_coerced += 1

    # 4. Date standardization
    date_col_indices = resolve_column_list(date_cols_spec, headers, auto_detect_date_cols, rows)
    for c_idx in date_col_indices:
        for row in rows:
            val, changed = parse_date_iso(row[c_idx])
            row[c_idx] = val
            if changed:
                dates_standardized += 1

    # 5. Row filtering
    if filters:
        kept_rows = []
        for row in rows:
            row_dict = dict(zip(headers, row))
            try:
                if all(eval_filter(row_dict, fexpr) for fexpr in filters):
                    kept_rows.append(row)
                else:
                    rows_filtered_out += 1
            except Exception as exc:
                emit_error(str(exc), code=2)
                return 2
        rows = kept_rows

    # 6. Missing value handling (per-column overrides + global)
    # Precompute column stats for median/mode
    col_medians: Dict[int, Any] = {}
    col_modes: Dict[int, Any] = {}
    for c_idx in range(len(headers)):
        non_nulls = [r[c_idx] for r in rows if not is_null(r[c_idx])]
        if non_nulls:
            col_modes[c_idx] = Counter(non_nulls).most_common(1)[0][0]
            nums = []
            for v in non_nulls:
                if isinstance(v, (int, float)) and not isinstance(v, bool):
                    nums.append(float(v))
                else:
                    coerced, ok = coerce_number(v)
                    if ok and isinstance(coerced, (int, float)):
                        nums.append(float(coerced))
            if nums:
                med = statistics.median(nums)
                col_medians[c_idx] = int(med) if med.is_integer() else round(med, 6)

    # Apply per-column missing rules first
    for col_name, rule in missing_col_rules.items():
        if col_name not in headers:
            snake = to_snake_case(col_name)
            if snake in headers:
                col_name = snake
            else:
                continue
        c_idx = headers.index(col_name)
        strat = rule.get("strategy", "none")
        fval = rule.get("fill_value", "")
        if strat == "drop":
            kept = []
            for r in rows:
                if is_null(r[c_idx]):
                    rows_dropped_missing += 1
                    rec = dict(zip(headers, r))
                    rec["_drop_reason"] = f"missing_value:{col_name}"
                    dropped_audit.append(rec)
                else:
                    kept.append(r)
            rows = kept
        elif strat in ("fill", "median", "mode"):
            for r in rows:
                if is_null(r[c_idx]):
                    if strat == "fill":
                        r[c_idx] = fval
                        nulls_fixed += 1
                    elif strat == "median" and c_idx in col_medians:
                        r[c_idx] = col_medians[c_idx]
                        nulls_fixed += 1
                    elif strat == "mode" and c_idx in col_modes:
                        r[c_idx] = col_modes[c_idx]
                        nulls_fixed += 1

    # Apply global missing strategy
    if missing_strategy == "drop":
        kept = []
        for r in rows:
            if any(is_null(v) for v in r):
                rows_dropped_missing += 1
                rec = dict(zip(headers, r))
                rec["_drop_reason"] = "missing_value"
                dropped_audit.append(rec)
            else:
                kept.append(r)
        rows = kept
    elif missing_strategy in ("fill", "median", "mode"):
        for r in rows:
            for c_idx in range(len(headers)):
                if is_null(r[c_idx]):
                    if missing_strategy == "fill":
                        r[c_idx] = fill_value
                        nulls_fixed += 1
                    elif missing_strategy == "median" and c_idx in col_medians:
                        r[c_idx] = col_medians[c_idx]
                        nulls_fixed += 1
                    elif missing_strategy == "mode" and c_idx in col_modes:
                        r[c_idx] = col_modes[c_idx]
                        nulls_fixed += 1

    # 7. Exact deduplication
    if dedup_enabled:
        subset_indices = resolve_column_list(dedup_subset_spec, headers) if dedup_subset_spec else list(range(len(headers)))
        if not subset_indices:
            subset_indices = list(range(len(headers)))

        def row_key(r: List[Any]) -> Tuple[str, ...]:
            return tuple("" if r[i] is None else str(r[i]) for i in subset_indices)

        if dedup_keep == "first":
            seen_keys = set()
            deduped = []
            for r in rows:
                k = row_key(r)
                if k in seen_keys:
                    duplicates_removed += 1
                    rec = dict(zip(headers, r))
                    rec["_drop_reason"] = "duplicate"
                    dropped_audit.append(rec)
                else:
                    seen_keys.add(k)
                    deduped.append(r)
            rows = deduped
        else:
            seen_keys = set()
            deduped_rev = []
            for r in reversed(rows):
                k = row_key(r)
                if k in seen_keys:
                    duplicates_removed += 1
                    rec = dict(zip(headers, r))
                    rec["_drop_reason"] = "duplicate"
                    dropped_audit.append(rec)
                else:
                    seen_keys.add(k)
                    deduped_rev.append(r)
            rows = list(reversed(deduped_rev))

    # 8. Formula injection neutralization
    if do_sanitize:
        for r in rows:
            for c_idx in range(len(r)):
                val, neutralized = sanitize_formula(r[c_idx])
                if neutralized:
                    r[c_idx] = val
                    formulas_neutralized += 1

    # 9. Column selection
    if select_cols_spec:
        sel_indices = resolve_column_list(select_cols_spec, headers)
        if not sel_indices:
            emit_error(f"None of the requested --select-columns matched available headers: {headers}", code=2)
            return 2
        headers = [headers[i] for i in sel_indices]
        rows = [[r[i] for i in sel_indices] for r in rows]

    # 10. Write output & optional audit dropped file
    out_sheet = args.output_sheet or detected_sheet or "cleaned_data"
    try:
        write_output(out_path, headers, rows, output_encoding=output_encoding, sheet_name=out_sheet)
    except Exception as exc:
        emit_error(f"Failed to write output '{out_path}': {exc}", code=1)
        return 1

    audit_path_str: Optional[str] = None
    if args.audit_dropped:
        audit_path = Path(args.audit_dropped)
        audit_path.parent.mkdir(parents=True, exist_ok=True)
        audit_headers = headers + ["_drop_reason"]
        if audit_path.suffix.lower() == ".json":
            audit_path.write_text(json.dumps(dropped_audit, ensure_ascii=False, indent=2), encoding="utf-8")
        else:
            with open(audit_path, "w", encoding="utf-8-sig", newline="") as f:
                writer = csv.DictWriter(f, fieldnames=audit_headers, extrasaction="ignore")
                writer.writeheader()
                for rec in dropped_audit:
                    writer.writerow(rec)
        audit_path_str = str(audit_path)

    report = {
        "status": "ok",
        "input": str(in_path),
        "output": str(out_path),
        "rows_in": rows_in,
        "rows_out": len(rows),
        "columns_in": cols_in,
        "columns_out": len(headers),
        "columns_renamed": columns_renamed,
        "nulls_fixed": nulls_fixed,
        "rows_dropped_missing": rows_dropped_missing,
        "duplicates_removed": duplicates_removed,
        "rows_filtered_out": rows_filtered_out,
        "persian_cells_normalized": persian_cells_normalized,
        "dates_standardized": dates_standardized,
        "numbers_coerced": numbers_coerced,
        "formulas_neutralized": formulas_neutralized,
        "audit_dropped_path": audit_path_str,
    }

    report_json = json.dumps(report, ensure_ascii=False, indent=2)
    if args.report_output:
        rp = Path(args.report_output)
        rp.parent.mkdir(parents=True, exist_ok=True)
        rp.write_text(report_json, encoding="utf-8")
    sys.stdout.write(report_json + "\n")
    return 0


if __name__ == "__main__":
    sys.exit(main())
