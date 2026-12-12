#!/usr/bin/env python3
"""excel_formatter.py - Convert CSV, TSV, JSON/JSONL, SQLite, or raw XLSX into publication-grade .xlsx workbooks.

Features:
- Styled header row, frozen panes (A2), auto-filter, smart capped auto-fit column widths, zebra striping
- Number, currency, percent, and date formats
- Optional RTL worksheet view (--rtl) for Persian/Arabic spreadsheets
- Formula-injection sanitization (--safe-formulas)
- Optional executive Summary/KPI sheet (--summary)
- Multi-sheet support (--all-sheets, --extra-sheet Name=path)
- Uses openpyxl when installed, with a complete pure-stdlib OOXML (.xlsx) engine fallback.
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
import xml.etree.ElementTree as ET
import zipfile
from datetime import datetime, timezone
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

RE_CELL_REF = re.compile(r"^([A-Za-z]+)(\d+)$")
RE_INT = re.compile(r"^[+-]?\d+$")
RE_FLOAT = re.compile(r"^[+-]?(?:\d+\.\d*|\.\d+|\d+)(?:[eE][+-]?\d+)?$")
RE_ISO_DATE = re.compile(r"^\d{4}-\d{2}-\d{2}$")
RE_WIDE_CHAR = re.compile(r"[\u0600-\u06FF\u4E00-\u9FFF]")
FORMULA_TRIGGERS = ("=", "+", "-", "@", "\t", "\r")
NULL_TOKENS = {"", "null", "none", "nan", "na", "n/a", "nil"}


def emit_error(message: str, hint: Optional[str] = None, code: int = 1) -> None:
    payload: Dict[str, Any] = {"status": "error", "error": message}
    if hint:
        payload["hint"] = hint
    sys.stderr.write(json.dumps(payload, ensure_ascii=False) + "\n")
    sys.exit(code)


def sanitize_sheet_title(name: str, existing: set) -> str:
    clean = re.sub(r"[\[\]:*?/\\]", "_", name).strip() or "Sheet"
    clean = clean[:31]
    base = clean
    i = 2
    while clean in existing:
        suffix = f"_{i}"
        clean = base[: 31 - len(suffix)] + suffix
        i += 1
    existing.add(clean)
    return clean


def index_to_col_letters(idx: int) -> str:
    res = []
    n = idx + 1
    while n > 0:
        n, rem = divmod(n - 1, 26)
        res.append(chr(ord("A") + rem))
    return "".join(reversed(res))


def col_letters_to_index(letters: str) -> int:
    idx = 0
    for ch in letters.upper():
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx - 1


def detect_encoding(raw: bytes) -> str:
    if raw.startswith(b"\xef\xbb\xbf"):
        return "utf-8-sig"
    for enc in ("utf-8", "cp1256", "cp1252", "latin-1"):
        try:
            raw.decode(enc)
            return enc
        except UnicodeDecodeError:
            continue
    return "latin-1"


def detect_delimiter(sample: str, ext: str) -> str:
    if ext == ".tsv":
        return "\t"
    lines = [ln for ln in sample.splitlines() if ln.strip()][:20]
    if not lines:
        return ","
    try:
        return csv.Sniffer().sniff("\n".join(lines), delimiters=",;\t|").delimiter
    except csv.Error:
        return ","


def read_xlsx_all_stdlib(path: Path) -> List[Tuple[str, List[str], List[List[Any]]]]:
    result: List[Tuple[str, List[str], List[List[Any]]]] = []
    with zipfile.ZipFile(path, "r") as zf:
        names = set(zf.namelist())
        shared_strings: List[str] = []
        if "xl/sharedStrings.xml" in names:
            ss_root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
            for si in ss_root.iter():
                if si.tag.endswith("}si") or si.tag == "si":
                    shared_strings.append("".join(e.text for e in si.iter() if (e.tag.endswith("}t") or e.tag == "t") and e.text))

        rel_map: Dict[str, str] = {}
        if "xl/_rels/workbook.xml.rels" in names:
            for rel in ET.fromstring(zf.read("xl/_rels/workbook.xml.rels")):
                rid = rel.attrib.get("Id", "")
                tgt = rel.attrib.get("Target", "")
                if rid and tgt:
                    if not tgt.startswith("xl/"):
                        tgt = "xl/" + tgt.lstrip("/")
                    rel_map[rid] = tgt

        wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
        sheets: List[Tuple[str, str]] = []
        for elem in wb_root.iter():
            if elem.tag.endswith("}sheet") or elem.tag == "sheet":
                sname = elem.attrib.get("name", "Sheet1")
                rid = next((v for k, v in elem.attrib.items() if k.endswith("}id") or k == "r:id"), None)
                tgt = rel_map.get(rid or "", f"xl/worksheets/sheet{len(sheets) + 1}.xml")
                sheets.append((sname, tgt))

        for sname, tgt in sheets:
            if tgt not in names:
                continue
            ws_root = ET.fromstring(zf.read(tgt))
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
                    m = RE_CELL_REF.match(c_elem.attrib.get("r", ""))
                    col_idx = col_letters_to_index(m.group(1)) if m else seq_col
                    seq_col = col_idx + 1
                    max_col = max(max_col, col_idx + 1)
                    ctype = c_elem.attrib.get("t", "")
                    val: Any = None
                    if ctype == "inlineStr":
                        val = "".join(e.text for e in c_elem.iter() if (e.tag.endswith("}t") or e.tag == "t") and e.text)
                    else:
                        vtext = next((ch.text for ch in c_elem if ch.tag.endswith("}v") or ch.tag == "v"), None)
                        if vtext is not None:
                            if ctype == "s":
                                idx = int(vtext)
                                val = shared_strings[idx] if 0 <= idx < len(shared_strings) else ""
                            elif ctype == "b":
                                val = vtext == "1"
                            elif ctype in ("str", "e"):
                                val = vtext
                            else:
                                try:
                                    fv = float(vtext)
                                    val = int(fv) if fv.is_integer() and "." not in vtext else fv
                                except ValueError:
                                    val = vtext
                    row_dict[col_idx] = val
                if row_dict:
                    raw_rows.append([row_dict.get(i, None) for i in range(max_col)])
            if not raw_rows:
                result.append((sname, [], []))
            else:
                width = max(len(r) for r in raw_rows)
                headers = [("" if h is None else str(h)) for h in (raw_rows[0] + [None] * (width - len(raw_rows[0])))]
                rows = [r + [None] * (width - len(r)) for r in raw_rows[1:]]
                result.append((sname, headers, rows))
    return result


def load_source_sheets(
    path: Path,
    input_sheet: Optional[str] = None,
    query: Optional[str] = None,
    all_sheets: bool = False,
    default_sheet_name: str = "Data",
) -> List[Tuple[str, List[str], List[List[Any]]]]:
    if not path.exists():
        raise FileNotFoundError(f"Input file not found: {path}")
    ext = path.suffix.lower()

    if ext in (".csv", ".tsv", ".txt"):
        raw = path.read_bytes()
        text = raw.decode(detect_encoding(raw), errors="replace")
        delim = detect_delimiter(text[:8192], ext)
        rows_all = list(csv.reader(io.StringIO(text), delimiter=delim))
        if not rows_all:
            return [(default_sheet_name, [], [])]
        headers = [str(h).lstrip("\ufeff") for h in rows_all[0]]
        width = len(headers)
        rows = [(r + [None] * (width - len(r)))[:width] for r in rows_all[1:]]
        return [(default_sheet_name, headers, rows)]

    if ext in (".json", ".jsonl", ".ndjson"):
        raw = path.read_bytes()
        text = raw.decode(detect_encoding(raw), errors="replace").strip()
        records: List[Dict[str, Any]] = []
        if ext in (".jsonl", ".ndjson") or (text and not text.startswith("[") and "\n" in text):
            for ln in text.splitlines():
                if ln.strip():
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
        rows = [[json.dumps(rec.get(h), ensure_ascii=False) if isinstance(rec.get(h), (dict, list)) else rec.get(h) for h in headers] for rec in records]
        return [(default_sheet_name, headers, rows)]

    if ext == ".xlsx":
        sheets = read_xlsx_all_stdlib(path)
        if not sheets:
            return [(default_sheet_name, [], [])]
        if all_sheets:
            return sheets
        if input_sheet:
            matched = [s for s in sheets if s[0] == input_sheet]
            if not matched:
                raise ValueError(f"Sheet '{input_sheet}' not found. Available: {[s[0] for s in sheets]}")
            return matched
        return [(default_sheet_name if default_sheet_name != "Data" else sheets[0][0], sheets[0][1], sheets[0][2])]

    if ext in (".sqlite", ".db", ".sqlite3"):
        conn = sqlite3.connect(f"file:{path.as_posix()}?mode=ro", uri=True)
        try:
            cur = conn.cursor()
            if query:
                cur.execute(query)
                headers = [d[0] for d in cur.description] if cur.description else []
                rows = [list(r) for r in cur.fetchall()]
                return [(default_sheet_name, headers, rows)]
            cur.execute("SELECT name FROM sqlite_master WHERE type IN ('table','view') AND name NOT LIKE 'sqlite_%' ORDER BY name")
            tables = [r[0] for r in cur.fetchall()]
            if not tables:
                return [(default_sheet_name, [], [])]
            target_tables = tables if all_sheets else ([input_sheet] if input_sheet else [tables[0]])
            out_sheets = []
            for tbl in target_tables:
                if tbl not in tables:
                    raise ValueError(f"Table '{tbl}' not found. Available: {tables}")
                cur.execute(f'SELECT * FROM "{tbl.replace(chr(34), chr(34)*2)}"')
                headers = [d[0] for d in cur.description] if cur.description else []
                rows = [list(r) for r in cur.fetchall()]
                sname = tbl if (all_sheets or default_sheet_name == "Data") else default_sheet_name
                out_sheets.append((sname, headers, rows))
            return out_sheets
        finally:
            conn.close()

    raise ValueError(f"Unsupported input format: {ext}")


def coerce_cell_typed(val: Any) -> Any:
    if val is None or isinstance(val, (bool, int, float)):
        return val
    s = str(val).strip()
    if not s or s.lower() in NULL_TOKENS:
        return None
    if RE_INT.match(s):
        try:
            return int(s)
        except ValueError:
            return s
    if RE_FLOAT.match(s):
        try:
            f = float(s)
            return f if not (math.isnan(f) or math.isinf(f)) else s
        except ValueError:
            return s
    return s


def sanitize_formula_cell(val: Any) -> Tuple[Any, bool]:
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


def infer_column_kinds(
    headers: List[str],
    rows: List[List[Any]],
    currency_cols: set,
    percent_cols: set,
    date_cols: set,
) -> List[str]:
    kinds: List[str] = []
    for c_idx, h in enumerate(headers):
        hl = h.lower()
        if h in currency_cols or hl in currency_cols:
            kinds.append("currency")
            continue
        if h in percent_cols or hl in percent_cols:
            kinds.append("percent")
            continue
        if h in date_cols or hl in date_cols:
            kinds.append("date")
            continue

        non_null = [r[c_idx] for r in rows if c_idx < len(r) and r[c_idx] is not None and r[c_idx] != ""]
        if not non_null:
            kinds.append("text")
            continue
        if all(isinstance(v, int) and not isinstance(v, bool) for v in non_null):
            kinds.append("int")
        elif all(isinstance(v, (int, float)) and not isinstance(v, bool) for v in non_null):
            kinds.append("float")
        elif all(isinstance(v, str) and RE_ISO_DATE.match(v.strip()) for v in non_null):
            kinds.append("date")
        else:
            kinds.append("text")
    return kinds


def display_width(val: Any) -> float:
    if val is None:
        return 0.0
    s = str(val)
    w = 0.0
    for ch in s:
        w += 1.25 if RE_WIDE_CHAR.match(ch) else 1.0
    return w


def compute_col_widths(headers: List[str], rows: List[List[Any]]) -> List[float]:
    widths: List[float] = []
    for c_idx, h in enumerate(headers):
        max_w = display_width(h) + 4.0
        for r in rows[:1000]:
            if c_idx < len(r):
                max_w = max(max_w, display_width(r[c_idx]) + 3.0)
        widths.append(round(max(10.0, min(50.0, max_w)), 2))
    return widths


def build_summary_sheet(
    source_label: str,
    sheets_data: List[Tuple[str, List[str], List[List[Any]]]],
    rtl: bool,
    safe_formulas: bool,
) -> Tuple[str, List[str], List[List[Any]]]:
    total_rows = sum(len(rows) for _, _, rows in sheets_data)
    headers = ["Sheet", "Column", "Type", "Non-Null", "Nulls", "Distinct", "Min", "Max", "Mean", "Sum"]
    rows: List[List[Any]] = [
        ["__META__", "Source", source_label, "", "", "", "", "", "", ""],
        ["__META__", "Generated (UTC)", datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S"), "", "", "", "", "", "", ""],
        ["__META__", "Total Data Sheets", len(sheets_data), "", "", "", "", "", "", ""],
        ["__META__", "Total Data Rows", total_rows, "", "", "", "", "", "", ""],
        ["__META__", "RTL / Safe Formulas", f"rtl={rtl}, safe_formulas={safe_formulas}", "", "", "", "", "", "", ""],
    ]
    for sname, hdrs, srows in sheets_data:
        for c_idx, col in enumerate(hdrs):
            vals = [r[c_idx] for r in srows if c_idx < len(r)]
            non_null = [v for v in vals if v is not None and v != ""]
            null_cnt = len(vals) - len(non_null)
            distinct_cnt = len(set(str(v) for v in non_null))
            nums = [float(v) for v in non_null if isinstance(v, (int, float)) and not isinstance(v, bool)]
            if nums and len(nums) == len(non_null):
                ctype = "integer" if all(isinstance(v, int) for v in non_null) else "numeric"
                rows.append(
                    [
                        sname,
                        col,
                        ctype,
                        len(non_null),
                        null_cnt,
                        distinct_cnt,
                        round(min(nums), 4),
                        round(max(nums), 4),
                        round(statistics.mean(nums), 4),
                        round(sum(nums), 4),
                    ]
                )
            else:
                ctype = "empty" if not non_null else "text"
                rows.append([sname, col, ctype, len(non_null), null_cnt, distinct_cnt, "-", "-", "-", "-"])
    return "Summary", headers, rows


def build_styles_xml(header_hex: str, currency_symbol: str) -> str:
    hdr = header_hex.lstrip("#").upper()
    if len(hdr) != 6 or not re.match(r"^[0-9A-F]{6}$", hdr):
        hdr = "1F4E78"
    curr_fmt = xml_escape(f'"{currency_symbol}"#,##0.00;("{currency_symbol}"#,##0.00);"-"', {'"': "&quot;"})
    # Style indices (cellXfs):
    # 0: default
    # 1: header (bold white on hdr fill, thin border, wrap)
    # 2: body text normal
    # 3: body text zebra
    # 4: int normal (#,##0)
    # 5: int zebra
    # 6: float normal (#,##0.00)
    # 7: float zebra
    # 8: currency normal
    # 9: currency zebra
    # 10: percent normal (0.0%)
    # 11: percent zebra
    # 12: date normal (yyyy-mm-dd)
    # 13: date zebra
    return f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="3">
    <numFmt numFmtId="164" formatCode="{curr_fmt}"/>
    <numFmt numFmtId="165" formatCode="yyyy-mm-dd"/>
    <numFmt numFmtId="166" formatCode="0.0%"/>
  </numFmts>
  <fonts count="2">
    <font><sz val="10"/><color rgb="FF1F2937"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>
  </fonts>
  <fills count="4">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF{hdr}"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFF2F6FC"/><bgColor indexed="64"/></patternFill></fill>
  </fills>
  <borders count="2">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border>
      <left style="thin"><color rgb="FFD9E1F2"/></left>
      <right style="thin"><color rgb="FFD9E1F2"/></right>
      <top style="thin"><color rgb="FFD9E1F2"/></top>
      <bottom style="thin"><color rgb="FFD9E1F2"/></bottom>
      <diagonal/>
    </border>
  </borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="14">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>
    <xf numFmtId="0" fontId="0" fillId="3" borderId="1" xfId="0" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>
    <xf numFmtId="3" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" horizontal="right"/></xf>
    <xf numFmtId="3" fontId="0" fillId="3" borderId="1" xfId="0" applyNumberFormat="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" horizontal="right"/></xf>
    <xf numFmtId="4" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" horizontal="right"/></xf>
    <xf numFmtId="4" fontId="0" fillId="3" borderId="1" xfId="0" applyNumberFormat="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" horizontal="right"/></xf>
    <xf numFmtId="164" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" horizontal="right"/></xf>
    <xf numFmtId="164" fontId="0" fillId="3" borderId="1" xfId="0" applyNumberFormat="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" horizontal="right"/></xf>
    <xf numFmtId="166" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" horizontal="right"/></xf>
    <xf numFmtId="166" fontId="0" fillId="3" borderId="1" xfId="0" applyNumberFormat="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" horizontal="right"/></xf>
    <xf numFmtId="165" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" horizontal="center"/></xf>
    <xf numFmtId="165" fontId="0" fillId="3" borderId="1" xfId="0" applyNumberFormat="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" horizontal="center"/></xf>
  </cellXfs>
</styleSheet>'''


def style_id_for(kind: str, is_zebra: bool) -> int:
    z = 1 if is_zebra else 0
    if kind == "int":
        return 4 + z
    if kind == "float":
        return 6 + z
    if kind == "currency":
        return 8 + z
    if kind == "percent":
        return 10 + z
    if kind == "date":
        return 12 + z
    return 2 + z


def write_workbook_stdlib(
    out_path: Path,
    sheets: List[Tuple[str, List[str], List[List[Any]], List[str]]],
    rtl: bool,
    freeze: bool,
    autofilter: bool,
    zebra: bool,
    header_color: str,
    currency_symbol: str,
) -> None:
    shared_strings: List[str] = []
    ss_map: Dict[str, int] = {}

    def get_ss(s: str) -> int:
        if s not in ss_map:
            ss_map[s] = len(shared_strings)
            shared_strings.append(s)
        return ss_map[s]

    sheet_xmls: List[Tuple[str, str]] = []
    for idx, (sname, headers, rows, kinds) in enumerate(sheets, start=1):
        widths = compute_col_widths(headers, rows)
        rtl_attr = ' rightToLeft="1"' if rtl else ""
        tab_attr = ' tabSelected="1"' if idx == 1 else ""
        pane_xml = '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>' if freeze and headers else ""

        parts = [
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
            '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">',
            f'<sheetViews><sheetView{tab_attr} workbookViewId="0"{rtl_attr}>{pane_xml}</sheetView></sheetViews>',
            '<sheetFormatPr defaultRowHeight="18"/>',
        ]
        if widths:
            cols_xml = "".join(f'<col min="{i}" max="{i}" width="{w}" customWidth="1"/>' for i, w in enumerate(widths, start=1))
            parts.append(f"<cols>{cols_xml}</cols>")

        parts.append("<sheetData>")
        # Header row
        if headers:
            h_cells = []
            for c_idx, h in enumerate(headers):
                ref = f"{index_to_col_letters(c_idx)}1"
                h_cells.append(f'<c r="{ref}" s="1" t="s"><v>{get_ss(str(h))}</v></c>')
            parts.append(f'<row r="1" ht="24" customHeight="1">{"".join(h_cells)}</row>')

        # Data rows
        for r_offset, row in enumerate(rows, start=2):
            is_z = zebra and (r_offset % 2 == 1)
            r_cells = []
            for c_idx in range(len(headers)):
                val = row[c_idx] if c_idx < len(row) else None
                ref = f"{index_to_col_letters(c_idx)}{r_offset}"
                kind = kinds[c_idx] if c_idx < len(kinds) else "text"
                sid = style_id_for(kind, is_z)
                if val is None or val == "":
                    r_cells.append(f'<c r="{ref}" s="{sid}"/>')
                elif isinstance(val, bool):
                    r_cells.append(f'<c r="{ref}" s="{sid}" t="b"><v>{1 if val else 0}</v></c>')
                elif isinstance(val, (int, float)) and not (isinstance(val, float) and (math.isnan(val) or math.isinf(val))):
                    r_cells.append(f'<c r="{ref}" s="{sid}"><v>{val}</v></c>')
                else:
                    r_cells.append(f'<c r="{ref}" s="{sid}" t="s"><v>{get_ss(str(val))}</v></c>')
            parts.append(f'<row r="{r_offset}">{"".join(r_cells)}</row>')

        parts.append("</sheetData>")
        if autofilter and headers:
            last_col = index_to_col_letters(len(headers) - 1)
            last_row = max(1, len(rows) + 1)
            parts.append(f'<autoFilter ref="A1:{last_col}{last_row}"/>')
        parts.append("</worksheet>")
        sheet_xmls.append((sname, "\n".join(parts)))

    ct_overrides = [
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>',
        '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>',
    ]
    wb_sheets_xml = []
    wb_rels_xml = []
    for i, (sname, _) in enumerate(sheet_xmls, start=1):
        ct_overrides.append(
            f'<Override PartName="/xl/worksheets/sheet{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        )
        safe_sname_xml = xml_escape(sname, {'"': "&quot;"})
        wb_sheets_xml.append(f'<sheet name="{safe_sname_xml}" sheetId="{i}" r:id="rId{i}"/>')
        wb_rels_xml.append(
            f'<Relationship Id="rId{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{i}.xml"/>'
        )

    rid_styles = len(sheet_xmls) + 1
    rid_ss = len(sheet_xmls) + 2
    wb_rels_xml.append(
        f'<Relationship Id="rId{rid_styles}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
    )
    wb_rels_xml.append(
        f'<Relationship Id="rId{rid_ss}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>'
    )

    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        + "".join(ct_overrides)
        + "</Types>"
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
        f'<sheets>{"".join(wb_sheets_xml)}</sheets></workbook>'
    )
    wb_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        + "".join(wb_rels_xml)
        + "</Relationships>"
    )
    ss_items = "".join(f'<si><t xml:space="preserve">{xml_escape(s)}</t></si>' for s in shared_strings)
    ss_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="{len(shared_strings)}" uniqueCount="{len(shared_strings)}">'
        f"{ss_items}</sst>"
    )
    styles_xml = build_styles_xml(header_color, currency_symbol)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(out_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types.encode("utf-8"))
        zf.writestr("_rels/.rels", root_rels.encode("utf-8"))
        zf.writestr("xl/workbook.xml", wb_xml.encode("utf-8"))
        zf.writestr("xl/_rels/workbook.xml.rels", wb_rels.encode("utf-8"))
        zf.writestr("xl/styles.xml", styles_xml.encode("utf-8"))
        zf.writestr("xl/sharedStrings.xml", ss_xml.encode("utf-8"))
        for i, (_, sxml) in enumerate(sheet_xmls, start=1):
            zf.writestr(f"xl/worksheets/sheet{i}.xml", sxml.encode("utf-8"))


def write_workbook_openpyxl(
    out_path: Path,
    sheets: List[Tuple[str, List[str], List[List[Any]], List[str]]],
    rtl: bool,
    freeze: bool,
    autofilter: bool,
    zebra: bool,
    header_color: str,
    currency_symbol: str,
) -> None:
    import openpyxl  # type: ignore
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side  # type: ignore

    hdr = header_color.lstrip("#").upper()
    if len(hdr) != 6 or not re.match(r"^[0-9A-F]{6}$", hdr):
        hdr = "1F4E78"

    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color=hdr, end_color=hdr, fill_type="solid")
    zebra_fill = PatternFill(start_color="F2F6FC", end_color="F2F6FC", fill_type="solid")
    thin = Side(border_style="thin", color="D9E1F2")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    fmt_map = {
        "int": "#,##0",
        "float": "#,##0.00",
        "currency": f'"{currency_symbol}"#,##0.00;("{currency_symbol}"#,##0.00);"-"',
        "percent": "0.0%",
        "date": "yyyy-mm-dd",
    }

    for sname, headers, rows, kinds in sheets:
        ws = wb.create_sheet(title=sname)
        if rtl:
            ws.views.sheetView[0].rightToLeft = True
        if headers:
            ws.append(headers)
            ws.row_dimensions[1].height = 24
            for c_idx in range(1, len(headers) + 1):
                cell = ws.cell(row=1, column=c_idx)
                cell.font = header_font
                cell.fill = header_fill
                cell.border = border
                cell.alignment = Alignment(vertical="center", wrap_text=True)

        for r_idx, row in enumerate(rows, start=2):
            ws.append(row)
            is_z = zebra and (r_idx % 2 == 1)
            for c_idx in range(1, len(headers) + 1):
                cell = ws.cell(row=r_idx, column=c_idx)
                cell.border = border
                if is_z:
                    cell.fill = zebra_fill
                kind = kinds[c_idx - 1] if c_idx - 1 < len(kinds) else "text"
                if kind in fmt_map:
                    cell.number_format = fmt_map[kind]

        widths = compute_col_widths(headers, rows)
        for c_idx, w in enumerate(widths, start=1):
            ws.column_dimensions[index_to_col_letters(c_idx - 1)].width = w

        if freeze and headers:
            ws.freeze_panes = "A2"
        if autofilter and headers:
            ws.auto_filter.ref = f"A1:{index_to_col_letters(len(headers) - 1)}{max(1, len(rows) + 1)}"

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="excel_formatter.py",
        description="Convert CSV, TSV, JSON/JSONL, SQLite, or raw XLSX into a styled, publication-grade .xlsx workbook.",
    )
    p.add_argument("input", help="Primary input file (.csv, .tsv, .json, .jsonl, .xlsx, .sqlite/.db)")
    p.add_argument("--output", "-o", required=True, help="Output .xlsx file path.")
    p.add_argument("--sheet-name", default="Data", help="Worksheet name for primary input (default: Data).")
    p.add_argument("--input-sheet", help="Input sheet name (for .xlsx) or table name (for SQLite).")
    p.add_argument("--query", help="SQL SELECT query when input is a SQLite database.")
    p.add_argument("--all-sheets", action="store_true", help="Include all sheets (.xlsx) or tables (SQLite).")
    p.add_argument("--extra-sheet", action="append", default=[], help="Additional sheet as 'SheetName=path/to/file' (repeatable).")
    p.add_argument("--rtl", action="store_true", help="Enable Right-to-Left (RTL) sheet view for Persian/Arabic data.")
    p.add_argument("--safe-formulas", action="store_true", help="Neutralize formula-injection strings (=, +, -, @, tab, cr) with leading quote.")
    p.add_argument("--summary", action="store_true", help="Add an executive Summary KPI sheet as the first worksheet.")
    p.add_argument("--no-zebra", action="store_true", help="Disable zebra row striping.")
    p.add_argument("--no-freeze", action="store_true", help="Disable frozen header row (A2).")
    p.add_argument("--no-autofilter", action="store_true", help="Disable header auto-filter.")
    p.add_argument("--currency-columns", default="", help="Comma-separated column names to format as currency.")
    p.add_argument("--currency-symbol", default="$", help="Currency symbol for currency columns (default: $).")
    p.add_argument("--percent-columns", default="", help="Comma-separated column names to format as percentage.")
    p.add_argument("--date-columns", default="", help="Comma-separated column names to format as yyyy-mm-dd.")
    p.add_argument("--header-color", default="1F4E78", help="Hex RGB color for header fill (default: 1F4E78).")
    p.add_argument("--engine", choices=("auto", "openpyxl", "stdlib"), default="auto", help="Excel writer engine (default: auto).")
    return p


def main(argv: Optional[Sequence[str]] = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)

    out_path = Path(args.output)
    if out_path.suffix.lower() != ".xlsx":
        emit_error(f"Output path must end with .xlsx, got '{out_path}'", code=2)
        return 2

    currency_cols = {c.strip().lower() for c in args.currency_columns.split(",") if c.strip()}
    percent_cols = {c.strip().lower() for c in args.percent_columns.split(",") if c.strip()}
    date_cols = {c.strip().lower() for c in args.date_columns.split(",") if c.strip()}

    try:
        raw_sheets = load_source_sheets(
            Path(args.input),
            input_sheet=args.input_sheet,
            query=args.query,
            all_sheets=args.all_sheets,
            default_sheet_name=args.sheet_name,
        )
        for spec in args.extra_sheet:
            if "=" not in spec:
                raise ValueError(f"Invalid --extra-sheet '{spec}'. Expected format: SheetName=path/to/file")
            es_name, es_path = spec.split("=", 1)
            raw_sheets.extend(load_source_sheets(Path(es_path.strip()), default_sheet_name=es_name.strip()))
    except Exception as exc:
        emit_error(f"Failed to load input data: {exc}", code=1)
        return 1

    # Type coercion & optional formula sanitization
    formulas_neutralized = 0
    processed_data_sheets: List[Tuple[str, List[str], List[List[Any]]]] = []
    used_names: set = set()
    if args.summary:
        used_names.add("Summary")

    for sname, headers, rows in raw_sheets:
        safe_name = sanitize_sheet_title(sname, used_names)
        new_rows: List[List[Any]] = []
        for row in rows:
            new_row = []
            for val in row:
                cv = coerce_cell_typed(val)
                if args.safe_formulas:
                    cv, neutralized = sanitize_formula_cell(cv)
                    if neutralized:
                        formulas_neutralized += 1
                new_row.append(cv)
            new_rows.append(new_row)
        processed_data_sheets.append((safe_name, headers, new_rows))

    final_sheets: List[Tuple[str, List[str], List[List[Any]], List[str]]] = []
    if args.summary:
        sum_name, sum_hdrs, sum_rows = build_summary_sheet(
            str(Path(args.input).name),
            processed_data_sheets,
            rtl=args.rtl,
            safe_formulas=args.safe_formulas,
        )
        sum_kinds = infer_column_kinds(sum_hdrs, sum_rows, set(), set(), set())
        final_sheets.append((sum_name, sum_hdrs, sum_rows, sum_kinds))

    for sname, headers, rows in processed_data_sheets:
        kinds = infer_column_kinds(headers, rows, currency_cols, percent_cols, date_cols)
        final_sheets.append((sname, headers, rows, kinds))

    # Choose engine
    engine_used = "stdlib"
    if args.engine == "openpyxl":
        try:
            import openpyxl  # noqa: F401
            engine_used = "openpyxl"
        except ImportError:
            emit_error(
                "openpyxl is not installed.",
                hint="Install with `pip install openpyxl` or use `--engine auto` (uses built-in pure-stdlib OOXML engine).",
                code=1,
            )
            return 1
    elif args.engine == "auto":
        try:
            import openpyxl  # noqa: F401
            engine_used = "openpyxl"
        except ImportError:
            engine_used = "stdlib"

    try:
        if engine_used == "openpyxl":
            write_workbook_openpyxl(
                out_path,
                final_sheets,
                rtl=args.rtl,
                freeze=not args.no_freeze,
                autofilter=not args.no_autofilter,
                zebra=not args.no_zebra,
                header_color=args.header_color,
                currency_symbol=args.currency_symbol,
            )
        else:
            write_workbook_stdlib(
                out_path,
                final_sheets,
                rtl=args.rtl,
                freeze=not args.no_freeze,
                autofilter=not args.no_autofilter,
                zebra=not args.no_zebra,
                header_color=args.header_color,
                currency_symbol=args.currency_symbol,
            )
    except Exception as exc:
        emit_error(f"Failed to write workbook '{out_path}': {exc}", code=1)
        return 1

    result = {
        "status": "ok",
        "engine": engine_used,
        "output": str(out_path.resolve()),
        "sheets": [{"name": s[0], "rows": len(s[2]), "columns": len(s[1])} for s in final_sheets],
        "total_data_rows": sum(len(s[2]) for s in processed_data_sheets),
        "summary_sheet": bool(args.summary),
        "rtl": bool(args.rtl),
        "freeze_panes": not args.no_freeze,
        "auto_filter": not args.no_autofilter,
        "zebra_striping": not args.no_zebra,
        "formulas_neutralized": formulas_neutralized,
    }
    sys.stdout.write(json.dumps(result, ensure_ascii=False, indent=2) + "\n")
    return 0


if __name__ == "__main__":
    sys.exit(main())
