#!/usr/bin/env python3
"""db_bridge.py - Bidirectional bridge between CSV/XLSX/JSON and SQLite, plus SQL DDL generation & DB validation.

Subcommands:
  inspect  - Inspect SQLite schema, tables, row counts, indexes, and foreign keys
  import   - Import CSV, TSV, XLSX, or JSON/JSONL into SQLite (replace, append, or upsert) with type inference
  query    - Execute read-only SQL (by default) and export results to JSON, CSV, XLSX, or Markdown
  ddl      - Generate normalized CREATE TABLE DDL for sqlite, postgres, or mysql
  validate - Validate PK uniqueness, NOT NULL constraints, foreign key integrity, and DB integrity
"""

from __future__ import annotations

import argparse
import csv
import io
import json
import math
import re
import sqlite3
import sys
import unicodedata
import xml.etree.ElementTree as ET
import zipfile
from collections import Counter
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

NULL_TOKENS = {"", "null", "none", "nan", "na", "n/a", "nil"}
RE_INT = re.compile(r"^[+-]?\d+$")
RE_FLOAT = re.compile(r"^[+-]?(?:\d+\.\d*|\.\d+|\d+)(?:[eE][+-]?\d+)?$")
RE_ISO_DATE = re.compile(r"^\d{4}-\d{2}-\d{2}$")
RE_CELL_REF = re.compile(r"^([A-Za-z]+)(\d+)$")
WRITE_SQL_KEYWORDS = re.compile(
    r"\b(INSERT|UPDATE|DELETE|DROP|ALTER|CREATE|REPLACE|ATTACH|DETACH|VACUUM|REINDEX|BEGIN|COMMIT|ROLLBACK)\b",
    re.IGNORECASE,
)


def emit_error(message: str, hint: Optional[str] = None, code: int = 1) -> None:
    payload: Dict[str, Any] = {"status": "error", "error": message}
    if hint:
        payload["hint"] = hint
    sys.stderr.write(json.dumps(payload, ensure_ascii=False) + "\n")
    sys.exit(code)


def quote_ident(name: str, dialect: str = "sqlite") -> str:
    if dialect == "mysql":
        return "`" + name.replace("`", "``") + "`"
    return '"' + name.replace('"', '""') + '"'


def to_snake_case(name: str) -> str:
    s = unicodedata.normalize("NFC", name.lstrip("\ufeff")).strip()
    s = re.sub(r"([a-z0-9])([A-Z])", r"\1_\2", s)
    s = re.sub(r"[^\w\u0600-\u06FF]+", "_", s, flags=re.UNICODE)
    s = re.sub(r"_+", "_", s).strip("_").lower()
    return s or "column"


def normalize_headers(headers: List[str]) -> List[str]:
    seen: Counter[str] = Counter()
    out: List[str] = []
    for idx, h in enumerate(headers):
        base = to_snake_case(h)
        if base == "column" and not h.strip():
            base = f"column_{idx + 1}"
        seen[base] += 1
        out.append(base if seen[base] == 1 else f"{base}_{seen[base]}")
    return out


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


def read_xlsx_stdlib(path: Path, sheet_name: Optional[str] = None) -> Tuple[List[str], List[List[Any]]]:
    with zipfile.ZipFile(path, "r") as zf:
        names = set(zf.namelist())
        shared_strings: List[str] = []
        if "xl/sharedStrings.xml" in names:
            for si in ET.fromstring(zf.read("xl/sharedStrings.xml")).iter():
                if si.tag.endswith("}si") or si.tag == "si":
                    shared_strings.append("".join(e.text for e in si.iter() if (e.tag.endswith("}t") or e.tag == "t") and e.text))

        rel_map: Dict[str, str] = {}
        if "xl/_rels/workbook.xml.rels" in names:
            for rel in ET.fromstring(zf.read("xl/_rels/workbook.xml.rels")):
                rid, tgt = rel.attrib.get("Id", ""), rel.attrib.get("Target", "")
                if rid and tgt:
                    if not tgt.startswith("xl/"):
                        tgt = "xl/" + tgt.lstrip("/")
                    rel_map[rid] = tgt

        sheets: List[Tuple[str, str]] = []
        for elem in ET.fromstring(zf.read("xl/workbook.xml")).iter():
            if elem.tag.endswith("}sheet") or elem.tag == "sheet":
                sname = elem.attrib.get("name", "Sheet1")
                rid = next((v for k, v in elem.attrib.items() if k.endswith("}id") or k == "r:id"), None)
                sheets.append((sname, rel_map.get(rid or "", f"xl/worksheets/sheet{len(sheets) + 1}.xml")))

        if not sheets:
            raise ValueError("No worksheets found in .xlsx file")
        if sheet_name:
            matched = [s for s in sheets if s[0] == sheet_name]
            if not matched:
                raise ValueError(f"Sheet '{sheet_name}' not found. Available: {[s[0] for s in sheets]}")
            target = matched[0][1]
        else:
            target = sheets[0][1]

        raw_rows: List[List[Any]] = []
        max_col = 0
        for row_elem in ET.fromstring(zf.read(target)).iter():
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
            return [], []
        width = max(len(r) for r in raw_rows)
        headers = [("" if h is None else str(h)) for h in (raw_rows[0] + [None] * (width - len(raw_rows[0])))]
        rows = [r + [None] * (width - len(r)) for r in raw_rows[1:]]
        return headers, rows


def write_xlsx_stdlib(path: Path, headers: List[str], rows: List[List[Any]], sheet_name: str = "QueryResult") -> None:
    safe_sheet = re.sub(r"[\[\]:*?/\\]", "_", sheet_name)[:31] or "Sheet1"
    shared_strings: List[str] = []
    ss_map: Dict[str, int] = {}

    def get_ss(s: str) -> int:
        if s not in ss_map:
            ss_map[s] = len(shared_strings)
            shared_strings.append(s)
        return ss_map[s]

    lines = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>',
    ]
    for r_idx, row in enumerate([headers] + rows, start=1):
        cells = []
        for c_idx, val in enumerate(row):
            if val is None or val == "":
                continue
            ref = f"{index_to_col_letters(c_idx)}{r_idx}"
            if isinstance(val, bool):
                cells.append(f'<c r="{ref}" t="b"><v>{1 if val else 0}</v></c>')
            elif isinstance(val, (int, float)) and not (isinstance(val, float) and (math.isnan(val) or math.isinf(val))):
                cells.append(f'<c r="{ref}"><v>{val}</v></c>')
            else:
                cells.append(f'<c r="{ref}" t="s"><v>{get_ss(str(val))}</v></c>')
        lines.append(f'<row r="{r_idx}">{"".join(cells)}</row>')
    lines.append("</sheetData></worksheet>")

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
        f'<sheets><sheet name="{xml_escape(safe_sheet)}" sheetId="1" r:id="rId1"/></sheets></workbook>'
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
        zf.writestr("xl/worksheets/sheet1.xml", "\n".join(lines).encode("utf-8"))


def load_tabular_file(path: Path, sheet: Optional[str] = None) -> Tuple[List[str], List[List[Any]]]:
    if not path.exists():
        raise FileNotFoundError(f"Input file not found: {path}")
    ext = path.suffix.lower()

    if ext in (".csv", ".tsv", ".txt"):
        raw = path.read_bytes()
        text = raw.decode(detect_encoding(raw), errors="replace")
        delim = detect_delimiter(text[:8192], ext)
        rows_all = list(csv.reader(io.StringIO(text), delimiter=delim))
        if not rows_all:
            return [], []
        headers = [str(h).lstrip("\ufeff") for h in rows_all[0]]
        width = len(headers)
        rows = [(r + [None] * (width - len(r)))[:width] for r in rows_all[1:]]
        return headers, rows

    if ext == ".xlsx":
        try:
            import openpyxl  # type: ignore

            wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
            active = sheet if sheet else wb.sheetnames[0]
            ws = wb[active]
            raw_rows = [list(r) for r in ws.iter_rows(values_only=True)]
            wb.close()
            if not raw_rows:
                return [], []
            width = max(len(r) for r in raw_rows)
            headers = [("" if h is None else str(h)) for h in (raw_rows[0] + [None] * (width - len(raw_rows[0])))]
            rows = [r + [None] * (width - len(r)) for r in raw_rows[1:]]
            return headers, rows
        except ImportError:
            return read_xlsx_stdlib(path, sheet_name=sheet)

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
        return headers, rows

    raise ValueError(f"Unsupported tabular format: {ext}")


def infer_logical_types(headers: List[str], rows: List[List[Any]]) -> List[str]:
    types: List[str] = []
    for c_idx in range(len(headers)):
        non_null = []
        for r in rows:
            v = r[c_idx] if c_idx < len(r) else None
            if v is None:
                continue
            if isinstance(v, str) and v.strip().lower() in NULL_TOKENS:
                continue
            non_null.append(v)
        if not non_null:
            types.append("string")
            continue
        if all(isinstance(v, bool) or (isinstance(v, str) and v.strip().lower() in ("true", "false")) for v in non_null):
            types.append("boolean")
        elif all((isinstance(v, int) and not isinstance(v, bool)) or (isinstance(v, str) and RE_INT.match(v.strip())) for v in non_null):
            types.append("integer")
        elif all((isinstance(v, (int, float)) and not isinstance(v, bool)) or (isinstance(v, str) and RE_FLOAT.match(v.strip())) for v in non_null):
            types.append("float")
        elif all(isinstance(v, str) and RE_ISO_DATE.match(v.strip()) for v in non_null):
            types.append("date")
        else:
            types.append("string")
    return types


def map_sql_type(logical: str, dialect: str, max_len: int = 0) -> str:
    if dialect == "sqlite":
        return {"integer": "INTEGER", "float": "REAL", "boolean": "INTEGER", "date": "TEXT", "string": "TEXT"}.get(logical, "TEXT")
    if dialect == "postgres":
        return {"integer": "BIGINT", "float": "DOUBLE PRECISION", "boolean": "BOOLEAN", "date": "DATE", "string": "TEXT"}.get(logical, "TEXT")
    if dialect == "mysql":
        if logical == "string":
            return "TEXT" if max_len > 255 else "VARCHAR(255)"
        return {"integer": "BIGINT", "float": "DOUBLE", "boolean": "TINYINT(1)", "date": "DATE"}.get(logical, "TEXT")
    return "TEXT"


def coerce_for_sqlite(val: Any, logical_type: str) -> Any:
    if val is None:
        return None
    if isinstance(val, str) and val.strip().lower() in NULL_TOKENS:
        return None
    if logical_type == "integer":
        try:
            return int(val)
        except (ValueError, TypeError):
            return str(val)
    if logical_type == "float":
        try:
            return float(val)
        except (ValueError, TypeError):
            return str(val)
    if logical_type == "boolean":
        if isinstance(val, bool):
            return 1 if val else 0
        s = str(val).strip().lower()
        if s in ("true", "1", "yes"):
            return 1
        if s in ("false", "0", "no"):
            return 0
    return val


def render_md_table(headers: List[str], rows: List[List[Any]]) -> str:
    if not headers:
        return "_No columns returned._"
    esc = lambda x: ("" if x is None else str(x)).replace("|", "\\|").replace("\n", " ")
    out = [
        "| " + " | ".join(esc(h) for h in headers) + " |",
        "| " + " | ".join("---" for _ in headers) + " |",
    ]
    for r in rows:
        out.append("| " + " | ".join(esc(r[i] if i < len(r) else "") for i in range(len(headers))) + " |")
    return "\n".join(out)


def cmd_inspect(args: argparse.Namespace) -> int:
    db_path = Path(args.db)
    if not db_path.exists():
        emit_error(f"Database file not found: {db_path}", code=1)
    conn = sqlite3.connect(f"file:{db_path.as_posix()}?mode=ro", uri=True)
    try:
        cur = conn.cursor()
        cur.execute("SELECT name, type FROM sqlite_master WHERE type IN ('table','view') AND name NOT LIKE 'sqlite_%' ORDER BY type, name")
        objects = cur.fetchall()
        tables_info = []
        for name, obj_type in objects:
            qname = quote_ident(name, "sqlite")
            cur.execute(f"SELECT COUNT(*) FROM {qname}")
            row_count = cur.fetchone()[0]
            cur.execute(f"PRAGMA table_info({qname})")
            cols = [
                {"cid": r[0], "name": r[1], "type": r[2], "notnull": bool(r[3]), "default": r[4], "pk": r[5]}
                for r in cur.fetchall()
            ]
            cur.execute(f"PRAGMA index_list({qname})")
            indexes = [{"name": r[1], "unique": bool(r[2]), "origin": r[3]} for r in cur.fetchall()]
            cur.execute(f"PRAGMA foreign_key_list({qname})")
            fks = [{"from": r[3], "table": r[2], "to": r[4], "on_update": r[5], "on_delete": r[6]} for r in cur.fetchall()]
            sample_rows: List[Dict[str, Any]] = []
            if args.sample > 0:
                cur.execute(f"SELECT * FROM {qname} LIMIT ?", (args.sample,))
                col_names = [d[0] for d in cur.description] if cur.description else []
                sample_rows = [dict(zip(col_names, r)) for r in cur.fetchall()]
            tables_info.append(
                {
                    "name": name,
                    "object_type": obj_type,
                    "row_count": row_count,
                    "columns": cols,
                    "indexes": indexes,
                    "foreign_keys": fks,
                    "sample_rows": sample_rows,
                }
            )
    finally:
        conn.close()

    report = {"status": "ok", "database": str(db_path.resolve()), "table_count": len(tables_info), "tables": tables_info}
    if args.format == "md":
        lines = [f"# SQLite Database Inspection: `{db_path.name}`", ""]
        for t in tables_info:
            lines.append(f"## `{t['name']}` ({t['object_type']}, {t['row_count']:,} rows)")
            lines.append("| Column | Type | NOT NULL | PK | Default |")
            lines.append("|---|---|---|---|---|")
            for c in t["columns"]:
                lines.append(f"| `{c['name']}` | `{c['type']}` | {c['notnull']} | {c['pk']} | `{c['default']}` |")
            if t["indexes"]:
                lines.append("- **Indexes**: " + ", ".join(f"`{i['name']}` (unique={i['unique']})" for i in t["indexes"]))
            if t["foreign_keys"]:
                lines.append("- **Foreign Keys**: " + ", ".join(f"`{fk['from']}` -> `{fk['table']}.{fk['to']}`" for fk in t["foreign_keys"]))
            lines.append("")
        sys.stdout.write("\n".join(lines) + "\n")
    else:
        sys.stdout.write(json.dumps(report, ensure_ascii=False, indent=2) + "\n")
    return 0


def cmd_import(args: argparse.Namespace) -> int:
    in_path = Path(args.input)
    db_path = Path(args.db)
    try:
        headers, rows = load_tabular_file(in_path, sheet=args.sheet)
    except Exception as exc:
        emit_error(f"Failed to read input '{in_path}': {exc}", code=1)
        return 1

    if not headers:
        emit_error("Input dataset has no headers/columns.", code=1)
        return 1

    if args.normalize_columns:
        headers = normalize_headers(headers)

    pk_cols = [c.strip() for c in args.pk.split(",") if c.strip()] if args.pk else []
    if args.mode == "upsert" and not pk_cols:
        emit_error("--pk is required when --mode upsert is used.", hint="Pass --pk id (or comma-separated composite key).", code=2)
        return 2
    for pkc in pk_cols:
        if pkc not in headers:
            emit_error(f"Primary key column '{pkc}' not found in headers: {headers}", code=2)
            return 2

    index_cols: List[str] = []
    for item in args.index or []:
        for c in item.split(","):
            cs = c.strip()
            if cs:
                if cs not in headers:
                    emit_error(f"Index column '{cs}' not found in headers: {headers}", code=2)
                    return 2
                index_cols.append(cs)

    logical_types = infer_logical_types(headers, rows)
    sql_types = [map_sql_type(lt, "sqlite") for lt in logical_types]

    db_path.parent.mkdir(parents=True, exist_ok=True)
    qtable = quote_ident(args.table, "sqlite")
    col_defs = [f"{quote_ident(h, 'sqlite')} {t}" for h, t in zip(headers, sql_types)]
    if pk_cols:
        pk_clause = ", ".join(quote_ident(c, "sqlite") for c in pk_cols)
        col_defs.append(f"PRIMARY KEY ({pk_clause})")

    conn = sqlite3.connect(str(db_path))
    try:
        with conn:
            cur = conn.cursor()
            if args.mode == "replace":
                cur.execute(f"DROP TABLE IF EXISTS {qtable}")
                cur.execute(f"CREATE TABLE {qtable} ({', '.join(col_defs)})")
            else:
                cur.execute(f"CREATE TABLE IF NOT EXISTS {qtable} ({', '.join(col_defs)})")

            qcols = ", ".join(quote_ident(h, "sqlite") for h in headers)
            placeholders = ", ".join(["?"] * len(headers))

            if args.mode == "upsert":
                pk_clause = ", ".join(quote_ident(c, "sqlite") for c in pk_cols)
                non_pk = [h for h in headers if h not in pk_cols]
                if non_pk:
                    set_clause = ", ".join(f"{quote_ident(h, 'sqlite')}=excluded.{quote_ident(h, 'sqlite')}" for h in non_pk)
                    insert_sql = f"INSERT INTO {qtable} ({qcols}) VALUES ({placeholders}) ON CONFLICT({pk_clause}) DO UPDATE SET {set_clause}"
                else:
                    insert_sql = f"INSERT INTO {qtable} ({qcols}) VALUES ({placeholders}) ON CONFLICT({pk_clause}) DO NOTHING"
            else:
                insert_sql = f"INSERT INTO {qtable} ({qcols}) VALUES ({placeholders})"

            coerced_rows = [
                tuple(coerce_for_sqlite(r[i] if i < len(r) else None, logical_types[i]) for i in range(len(headers)))
                for r in rows
            ]
            batch_size = max(1, args.batch_size)
            for i in range(0, len(coerced_rows), batch_size):
                cur.executemany(insert_sql, coerced_rows[i : i + batch_size])

            created_indexes = []
            for idx_col in index_cols:
                idx_name = f"idx_{re.sub(r'[^a-zA-Z0-9_]', '_', args.table)}_{re.sub(r'[^a-zA-Z0-9_]', '_', idx_col)}"
                cur.execute(f"CREATE INDEX IF NOT EXISTS {quote_ident(idx_name, 'sqlite')} ON {qtable} ({quote_ident(idx_col, 'sqlite')})")
                created_indexes.append(idx_name)

            cur.execute(f"SELECT COUNT(*) FROM {qtable}")
            total_in_table = cur.fetchone()[0]
    except Exception as exc:
        emit_error(f"SQLite import failed: {exc}", code=1)
        return 1
    finally:
        conn.close()

    result = {
        "status": "ok",
        "db": str(db_path.resolve()),
        "table": args.table,
        "mode": args.mode,
        "rows_imported": len(rows),
        "rows_total_in_table": total_in_table,
        "columns": [{"name": h, "type": t} for h, t in zip(headers, sql_types)],
        "primary_key": pk_cols,
        "indexes": created_indexes,
    }
    sys.stdout.write(json.dumps(result, ensure_ascii=False, indent=2) + "\n")
    return 0


def strip_sql_comments(sql: str) -> str:
    sql = re.sub(r"--[^\n]*", " ", sql)
    sql = re.sub(r"/\*.*?\*/", " ", sql, flags=re.DOTALL)
    return sql.strip()


def cmd_query(args: argparse.Namespace) -> int:
    db_path = Path(args.db)
    if not db_path.exists():
        emit_error(f"Database file not found: {db_path}", code=1)

    if args.sql_file:
        sql = Path(args.sql_file).read_text(encoding="utf-8-sig")
    elif args.sql:
        sql = args.sql
    else:
        emit_error("Provide either --sql or --sql-file.", code=2)
        return 2

    cleaned_sql = strip_sql_comments(sql)
    if not args.allow_write:
        first_token = cleaned_sql.split(None, 1)[0].upper() if cleaned_sql else ""
        if first_token not in ("SELECT", "WITH", "PRAGMA", "EXPLAIN") or WRITE_SQL_KEYWORDS.search(cleaned_sql):
            emit_error(
                "Write/DDL SQL statements are blocked in read-only mode.",
                hint="Use a read-only SELECT/WITH query, or pass --allow-write explicitly if mutation is intended.",
                code=2,
            )
            return 2

    if args.format == "xlsx" and not args.output:
        emit_error("--output is required when --format xlsx is specified.", code=2)
        return 2

    uri = f"file:{db_path.as_posix()}?mode=ro" if not args.allow_write else str(db_path)
    conn = sqlite3.connect(uri, uri=not args.allow_write)
    try:
        cur = conn.cursor()
        if not args.allow_write:
            cur.execute("PRAGMA query_only = ON")
        cur.execute(sql)
        if cur.description:
            headers = [d[0] for d in cur.description]
            rows = [list(r) for r in (cur.fetchmany(args.limit) if args.limit and args.limit > 0 else cur.fetchall())]
        else:
            headers = ["rows_affected"]
            rows = [[cur.rowcount]]
        if args.allow_write:
            conn.commit()
    except Exception as exc:
        emit_error(f"SQL execution failed: {exc}", code=1)
        return 1
    finally:
        conn.close()

    if args.format == "xlsx":
        out_path = Path(args.output)
        try:
            import openpyxl  # type: ignore

            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "QueryResult"
            ws.append(headers)
            for r in rows:
                ws.append(r)
            out_path.parent.mkdir(parents=True, exist_ok=True)
            wb.save(out_path)
        except ImportError:
            write_xlsx_stdlib(out_path, headers, rows, sheet_name="QueryResult")
        sys.stdout.write(json.dumps({"status": "ok", "output": str(out_path.resolve()), "rows_exported": len(rows), "columns": len(headers)}, indent=2) + "\n")
        return 0

    if args.format == "csv":
        buf = io.StringIO()
        writer = csv.writer(buf)
        writer.writerow(headers)
        for r in rows:
            writer.writerow(["" if v is None else v for v in r])
        content = buf.getvalue()
        if args.output:
            out_path = Path(args.output)
            out_path.parent.mkdir(parents=True, exist_ok=True)
            with open(out_path, "w", encoding="utf-8-sig", newline="") as f:
                f.write(content)
            sys.stdout.write(json.dumps({"status": "ok", "output": str(out_path.resolve()), "rows_exported": len(rows)}, indent=2) + "\n")
        else:
            sys.stdout.write(content)
        return 0

    if args.format == "md":
        rendered = render_md_table(headers, rows) + "\n"
        if args.output:
            out_path = Path(args.output)
            out_path.parent.mkdir(parents=True, exist_ok=True)
            out_path.write_text(rendered, encoding="utf-8")
        else:
            sys.stdout.write(rendered)
        return 0

    # Default JSON
    records = [dict(zip(headers, r)) for r in rows]
    rendered = json.dumps({"status": "ok", "row_count": len(records), "columns": headers, "rows": records}, ensure_ascii=False, indent=2) + "\n"
    if args.output:
        out_path = Path(args.output)
        out_path.parent.mkdir(parents=True, exist_ok=True)
        out_path.write_text(rendered, encoding="utf-8")
    else:
        sys.stdout.write(rendered)
    return 0


def cmd_ddl(args: argparse.Namespace) -> int:
    in_path = Path(args.input)
    if not in_path.exists():
        emit_error(f"Input file not found: {in_path}", code=1)

    dialect = args.dialect
    pk_cols = [c.strip() for c in args.pk.split(",") if c.strip()] if args.pk else []
    not_null_cols = {c.strip() for c in args.not_null.split(",") if c.strip()} if args.not_null else set()
    ddl_statements: List[str] = []

    if in_path.suffix.lower() in (".sqlite", ".db", ".sqlite3"):
        conn = sqlite3.connect(f"file:{in_path.as_posix()}?mode=ro", uri=True)
        try:
            cur = conn.cursor()
            cur.execute("SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%' ORDER BY name")
            tables = [r[0] for r in cur.fetchall()]
            target_tables = [args.table] if args.table else tables
            for tbl in target_tables:
                if tbl not in tables:
                    emit_error(f"Table '{tbl}' not found in database. Available: {tables}", code=1)
                cur.execute(f"PRAGMA table_info({quote_ident(tbl, 'sqlite')})")
                cols_info = cur.fetchall()
                col_lines = []
                tbl_pks = []
                for _, cname, ctype, notnull, dflt, pk in cols_info:
                    ct_upper = (ctype or "TEXT").upper()
                    if "INT" in ct_upper:
                        lt = "integer"
                    elif any(k in ct_upper for k in ("REAL", "FLOA", "DOUB", "NUM", "DEC")):
                        lt = "float"
                    elif "BOOL" in ct_upper:
                        lt = "boolean"
                    elif "DATE" in ct_upper:
                        lt = "date"
                    else:
                        lt = "string"
                    mapped = map_sql_type(lt, dialect)
                    nn = " NOT NULL" if (notnull or cname in not_null_cols or pk) else ""
                    col_lines.append(f"  {quote_ident(cname, dialect)} {mapped}{nn}")
                    if pk:
                        tbl_pks.append((pk, cname))
                if pk_cols:
                    pks_ordered = pk_cols
                else:
                    pks_ordered = [c for _, c in sorted(tbl_pks)]
                if pks_ordered:
                    col_lines.append(f"  PRIMARY KEY ({', '.join(quote_ident(c, dialect) for c in pks_ordered)})")
                ddl_statements.append(f"CREATE TABLE {quote_ident(tbl, dialect)} (\n" + ",\n".join(col_lines) + "\n);")
        finally:
            conn.close()
    else:
        headers, rows = load_tabular_file(in_path, sheet=args.sheet)
        if not headers:
            emit_error("Input file has no columns.", code=1)
        if args.normalize_columns:
            headers = normalize_headers(headers)
        table_name = args.table or to_snake_case(in_path.stem)
        logical_types = infer_logical_types(headers, rows)
        col_lines = []
        for c_idx, (h, lt) in enumerate(zip(headers, logical_types)):
            max_len = max((len(str(r[c_idx])) for r in rows if c_idx < len(r) and r[c_idx] is not None), default=0)
            mapped = map_sql_type(lt, dialect, max_len=max_len)
            nn = " NOT NULL" if (h in not_null_cols or h in pk_cols) else ""
            col_lines.append(f"  {quote_ident(h, dialect)} {mapped}{nn}")
        if pk_cols:
            col_lines.append(f"  PRIMARY KEY ({', '.join(quote_ident(c, dialect) for c in pk_cols)})")
        ddl_statements.append(f"CREATE TABLE {quote_ident(table_name, dialect)} (\n" + ",\n".join(col_lines) + "\n);")

    output_sql = "\n\n".join(ddl_statements) + "\n"
    if args.output:
        out_path = Path(args.output)
        out_path.parent.mkdir(parents=True, exist_ok=True)
        out_path.write_text(output_sql, encoding="utf-8")
        sys.stdout.write(json.dumps({"status": "ok", "dialect": dialect, "output": str(out_path.resolve())}, indent=2) + "\n")
    else:
        sys.stdout.write(output_sql)
    return 0


def cmd_validate(args: argparse.Namespace) -> int:
    db_path = Path(args.db)
    if not db_path.exists():
        emit_error(f"Database file not found: {db_path}", code=1)

    extra_pk = [c.strip() for c in args.pk.split(",") if c.strip()] if args.pk else []
    extra_nn = [c.strip() for c in args.not_null.split(",") if c.strip()] if args.not_null else []

    conn = sqlite3.connect(f"file:{db_path.as_posix()}?mode=ro", uri=True)
    violations: List[Dict[str, Any]] = []
    checked_tables: List[str] = []
    try:
        cur = conn.cursor()
        cur.execute("PRAGMA integrity_check")
        ic = [r[0] for r in cur.fetchall()]
        if ic != ["ok"]:
            violations.append({"check": "integrity_check", "details": ic})

        cur.execute("PRAGMA foreign_key_check")
        fk_errors = cur.fetchall()
        for err in fk_errors:
            violations.append({"check": "foreign_key_check", "table": err[0], "rowid": err[1], "parent": err[2], "fkid": err[3]})

        cur.execute("SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%' ORDER BY name")
        all_tables = [r[0] for r in cur.fetchall()]
        target_tables = [args.table] if args.table else all_tables

        for tbl in target_tables:
            if tbl not in all_tables:
                emit_error(f"Table '{tbl}' not found. Available: {all_tables}", code=1)
            checked_tables.append(tbl)
            qtable = quote_ident(tbl, "sqlite")
            cur.execute(f"PRAGMA table_info({qtable})")
            cols_info = cur.fetchall()
            col_names = [c[1] for c in cols_info]

            # Declared PK + extra PK
            declared_pks = [c[1] for c in sorted([c for c in cols_info if c[5]], key=lambda x: x[5])]
            pk_sets = []
            if declared_pks:
                pk_sets.append(declared_pks)
            if extra_pk:
                missing_pk = [c for c in extra_pk if c not in col_names]
                if missing_pk:
                    violations.append({"check": "pk_column_missing", "table": tbl, "columns": missing_pk})
                else:
                    pk_sets.append(extra_pk)

            for pk_cols in pk_sets:
                qcols = ", ".join(quote_ident(c, "sqlite") for c in pk_cols)
                cur.execute(f"SELECT COUNT(*) FROM (SELECT {qcols}, COUNT(*) AS cnt FROM {qtable} GROUP BY {qcols} HAVING cnt > 1)")
                dup_groups = cur.fetchone()[0]
                if dup_groups > 0:
                    violations.append({"check": "pk_uniqueness", "table": tbl, "columns": pk_cols, "duplicate_key_groups": dup_groups})
                null_cond = " OR ".join(f"{quote_ident(c, 'sqlite')} IS NULL" for c in pk_cols)
                cur.execute(f"SELECT COUNT(*) FROM {qtable} WHERE {null_cond}")
                pk_nulls = cur.fetchone()[0]
                if pk_nulls > 0:
                    violations.append({"check": "pk_nulls", "table": tbl, "columns": pk_cols, "null_rows": pk_nulls})

            # Declared NOT NULL + extra NOT NULL
            nn_cols = sorted(set([c[1] for c in cols_info if c[3]] + [c for c in extra_nn if c in col_names]))
            for col in nn_cols:
                qcol = quote_ident(col, "sqlite")
                cur.execute(f"SELECT COUNT(*) FROM {qtable} WHERE {qcol} IS NULL OR TRIM(CAST({qcol} AS TEXT)) = ''")
                bad_cnt = cur.fetchone()[0]
                if bad_cnt > 0:
                    violations.append({"check": "not_null", "table": tbl, "column": col, "null_or_empty_rows": bad_cnt})
    finally:
        conn.close()

    is_valid = len(violations) == 0
    report = {
        "status": "ok" if is_valid else "invalid",
        "valid": is_valid,
        "database": str(db_path.resolve()),
        "tables_checked": checked_tables,
        "violation_count": len(violations),
        "violations": violations,
    }
    if args.format == "md":
        lines = [f"# Database Validation Report: `{db_path.name}`", f"- **Valid**: `{is_valid}` | **Violations**: {len(violations)}", ""]
        for v in violations:
            lines.append(f"- **{v['check']}**: `{json.dumps(v, ensure_ascii=False)}`")
        sys.stdout.write("\n".join(lines) + "\n")
    else:
        sys.stdout.write(json.dumps(report, ensure_ascii=False, indent=2) + "\n")
    return 0 if is_valid else 1


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="db_bridge.py",
        description="Bidirectional bridge between CSV/XLSX/JSON and SQLite, plus SQL DDL generation and integrity validation.",
    )
    sub = p.add_subparsers(dest="command", required=True)

    # inspect
    p_ins = sub.add_parser("inspect", help="Inspect SQLite schema, tables, row counts, indexes, and foreign keys.")
    p_ins.add_argument("db", help="Path to SQLite database file.")
    p_ins.add_argument("--format", choices=("json", "md"), default="json", help="Output format (default: json).")
    p_ins.add_argument("--sample", type=int, default=0, help="Number of sample rows per table (default: 0).")
    p_ins.set_defaults(func=cmd_inspect)

    # import
    p_imp = sub.add_parser("import", help="Import CSV, TSV, XLSX, or JSON/JSONL into a SQLite table.")
    p_imp.add_argument("input", help="Input file path (.csv, .tsv, .xlsx, .json, .jsonl).")
    p_imp.add_argument("--db", required=True, help="Target SQLite database path.")
    p_imp.add_argument("--table", required=True, help="Target table name.")
    p_imp.add_argument("--sheet", help="Worksheet name for .xlsx input.")
    p_imp.add_argument("--mode", choices=("replace", "append", "upsert"), default="replace", help="Import mode (default: replace).")
    p_imp.add_argument("--pk", help="Comma-separated primary key column(s). Required for upsert.")
    p_imp.add_argument("--index", action="append", default=[], help="Column(s) to index (repeatable or comma-separated).")
    p_imp.add_argument("--normalize-columns", action="store_true", help="Normalize headers to snake_case.")
    p_imp.add_argument("--batch-size", type=int, default=1000, help="Insert batch size (default: 1000).")
    p_imp.set_defaults(func=cmd_import)

    # query
    p_q = sub.add_parser("query", help="Execute read-only SQL (by default) and export to JSON, CSV, XLSX, or Markdown.")
    p_q.add_argument("db", help="Path to SQLite database file.")
    p_q.add_argument("--sql", help="SQL query string.")
    p_q.add_argument("--sql-file", help="Path to .sql file.")
    p_q.add_argument("--allow-write", action="store_true", help="Explicitly allow write/DDL SQL statements.")
    p_q.add_argument("--format", choices=("json", "csv", "md", "xlsx"), default="json", help="Output format (default: json).")
    p_q.add_argument("--output", "-o", help="Output file path (required for xlsx).")
    p_q.add_argument("--limit", type=int, default=0, help="Optional row limit (0 = unlimited).")
    p_q.set_defaults(func=cmd_query)

    # ddl
    p_ddl = sub.add_parser("ddl", help="Generate CREATE TABLE DDL for sqlite, postgres, or mysql.")
    p_ddl.add_argument("input", help="Input file (.csv, .tsv, .xlsx, .json, .jsonl, or .sqlite/.db).")
    p_ddl.add_argument("--table", help="Table name (optional; defaults to filename stem or all tables for SQLite).")
    p_ddl.add_argument("--sheet", help="Worksheet name for .xlsx input.")
    p_ddl.add_argument("--dialect", choices=("sqlite", "postgres", "mysql"), default="sqlite", help="Target SQL dialect (default: sqlite).")
    p_ddl.add_argument("--pk", help="Comma-separated primary key column(s).")
    p_ddl.add_argument("--not-null", help="Comma-separated columns to mark NOT NULL.")
    p_ddl.add_argument("--normalize-columns", action="store_true", help="Normalize headers to snake_case.")
    p_ddl.add_argument("--output", "-o", help="Optional output .sql file path.")
    p_ddl.set_defaults(func=cmd_ddl)

    # validate
    p_val = sub.add_parser("validate", help="Validate PK uniqueness, NOT NULL constraints, foreign keys, and DB integrity.")
    p_val.add_argument("db", help="Path to SQLite database file.")
    p_val.add_argument("--table", help="Specific table to validate (default: all tables).")
    p_val.add_argument("--pk", help="Additional comma-separated PK columns to verify uniqueness.")
    p_val.add_argument("--not-null", help="Additional comma-separated columns to check for NULL/empty values.")
    p_val.add_argument("--format", choices=("json", "md"), default="json", help="Output format (default: json).")
    p_val.set_defaults(func=cmd_validate)

    return p


def main(argv: Optional[Sequence[str]] = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    return args.func(args)


if __name__ == "__main__":
    sys.exit(main())
