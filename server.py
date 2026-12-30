import csv
import io
import json
import math
import mimetypes
import os
import re
import shutil
import socket
import sys
import tempfile
import urllib.parse
import uuid
import zipfile
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

import fitz  # PyMuPDF
import openpyxl

BASE_DIR = Path(__file__).resolve().parent
PROJECT_ROOT = BASE_DIR.parent
DEFAULT_PORT = 8765

# Store temporary uploaded sessions in memory/tempdir
SESSIONS = {}


def detect_and_read_table(file_bytes: bytes, filename: str):
    """Read CSV (UTF-16/UTF-8/GBK, tab/comma/semicolon) or Excel (.xlsx/.xlsm)."""
    ext = Path(filename).suffix.lower()
    if ext in (".xlsx", ".xlsm", ".xltx"):
        wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True, read_only=True)
        ws = wb.active
        rows_iter = ws.iter_rows(values_only=True)
        raw_headers = next(rows_iter, None)
        if not raw_headers:
            wb.close()
            raise ValueError("File Excel trống, không có dòng tiêu đề.")
        headers = [str(h).strip() if h is not None else "" for h in raw_headers]
        rows = []
        for raw_row in rows_iter:
            if raw_row is None or all(v is None or str(v).strip() == "" for v in raw_row):
                continue
            row_dict = {}
            for idx, h in enumerate(headers):
                if not h:
                    continue
                val = raw_row[idx] if idx < len(raw_row) else ""
                row_dict[h] = "" if val is None else str(val).strip()
            rows.append(row_dict)
        wb.close()
        return headers, rows

    if ext == ".xls":
        try:
            import pandas as pd
            df = pd.read_excel(io.BytesIO(file_bytes), dtype=str).fillna("")
            headers = [str(c).strip() for c in df.columns]
            rows = [{h: str(r[h]).strip() for h in headers} for _, r in df.iterrows()]
            return headers, rows
        except Exception as e:
            raise ValueError(f"Không thể đọc file .xls (hãy lưu sang .xlsx hoặc .csv): {e}")

    # CSV / TSV / TXT
    text = None
    if file_bytes.startswith(b"\xff\xfe") or file_bytes.startswith(b"\xfe\xff"):
        text = file_bytes.decode("utf-16")
    else:
        for enc in ("utf-8-sig", "utf-8", "gb18030", "cp1252"):
            try:
                text = file_bytes.decode(enc)
                break
            except UnicodeDecodeError:
                continue
    if text is None:
        raise ValueError("Không nhận diện được bảng mã (encoding) của file CSV.")

    # Detect delimiter from first non-empty line
    first_line = ""
    for line in text.splitlines():
        if line.strip():
            first_line = line
            break
    if not first_line:
        raise ValueError("File CSV trống.")

    if "\t" in first_line:
        delimiter = "\t"
    elif first_line.count(";") > first_line.count(","):
        delimiter = ";"
    else:
        delimiter = ","

    reader = csv.DictReader(io.StringIO(text), delimiter=delimiter)
    if not reader.fieldnames:
        raise ValueError("Không tìm thấy dòng tiêu đề trong file CSV.")
    headers = [h.strip() for h in reader.fieldnames if h is not None]
    rows = []
    for raw_row in reader:
        cleaned = {}
        non_empty = False
        for k, v in raw_row.items():
            if k is None:
                continue
            key = k.strip()
            val = (v or "").strip()
            if val:
                non_empty = True
            cleaned[key] = val
        if non_empty:
            rows.append(cleaned)
    return headers, rows


def parse_number(val: str) -> float:
    if val is None:
        return 0.0
    s = str(val).strip().replace(",", "").replace(" ", "")
    if not s:
        return 0.0
    try:
        return float(s)
    except ValueError:
        return 0.0


def find_default_col(headers, candidates):
    lower_map = {h.lower(): h for h in headers}
    for c in candidates:
        if c in headers:
            return c
        if c.lower() in lower_map:
            return lower_map[c.lower()]
    return headers[0] if headers else ""


def find_optional_col(headers, candidates):
    """Return matching header or empty string if none exists."""
    lower_map = {h.lower(): h for h in headers}
    for c in candidates:
        if c in headers:
            return c
        if c.lower() in lower_map:
            return lower_map[c.lower()]
    return ""


DEFAULT_THRESHOLD = 8000

EXCLUDED_FILTER_COLS = {
    "底图名称",
    "co",
    "co名称",
    "filename",
    "参考数",
    "qty",
    "quantity",
    "数量",
    "pc",
    "工单号",
}


def get_default_filter_cols(headers, co_col: str, qty_col: str):
    """Select all label-content columns by default, excluding CO/Qty/PC/OrderNo."""
    cols = [
        h
        for h in headers
        if h
        and h != co_col
        and h != qty_col
        and h.strip().lower() not in EXCLUDED_FILTER_COLS
    ]
    if not cols:
        cols = [h for h in headers if h and h != co_col and h != qty_col]
    return cols


def natural_sort_key(text: str):
    """Sort strings with numbers in natural order (e.g. CO-2 before CO-10)."""
    return [int(tok) if tok.isdigit() else tok.lower() for tok in re.split(r"(\d+)", str(text or ""))]


def group_rows(
    rows,
    co_col: str,
    qty_col: str,
    filter_cols,
    threshold: int = DEFAULT_THRESHOLD,
    style_col: str = "",
    content_col: str = "",
    size_col: str = "",
):
    """Group rows by all selected filter_cols, pick smallest CO, sort ascending by CO, sum qty, calculate copies."""
    if threshold <= 0:
        threshold = DEFAULT_THRESHOLD

    clean_filter_cols = [c for c in (filter_cols or []) if c and c not in (co_col, qty_col)]
    groups = {}

    for idx, r in enumerate(rows, start=1):
        co = (r.get(co_col) or "").strip()
        style = (r.get(style_col) or "").strip() if style_col else ""
        content = (r.get(content_col) or "").strip() if content_col else ""
        size = (r.get(size_col) or "").strip() if size_col else ""
        qty = parse_number(r.get(qty_col, "0"))

        if not co:
            continue

        if clean_filter_cols:
            key = tuple((r.get(col) or "").strip() for col in clean_filter_cols)
        else:
            key = (idx, co)

        if key not in groups:
            groups[key] = {
                "style": style,
                "content_code": content,
                "size": size,
                "key_values": {col: (r.get(col) or "").strip() for col in clean_filter_cols},
                "total_qty": 0.0,
                "row_count": 0,
                "members": [],
            }

        g = groups[key]
        g["total_qty"] += qty
        g["row_count"] += 1
        g["members"].append({"row": idx, "co": co, "qty": qty})

    ordered_groups = []
    for g in groups.values():
        g["members"].sort(key=lambda m: (natural_sort_key(m["co"]), m["row"]))
        g["first_co"] = g["members"][0]["co"]
        ordered_groups.append(g)

    ordered_groups.sort(key=lambda g: natural_sort_key(g["first_co"]))

    # Detect extra differentiating columns when multiple groups share the same (Style, ContentCode, Size)
    base_buckets = {}
    for g in ordered_groups:
        base_key = (g["style"], g["content_code"], g["size"])
        base_buckets.setdefault(base_key, []).append(g)

    shown_base_cols = {c for c in (style_col, content_col, size_col) if c}
    extra_check_cols = [c for c in clean_filter_cols if c not in shown_base_cols]

    for bucket in base_buckets.values():
        if len(bucket) <= 1:
            bucket[0]["extra_tags"] = []
            continue
        diff_cols = [
            c for c in extra_check_cols if len({g["key_values"].get(c, "") for g in bucket}) > 1
        ]
        for g in bucket:
            g["extra_tags"] = [
                {"col": c, "val": g["key_values"].get(c, "")}
                for c in diff_cols
                if g["key_values"].get(c, "") != ""
            ]

    result = []
    for seq, g in enumerate(ordered_groups, start=1):
        total_qty = int(round(g["total_qty"])) if float(g["total_qty"]).is_integer() else round(g["total_qty"], 2)
        copies = max(1, math.ceil(g["total_qty"] / threshold)) if g["total_qty"] > 0 else 1
        result.append(
            {
                "index": seq,
                "first_co": g["first_co"],
                "style": g["style"],
                "content_code": g["content_code"],
                "size": g["size"],
                "key_values": g["key_values"],
                "extra_tags": g.get("extra_tags", []),
                "row_count": g["row_count"],
                "total_qty": total_qty,
                "copies": copies,
                "members": g["members"],
            }
        )
    return result


def match_pdf_for_co(co_name: str, pdf_map: dict):
    """Find PDF entry matching CO name (case-insensitive, with or without .pdf)."""
    target = co_name.strip().lower()
    if not target.endswith(".pdf"):
        target_pdf = target + ".pdf"
    else:
        target_pdf = target
    return pdf_map.get(target_pdf)


def get_pdf_page_count(pdf_source) -> int:
    """pdf_source is either Path or bytes."""
    if isinstance(pdf_source, (str, Path)):
        doc = fitz.open(str(pdf_source))
    else:
        doc = fitz.open(stream=pdf_source, filetype="pdf")
    try:
        return len(doc)
    finally:
        doc.close()


def split_pdf_to_pages(pdf_source, co_name: str):
    """Yield (output_filename, pdf_bytes) for each page of the PDF."""
    if isinstance(pdf_source, (str, Path)):
        src_doc = fitz.open(str(pdf_source))
    else:
        src_doc = fitz.open(stream=pdf_source, filetype="pdf")

    outputs = []
    try:
        total_pages = len(src_doc)
        pad = max(2, len(str(total_pages)))
        for page_idx in range(total_pages):
            out_doc = fitz.open()
            out_doc.insert_pdf(src_doc, from_page=page_idx, to_page=page_idx)
            pdf_bytes = out_doc.tobytes(garbage=3, deflate=True)
            out_doc.close()
            stem = f"{co_name}-{page_idx + 1:0{pad}d}"
            outputs.append((stem, pdf_bytes))
    finally:
        src_doc.close()
    return outputs


def get_zip_filename(groups) -> str:
    """Build ZIP filename from the first CO found (preferring one with a matched PDF)."""
    first_co = ""
    for g in groups:
        if g.get("pdf_found") and g.get("first_co"):
            first_co = str(g["first_co"]).strip()
            break
    if not first_co:
        for g in groups:
            if g.get("first_co"):
                first_co = str(g["first_co"]).strip()
                break
    if first_co.lower().endswith(".pdf"):
        first_co = first_co[:-4]
    safe = re.sub(r'[<>:"/\\|?*\x00-\x1f]+', "_", first_co).strip(" .")
    return f"{safe or 'DT_Output'}.zip"


def build_dt_outputs(groups, pdf_map: dict):
    """Split PDFs for all groups and build DT.txt lines."""
    split_files = []  # list of (filename.pdf, bytes)
    dt_lines = []
    missing = []
    processed = 0

    for g in groups:
        co = g["first_co"]
        copies = int(g.get("copies", 1))
        pdf_src = match_pdf_for_co(co, pdf_map)
        if pdf_src is None:
            missing.append(co)
            continue

        pages = split_pdf_to_pages(pdf_src, co)
        processed += 1
        page_stems = []
        for stem, pdf_bytes in pages:
            split_files.append((f"{stem}.pdf", pdf_bytes))
            page_stems.append(stem)

        for _ in range(copies):
            dt_lines.extend(page_stems)

    dt_txt_content = "\r\n".join(dt_lines) + ("\r\n" if dt_lines else "")
    return split_files, dt_lines, dt_txt_content, missing, processed


def parse_multipart(content_type: str, body: bytes):
    """Minimal multipart/form-data parser (works on Python 3.12+ without cgi module)."""
    m = re.search(r'boundary=(?:"([^"]+)"|([^;\s]+))', content_type)
    if not m:
        raise ValueError("Thiếu boundary trong multipart/form-data.")
    boundary = (m.group(1) or m.group(2)).encode("latin-1")
    delimiter = b"--" + boundary
    parts = body.split(delimiter)

    fields = {}
    files = []  # list of (field_name, filename, data_bytes)

    for part in parts[1:]:
        if part.startswith(b"--"):
            break
        if part.startswith(b"\r\n"):
            part = part[2:]
        if part.endswith(b"\r\n"):
            part = part[:-2]

        header_end = part.find(b"\r\n\r\n")
        if header_end == -1:
            continue
        header_raw = part[:header_end].decode("utf-8", errors="replace")
        payload = part[header_end + 4 :]

        disp_match = re.search(r'Content-Disposition:[^\r\n]*', header_raw, re.IGNORECASE)
        if not disp_match:
            continue
        disp = disp_match.group(0)
        name_m = re.search(r'name="([^"]+)"', disp)
        file_m = re.search(r'filename="([^"]*)"', disp)
        if not name_m:
            continue
        field_name = name_m.group(1)
        if file_m is not None:
            filename = file_m.group(1)
            if filename:
                files.append((field_name, filename, payload))
        else:
            fields[field_name] = payload.decode("utf-8", errors="replace")

    return fields, files


def scan_local_folder_pdfs(folder_path: Path):
    pdf_map = {}
    if not folder_path.exists() or not folder_path.is_dir():
        return pdf_map
    for p in folder_path.iterdir():
        if p.is_file() and p.suffix.lower() == ".pdf":
            pdf_map[p.name.lower()] = p
    return pdf_map


def enrich_groups_with_pdfs(groups, pdf_map: dict):
    dt_lines_preview = []
    missing_count = 0
    total_split_files = 0

    for g in groups:
        co = g["first_co"]
        pdf_src = match_pdf_for_co(co, pdf_map)
        if pdf_src is None:
            g["pdf_found"] = False
            g["page_count"] = 0
            g["split_names"] = []
            missing_count += 1
        else:
            pages = get_pdf_page_count(pdf_src)
            pad = max(2, len(str(pages)))
            stems = [f"{co}-{i + 1:0{pad}d}" for i in range(pages)]
            g["pdf_found"] = True
            g["page_count"] = pages
            g["split_names"] = stems
            total_split_files += pages
            for _ in range(g["copies"]):
                dt_lines_preview.extend(stems)

    return dt_lines_preview, missing_count, total_split_files


class AppHandler(BaseHTTPRequestHandler):
    def log_message(self, format, *args):
        sys.stdout.write(f"[WEB] {self.address_string()} - {format % args}\n")

    def send_json(self, data, status=200):
        payload = json.dumps(data, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(payload)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(payload)

    def send_error_json(self, message, status=400):
        self.send_json({"ok": False, "error": message}, status=status)

    def read_json_body(self):
        length = int(self.headers.get("Content-Length", "0"))
        raw = self.rfile.read(length) if length > 0 else b"{}"
        return json.loads(raw.decode("utf-8"))

    def do_GET(self):
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path

        if path == "/api/sample-info":
            return self.handle_sample_info()

        if path.startswith("/api/download-zip/"):
            session_id = path.split("/api/download-zip/", 1)[1].strip("/")
            return self.handle_download_zip(session_id)

        if path.startswith("/api/download-txt/"):
            session_id = path.split("/api/download-txt/", 1)[1].strip("/")
            return self.handle_download_txt(session_id)

        # Serve static files
        if path == "/" or path == "":
            file_path = BASE_DIR / "index.html"
        elif path in ("/guide", "/guide/"):
            file_path = BASE_DIR / "guide.html"
        else:
            rel = path.lstrip("/")
            file_path = (BASE_DIR / rel).resolve()
            if not str(file_path).startswith(str(BASE_DIR.resolve())):
                self.send_error(403)
                return

        if not file_path.exists() or not file_path.is_file():
            self.send_error(404)
            return

        mime, _ = mimetypes.guess_type(str(file_path))
        if not mime:
            mime = "application/octet-stream"
        data = file_path.read_bytes()
        self.send_response(200)
        self.send_header("Content-Type", f"{mime}; charset=utf-8" if mime.startswith("text/") or mime.endswith("javascript") else mime)
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def do_POST(self):
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path

        try:
            if path == "/api/analyze-upload":
                return self.handle_analyze_upload()
            if path == "/api/analyze-local":
                return self.handle_analyze_local()
            if path == "/api/recalculate":
                return self.handle_recalculate()
            if path == "/api/export-local":
                return self.handle_export_local()
            self.send_error_json("Không tìm thấy API.", status=404)
        except Exception as e:
            self.send_error_json(str(e), status=400)

    def handle_sample_info(self):
        """Auto-detect sample CSV/Excel and PDF folder in parent workspace for 1-click demo."""
        csv_files = [
            p for p in PROJECT_ROOT.iterdir()
            if p.is_file() and p.suffix.lower() in (".csv", ".xlsx", ".xls")
        ]
        pdf_dirs = [
            p for p in PROJECT_ROOT.iterdir()
            if p.is_dir() and p.name not in ("web-tool", "DT") and any(f.suffix.lower() == ".pdf" for f in p.iterdir() if f.is_file())
        ]
        self.send_json(
            {
                "ok": True,
                "project_root": str(PROJECT_ROOT),
                "default_table": str(csv_files[0]) if csv_files else "",
                "default_pdf_dir": str(pdf_dirs[0]) if pdf_dirs else "",
                "default_output_dir": str(PROJECT_ROOT / "OUTPUT_DT"),
            }
        )

    def _create_session_response(self, headers, rows, pdf_map, source_info, threshold=DEFAULT_THRESHOLD, col_overrides=None):
        col_overrides = col_overrides or {}
        co_col = col_overrides.get("co_col") or find_default_col(headers, ["底图名称", "CO", "CO名称", "FileName"])
        style_col = find_optional_col(headers, ["Style", "STYLE", "款号"])
        content_col = find_optional_col(headers, ["ContentCode", "CONTENTCODE", "成分代码"])
        size_col = find_optional_col(headers, ["Size", "SIZE", "尺码", "码数", "Kích cỡ"])
        qty_col = col_overrides.get("qty_col") or find_default_col(headers, ["参考数", "Qty", "Quantity", "数量"])

        default_filter_cols = get_default_filter_cols(headers, co_col, qty_col)
        basic_filter_cols = [c for c in (style_col, content_col, size_col) if c and c not in (co_col, qty_col)]
        if "filter_cols" in col_overrides and isinstance(col_overrides["filter_cols"], list):
            filter_cols = [c for c in col_overrides["filter_cols"] if c in headers and c not in (co_col, qty_col)]
        else:
            filter_cols = list(default_filter_cols)

        groups = group_rows(
            rows,
            co_col=co_col,
            qty_col=qty_col,
            filter_cols=filter_cols,
            threshold=threshold,
            style_col=style_col,
            content_col=content_col,
            size_col=size_col,
        )
        dt_lines, missing_count, total_split_files = enrich_groups_with_pdfs(groups, pdf_map)

        session_id = uuid.uuid4().hex[:12]
        SESSIONS[session_id] = {
            "headers": headers,
            "rows": rows,
            "pdf_map": pdf_map,
            "groups": groups,
            "dt_lines": dt_lines,
            "source_info": source_info,
            "presets": {
                "all_label_cols": default_filter_cols,
                "basic_cols": basic_filter_cols,
            },
            "config": {
                "co_col": co_col,
                "qty_col": qty_col,
                "filter_cols": filter_cols,
                "style_col": style_col,
                "content_col": content_col,
                "size_col": size_col,
                "threshold": threshold,
            },
        }

        # Keep only last 10 sessions in memory
        if len(SESSIONS) > 10:
            oldest = next(iter(SESSIONS))
            SESSIONS.pop(oldest, None)

        return {
            "ok": True,
            "session_id": session_id,
            "headers": headers,
            "presets": SESSIONS[session_id]["presets"],
            "config": SESSIONS[session_id]["config"],
            "source_info": source_info,
            "summary": {
                "total_rows": len(rows),
                "total_groups": len(groups),
                "pdf_uploaded_count": len(pdf_map),
                "missing_pdf_count": missing_count,
                "total_split_files": total_split_files,
                "total_dt_lines": len(dt_lines),
                "repeated_groups": sum(1 for g in groups if g["copies"] > 1),
            },
            "groups": groups,
            "dt_txt": "\n".join(dt_lines),
            "zip_filename": get_zip_filename(groups),
        }

    def handle_analyze_upload(self):
        content_type = self.headers.get("Content-Type", "")
        length = int(self.headers.get("Content-Length", "0"))
        if length <= 0:
            return self.send_error_json("Không nhận được dữ liệu tải lên.")
        body = self.rfile.read(length)
        fields, files = parse_multipart(content_type, body)

        table_file = None
        pdf_map = {}

        for field_name, filename, data in files:
            base_name = Path(filename).name
            if field_name == "table_file":
                table_file = (base_name, data)
            elif field_name == "pdf_files" and base_name.lower().endswith(".pdf"):
                pdf_map[base_name.lower()] = data

        if table_file is None:
            return self.send_error_json("Vui lòng chọn file Excel/CSV.")
        if not pdf_map:
            return self.send_error_json("Vui lòng chọn thư mục chứa các file PDF.")

        threshold = int(fields.get("threshold") or DEFAULT_THRESHOLD)
        headers, rows = detect_and_read_table(table_file[1], table_file[0])

        resp = self._create_session_response(
            headers=headers,
            rows=rows,
            pdf_map=pdf_map,
            source_info={"mode": "upload", "table_name": table_file[0], "pdf_count": len(pdf_map)},
            threshold=threshold,
        )
        self.send_json(resp)

    def handle_analyze_local(self):
        data = self.read_json_body()
        table_path = Path((data.get("table_path") or "").strip().strip('"'))
        pdf_dir = Path((data.get("pdf_dir") or "").strip().strip('"'))
        threshold = int(data.get("threshold") or DEFAULT_THRESHOLD)

        if not table_path.exists() or not table_path.is_file():
            return self.send_error_json(f"Không tìm thấy file Excel/CSV: {table_path}")
        if not pdf_dir.exists() or not pdf_dir.is_dir():
            return self.send_error_json(f"Không tìm thấy thư mục PDF: {pdf_dir}")

        headers, rows = detect_and_read_table(table_path.read_bytes(), table_path.name)
        pdf_map = scan_local_folder_pdfs(pdf_dir)
        if not pdf_map:
            return self.send_error_json(f"Thư mục không có file PDF nào: {pdf_dir}")

        resp = self._create_session_response(
            headers=headers,
            rows=rows,
            pdf_map=pdf_map,
            source_info={
                "mode": "local",
                "table_name": table_path.name,
                "table_path": str(table_path),
                "pdf_dir": str(pdf_dir),
                "pdf_count": len(pdf_map),
            },
            threshold=threshold,
        )
        self.send_json(resp)

    def handle_recalculate(self):
        data = self.read_json_body()
        session_id = data.get("session_id", "")
        sess = SESSIONS.get(session_id)
        if not sess:
            return self.send_error_json("Phiên làm việc đã hết hạn, vui lòng tải lại dữ liệu.")

        threshold = int(data.get("threshold") or DEFAULT_THRESHOLD)
        co_col = data.get("co_col") or sess["config"]["co_col"]
        qty_col = data.get("qty_col") or sess["config"]["qty_col"]
        style_col = sess["config"].get("style_col", "")
        content_col = sess["config"].get("content_col", "")
        size_col = sess["config"].get("size_col", "")

        headers = sess["headers"]
        if "filter_cols" in data and isinstance(data["filter_cols"], list):
            filter_cols = [c for c in data["filter_cols"] if c in headers and c not in (co_col, qty_col)]
        else:
            filter_cols = [c for c in sess["config"].get("filter_cols", []) if c not in (co_col, qty_col)]

        presets = {
            "all_label_cols": get_default_filter_cols(headers, co_col, qty_col),
            "basic_cols": [c for c in (style_col, content_col, size_col) if c and c not in (co_col, qty_col)],
        }

        groups = group_rows(
            sess["rows"],
            co_col=co_col,
            qty_col=qty_col,
            filter_cols=filter_cols,
            threshold=threshold,
            style_col=style_col,
            content_col=content_col,
            size_col=size_col,
        )
        dt_lines, missing_count, total_split_files = enrich_groups_with_pdfs(groups, sess["pdf_map"])

        sess["groups"] = groups
        sess["dt_lines"] = dt_lines
        sess["presets"] = presets
        sess["config"] = {
            "co_col": co_col,
            "qty_col": qty_col,
            "filter_cols": filter_cols,
            "style_col": style_col,
            "content_col": content_col,
            "size_col": size_col,
            "threshold": threshold,
        }

        self.send_json(
            {
                "ok": True,
                "session_id": session_id,
                "presets": presets,
                "config": sess["config"],
                "summary": {
                    "total_rows": len(sess["rows"]),
                    "total_groups": len(groups),
                    "pdf_uploaded_count": len(sess["pdf_map"]),
                    "missing_pdf_count": missing_count,
                    "total_split_files": total_split_files,
                    "total_dt_lines": len(dt_lines),
                    "repeated_groups": sum(1 for g in groups if g["copies"] > 1),
                },
                "groups": groups,
                "dt_txt": "\n".join(dt_lines),
                "zip_filename": get_zip_filename(groups),
            }
        )

    def handle_download_zip(self, session_id: str):
        sess = SESSIONS.get(session_id)
        if not sess:
            return self.send_error_json("Phiên làm việc không tồn tại hoặc đã hết hạn.", status=404)

        split_files, dt_lines, dt_txt_content, missing, processed = build_dt_outputs(
            sess["groups"], sess["pdf_map"]
        )

        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            for fname, fbytes in split_files:
                zf.writestr(f"DT/{fname}", fbytes)
            zf.writestr("DT.txt", dt_txt_content.encode("utf-8"))

        zip_filename = get_zip_filename(sess["groups"])
        ascii_name = zip_filename.encode("ascii", "ignore").decode("ascii").strip() or "DT_Output.zip"
        encoded_name = urllib.parse.quote(zip_filename)

        zip_bytes = buf.getvalue()
        self.send_response(200)
        self.send_header("Content-Type", "application/zip")
        self.send_header(
            "Content-Disposition",
            f'attachment; filename="{ascii_name}"; filename*=UTF-8\'\'{encoded_name}',
        )
        self.send_header("Content-Length", str(len(zip_bytes)))
        self.end_headers()
        self.wfile.write(zip_bytes)

    def handle_download_txt(self, session_id: str):
        sess = SESSIONS.get(session_id)
        if not sess:
            return self.send_error_json("Phiên làm việc không tồn tại hoặc đã hết hạn.", status=404)

        dt_txt = "\r\n".join(sess["dt_lines"]) + ("\r\n" if sess["dt_lines"] else "")
        data = dt_txt.encode("utf-8")
        self.send_response(200)
        self.send_header("Content-Type", "text/plain; charset=utf-8")
        self.send_header("Content-Disposition", 'attachment; filename="DT.txt"')
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def handle_export_local(self):
        data = self.read_json_body()
        session_id = data.get("session_id", "")
        output_dir_str = (data.get("output_dir") or "").strip().strip('"')
        clean_existing = bool(data.get("clean_existing", True))

        sess = SESSIONS.get(session_id)
        if not sess:
            return self.send_error_json("Phiên làm việc đã hết hạn.")
        if not output_dir_str:
            return self.send_error_json("Vui lòng nhập đường dẫn thư mục lưu kết quả.")

        out_root = Path(output_dir_str)
        dt_dir = out_root / "DT"
        dt_txt_path = out_root / "DT.txt"

        out_root.mkdir(parents=True, exist_ok=True)
        if clean_existing and dt_dir.exists():
            shutil.rmtree(dt_dir)
        dt_dir.mkdir(parents=True, exist_ok=True)

        split_files, dt_lines, dt_txt_content, missing, processed = build_dt_outputs(
            sess["groups"], sess["pdf_map"]
        )

        for fname, fbytes in split_files:
            (dt_dir / fname).write_bytes(fbytes)

        dt_txt_path.write_text(dt_txt_content, encoding="utf-8", newline="")

        self.send_json(
            {
                "ok": True,
                "output_dir": str(out_root),
                "dt_dir": str(dt_dir),
                "dt_txt_path": str(dt_txt_path),
                "processed_co": processed,
                "split_file_count": len(split_files),
                "dt_line_count": len(dt_lines),
                "missing_pdfs": missing,
            }
        )


def get_lan_ip():
    try:
        s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        s.connect(("8.8.8.8", 80))
        ip = s.getsockname()[0]
        s.close()
        return ip
    except Exception:
        try:
            return socket.gethostbyname(socket.gethostname())
        except Exception:
            return "127.0.0.1"


def run_server(port=DEFAULT_PORT):
    server = ThreadingHTTPServer(("0.0.0.0", port), AppHandler)
    lan_ip = get_lan_ip()
    print(f"====================================================")
    print(f"  CO PDF & DT Processor đang chạy:")
    print(f"  - Trên máy này : http://127.0.0.1:{port}")
    print(f"  - Máy khác LAN : http://{lan_ip}:{port}")
    print(f"====================================================")
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nĐang dừng server...")
        server.server_close()


if __name__ == "__main__":
    p = int(sys.argv[1]) if len(sys.argv) > 1 else DEFAULT_PORT
    run_server(p)
