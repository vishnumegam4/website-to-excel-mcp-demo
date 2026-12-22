"""Scoped report preparation, independent human approval, and workbook export."""
from __future__ import annotations

from decimal import Decimal
from hashlib import sha256
from html.parser import HTMLParser
from pathlib import Path
from datetime import datetime, timezone
from contextlib import contextmanager
import json
import os
import re
import urllib.request
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parent
HEADERS = ["SKU", "Product", "Quantity", "Unit price (INR)"]
ALLOWED_URL = "http://127.0.0.1:8765/catalog.html"
MAX_BYTES = 100_000
MAX_ROWS = 1000

def state_dir():
    path = Path(os.environ.get("REPORT_AGENT_STATE", ROOT / ".state"))
    path.mkdir(parents=True, exist_ok=True)
    return path

def audit(action, report_id=None, result="ok"):
    event = {"time": datetime.now(timezone.utc).isoformat(), "action": action,
             "report_id": report_id, "result": result}
    with (state_dir() / "audit.jsonl").open("a", encoding="utf-8") as f:
        f.write(json.dumps(event) + "\n")

class CatalogParser(HTMLParser):
    def __init__(self):
        super().__init__()
        self.in_table = False
        self.in_cell = False
        self.row = None
        self.cell = ""
        self.rows = []
    def handle_starttag(self, tag, attrs):
        if tag == "table" and dict(attrs).get("id") == "catalog":
            self.in_table = True
        elif self.in_table and tag == "tr":
            self.row = []
        elif self.in_table and self.row is not None and tag in ("td", "th"):
            self.in_cell = True
            self.cell = ""
    def handle_data(self, data):
        if self.in_cell:
            self.cell += data
    def handle_endtag(self, tag):
        if self.in_cell and tag in ("td", "th"):
            self.row.append(self.cell.strip())
            self.in_cell = False
        elif self.in_table and tag == "tr" and self.row is not None:
            self.rows.append(self.row)
            self.row = None
        elif tag == "table":
            self.in_table = False

class NoRedirect(urllib.request.HTTPRedirectHandler):
    def redirect_request(self, req, fp, code, msg, headers, newurl):
        return None

def read_source(source):
    if source == "fixture":
        data = (ROOT / "demo" / "catalog.html").read_bytes()
    elif source == "local-http":
        opener = urllib.request.build_opener(urllib.request.ProxyHandler({}), NoRedirect())
        with opener.open(ALLOWED_URL, timeout=5) as response:
            data = response.read(MAX_BYTES + 1)
    else:
        raise ValueError("Only fixture or local-http source allowed")
    if len(data) > MAX_BYTES:
        raise ValueError("Source exceeds byte limit")
    return data.decode("utf-8")

def parse_catalog(html):
    if len(html.encode("utf-8")) > MAX_BYTES:
        raise ValueError("Source exceeds byte limit")
    parser = CatalogParser()
    parser.feed(html)
    rows = parser.rows
    if not rows or rows[0] != HEADERS or len(rows) < 2:
        raise ValueError("Expected catalogue headers and at least one data row")
    if len(rows) - 1 > MAX_ROWS:
        raise ValueError("Too many rows")
    items, seen = [], set()
    for row in rows[1:]:
        if len(row) != 4:
            raise ValueError("Unexpected column count")
        sku, product, quantity, price = row
        if not re.fullmatch(r"[A-Za-z0-9_-]{1,32}", sku) or sku in seen:
            raise ValueError("Invalid or duplicate SKU")
        if not product or len(product) > 200 or product.lstrip().startswith(("=", "+", "-", "@")):
            raise ValueError("Invalid product label")
        if not re.fullmatch(r"[0-9]{1,6}", quantity):
            raise ValueError("Invalid quantity")
        if not re.fullmatch(r"[0-9]{1,7}(?:\.[0-9]{1,2})?", price):
            raise ValueError("Invalid unit price")
        q, p = int(quantity), Decimal(price)
        seen.add(sku)
        items.append({"sku": sku, "product": product, "quantity": q,
                      "unit_price": format(p, ".2f"), "line_total": format(p*q, ".2f")})
    return items

def canonical(data):
    return json.dumps(data, ensure_ascii=False, sort_keys=True, separators=(",", ":")).encode()

def report_digest(data):
    return sha256(canonical(data)).hexdigest()

def report_path(report_id):
    if not re.fullmatch(r"[0-9a-f]{64}", report_id):
        raise ValueError("Invalid report ID")
    return state_dir() / f"{report_id}.json"

def prepare(source="fixture"):
    try:
        items = parse_catalog(read_source(source))
        draft = {"source":source, "items":items, "count":len(items),
                 "total_inr":format(sum(Decimal(x["line_total"]) for x in items), ".2f")}
        report_id = report_digest(draft)
        path = report_path(report_id)
        if not path.exists():
            path.write_bytes(canonical(draft))
        audit("prepare", report_id)
        return {"report_id":report_id, **draft, "approval_required":True}
    except Exception:
        audit("prepare", result="rejected")
        raise

def load_report(report_id):
    draft = json.loads(report_path(report_id).read_text(encoding="utf-8"))
    if report_digest(draft) != report_id:
        raise ValueError("Report content changed; prepare a new report")
    return draft

def approval_path(report_id):
    report_path(report_id)
    return state_dir() / f"{report_id}.approval"

def approve_human(report_id):
    draft = load_report(report_id)
    print(json.dumps(draft, indent=2))
    if input(f"Type APPROVE {report_id} to authorize this exact workbook: ").strip() != f"APPROVE {report_id}":
        audit("approval", report_id, "denied")
        return False
    approval_path(report_id).write_text(report_id, encoding="utf-8")
    audit("approval", report_id)
    return True

@contextmanager
def export_lock(report_id):
    report_path(report_id)
    lock = state_dir() / f"{report_id}.lock"
    with lock.open("x", encoding="utf-8"):
        try:
            yield
        finally:
            lock.unlink()

def export(report_id):
    try:
        with export_lock(report_id):
            return _export_locked(report_id)
    except Exception:
        audit("export", report_id if re.fullmatch(r"[0-9a-f]{64}",report_id) else None, "rejected")
        raise

def _export_locked(report_id):
    draft = load_report(report_id)
    approval = approval_path(report_id)
    out = state_dir() / f"report-{report_id[:12]}.xlsx"
    if out.exists():
        raise FileExistsError("Workbook already exists; will not overwrite")
    if not approval.is_file() or approval.read_text() != report_id:
        raise PermissionError("Human approval required via separate approve.py command")
    wb = Workbook()
    ws = wb.active
    ws.title = "Catalogue"
    ws.append(HEADERS + ["Line total (INR)"])
    for item in draft["items"]:
        ws.append([item["sku"], item["product"], item["quantity"], float(item["unit_price"]),
                   float(item["line_total"])])
    ws.append(["", "TOTAL", "", "", float(draft["total_inr"])])
    for cell in ws[1]:
        cell.fill = PatternFill("solid", fgColor="145C5D")
        cell.font = Font(color="FFFFFF", bold=True)
    for row in ws.iter_rows(min_row=2, min_col=4, max_col=5):
        for cell in row:
            cell.number_format = '#,##0.00'
    for n, width in enumerate((16, 35, 14, 22, 22), 1):
        ws.column_dimensions[get_column_letter(n)].width = width
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:E{ws.max_row-1}"
    for cell in ws[ws.max_row]:
        cell.font = Font(bold=True)
    wb.save(out)
    approval.unlink()
    audit("export", report_id)
    return {"report_id":report_id, "workbook":str(out), "rows":draft["count"],
            "total_inr":draft["total_inr"]}
