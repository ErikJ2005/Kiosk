"""Kiosk sales & stock tracker.

Every product, sale and delivery is stored in an Excel file
(data/kiosk.xlsx by default). Run with:  python app.py
"""

import io
import os
import threading
from collections import defaultdict
from datetime import date, datetime, time

from flask import Flask, jsonify, render_template, request, send_file
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_FILE = os.environ.get("KIOSK_DATA", os.path.join(BASE_DIR, "data", "kiosk.xlsx"))
CURRENCY = os.environ.get("KIOSK_CURRENCY", "kr")

SHEETS = {
    "Products": ["ID", "Name", "Price", "Low stock alert", "Active", "Created"],
    "Sales": ["ID", "Date", "Product ID", "Product", "Quantity", "Unit price", "Total"],
    "Stock in": ["ID", "Date", "Product ID", "Product", "Quantity", "Note"],
}
DATE_FMT = "yyyy-mm-dd hh:mm"
MONEY_FMT = "#,##0.00"

HEADER_FONT = Font(bold=True, color="FFFFFF")
HEADER_FILL = PatternFill("solid", fgColor="2F5D50")
TOTAL_FONT = Font(bold=True)
LOW_FILL = PatternFill("solid", fgColor="FCE4D6")

app = Flask(__name__)
lock = threading.Lock()


class ApiError(Exception):
    def __init__(self, message, status=400):
        super().__init__(message)
        self.message = message
        self.status = status


@app.errorhandler(ApiError)
def handle_api_error(err):
    return jsonify(error=err.message), err.status


# --------------------------------------------------------------------------
# Excel storage
# --------------------------------------------------------------------------

def style_header(ws, headers):
    for col, name in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col, value=name)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center")
        ws.column_dimensions[get_column_letter(col)].width = max(12, len(name) + 4)
    ws.freeze_panes = "A2"


def load_book():
    if not os.path.exists(DATA_FILE):
        os.makedirs(os.path.dirname(DATA_FILE), exist_ok=True)
        wb = Workbook()
        wb.remove(wb.active)
        for title, headers in SHEETS.items():
            ws = wb.create_sheet(title)
            style_header(ws, headers)
            if title == "Products":
                ws.column_dimensions["B"].width = 28
            else:
                ws.column_dimensions["B"].width = 18
                ws.column_dimensions["D"].width = 28
        save_book(wb)
        return wb
    try:
        return load_workbook(DATA_FILE)
    except PermissionError:
        raise ApiError("Can't read the Excel file. Is it open in Excel? Close it and try again.", 409)


def save_book(wb):
    try:
        wb.save(DATA_FILE)
    except PermissionError:
        raise ApiError(
            "Can't save to the Excel file because it is open in another program. "
            "Close it and try again (use 'Download Excel' to look at the data instead).",
            409,
        )


def rows(ws):
    headers = [c.value for c in ws[1]]
    out = []
    for idx, values in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        if values[0] is None:
            continue
        rec = dict(zip(headers, values))
        rec["_row"] = idx
        out.append(rec)
    return out


def next_id(ws):
    ids = [r["ID"] for r in rows(ws)]
    return (max(ids) if ids else 0) + 1


def append(ws, values, formats=None):
    ws.append(values)
    r = ws.max_row
    for col, fmt in (formats or {}).items():
        ws.cell(row=r, column=col).number_format = fmt


def find(ws, record_id):
    for rec in rows(ws):
        if rec["ID"] == record_id:
            return rec
    return None


def to_dt(value):
    if isinstance(value, datetime):
        return value
    if isinstance(value, date):
        return datetime.combine(value, time())
    if isinstance(value, str) and value:
        return datetime.fromisoformat(value)
    return None


def compute_stock(wb):
    stock_in = defaultdict(int)
    sold = defaultdict(int)
    revenue = defaultdict(float)
    last_sold = {}
    last_in = {}
    for s in rows(wb["Stock in"]):
        pid = s["Product ID"]
        stock_in[pid] += s["Quantity"] or 0
        d = to_dt(s["Date"])
        if d and (pid not in last_in or d > last_in[pid]):
            last_in[pid] = d
    for s in rows(wb["Sales"]):
        pid = s["Product ID"]
        sold[pid] += s["Quantity"] or 0
        revenue[pid] += s["Total"] or 0
        d = to_dt(s["Date"])
        if d and (pid not in last_sold or d > last_sold[pid]):
            last_sold[pid] = d
    return stock_in, sold, revenue, last_sold, last_in


def product_list(wb, include_inactive=True):
    stock_in, sold, revenue, last_sold, last_in = compute_stock(wb)
    out = []
    for p in rows(wb["Products"]):
        active = p["Active"] not in (False, "No", "no", 0)
        if not include_inactive and not active:
            continue
        pid = p["ID"]
        out.append({
            "id": pid,
            "name": p["Name"],
            "price": float(p["Price"] or 0),
            "low_stock": int(p["Low stock alert"] or 0),
            "active": active,
            "stock_in": stock_in[pid],
            "sold": sold[pid],
            "left": stock_in[pid] - sold[pid],
            "revenue": round(revenue[pid], 2),
            "last_sold": last_sold.get(pid),
            "last_in": last_in.get(pid),
        })
    return out


def stock_left(wb, pid):
    stock_in, sold, *_ = compute_stock(wb)
    return stock_in[pid] - sold[pid]


def get_product(wb, pid):
    p = find(wb["Products"], pid)
    if not p:
        raise ApiError("Product not found.", 404)
    return p


# --------------------------------------------------------------------------
# Input helpers
# --------------------------------------------------------------------------

def parse_int(value, field, minimum=None):
    try:
        n = int(value)
    except (TypeError, ValueError):
        raise ApiError(f"{field} must be a whole number.")
    if minimum is not None and n < minimum:
        raise ApiError(f"{field} must be at least {minimum}.")
    return n


def parse_price(value):
    try:
        n = round(float(str(value).replace(",", ".")), 2)
    except (TypeError, ValueError):
        raise ApiError("Price must be a number.")
    if n < 0:
        raise ApiError("Price can't be negative.")
    return n


def parse_date(value):
    """Date from the form (YYYY-MM-DD). Today keeps the current time."""
    if not value:
        return datetime.now().replace(microsecond=0)
    try:
        d = date.fromisoformat(value)
    except ValueError:
        raise ApiError("Invalid date.")
    if d == date.today():
        return datetime.now().replace(microsecond=0)
    return datetime.combine(d, time(12, 0))


def serialize(rec, keys):
    out = {}
    for k_out, k_in in keys.items():
        v = rec[k_in]
        out[k_out] = v.isoformat(sep=" ", timespec="minutes") if isinstance(v, datetime) else v
    return out


# --------------------------------------------------------------------------
# Pages & API
# --------------------------------------------------------------------------

@app.get("/")
def index():
    return render_template("index.html", currency=CURRENCY)


@app.get("/api/state")
def state():
    with lock:
        wb = load_book()
        products = product_list(wb)
        sales = sorted(rows(wb["Sales"]), key=lambda r: r["ID"], reverse=True)[:100]
        stock = sorted(rows(wb["Stock in"]), key=lambda r: r["ID"], reverse=True)[:100]
    for p in products:
        for k in ("last_sold", "last_in"):
            p[k] = p[k].isoformat(sep=" ", timespec="minutes") if p[k] else None
    return jsonify(
        products=products,
        sales=[serialize(s, {"id": "ID", "date": "Date", "product": "Product",
                             "quantity": "Quantity", "total": "Total"}) for s in sales],
        stock_in=[serialize(s, {"id": "ID", "date": "Date", "product": "Product",
                                "quantity": "Quantity", "note": "Note"}) for s in stock],
        currency=CURRENCY,
    )


@app.post("/api/products")
def add_product():
    data = request.get_json(force=True)
    name = (data.get("name") or "").strip()
    if not name:
        raise ApiError("Give the product a name.")
    price = parse_price(data.get("price"))
    low = parse_int(data.get("low_stock") or 0, "Low stock alert", 0)
    initial = parse_int(data.get("initial_stock") or 0, "Starting stock", 0)
    with lock:
        wb = load_book()
        ws = wb["Products"]
        for p in rows(ws):
            if p["Name"].strip().lower() == name.lower():
                if p["Active"] in (False, "No"):
                    raise ApiError(f'"{name}" exists but is hidden. Show it again under Products.')
                raise ApiError(f'A product called "{name}" already exists.')
        pid = next_id(ws)
        now = datetime.now().replace(microsecond=0)
        append(ws, [pid, name, price, low, "Yes", now], {3: MONEY_FMT, 6: DATE_FMT})
        if initial > 0:
            st = wb["Stock in"]
            append(st, [next_id(st), now, pid, name, initial, "Starting stock"], {2: DATE_FMT})
        save_book(wb)
    return jsonify(ok=True, id=pid)


@app.put("/api/products/<int:pid>")
def update_product(pid):
    data = request.get_json(force=True)
    with lock:
        wb = load_book()
        ws = wb["Products"]
        p = get_product(wb, pid)
        r = p["_row"]
        if "name" in data:
            name = (data["name"] or "").strip()
            if not name:
                raise ApiError("Name can't be empty.")
            for other in rows(ws):
                if other["ID"] != pid and other["Name"].strip().lower() == name.lower():
                    raise ApiError(f'A product called "{name}" already exists.')
            ws.cell(row=r, column=2, value=name)
        if "price" in data:
            ws.cell(row=r, column=3, value=parse_price(data["price"])).number_format = MONEY_FMT
        if "low_stock" in data:
            ws.cell(row=r, column=4, value=parse_int(data["low_stock"] or 0, "Low stock alert", 0))
        if "active" in data:
            ws.cell(row=r, column=5, value="Yes" if data["active"] else "No")
        save_book(wb)
    return jsonify(ok=True)


@app.delete("/api/products/<int:pid>")
def delete_product(pid):
    with lock:
        wb = load_book()
        p = get_product(wb, pid)
        used = any(s["Product ID"] == pid for s in rows(wb["Sales"])) or any(
            s["Product ID"] == pid for s in rows(wb["Stock in"]))
        if used:
            # Keep history intact: hide instead of deleting.
            wb["Products"].cell(row=p["_row"], column=5, value="No")
            result = "hidden"
        else:
            wb["Products"].delete_rows(p["_row"])
            result = "deleted"
        save_book(wb)
    return jsonify(ok=True, result=result)


@app.post("/api/sales")
def add_sale():
    data = request.get_json(force=True)
    items = data.get("items") or []
    if not items:
        raise ApiError("The cart is empty.")
    with lock:
        wb = load_book()
        ws = wb["Sales"]
        wanted = defaultdict(int)
        for item in items:
            wanted[parse_int(item.get("product_id"), "Product", 1)] += parse_int(
                item.get("quantity"), "Quantity", 1)
        prods = {}
        for pid, qty in wanted.items():
            p = get_product(wb, pid)
            left = stock_left(wb, pid)
            if qty > left:
                raise ApiError(
                    f'Only {left} of "{p["Name"]}" left in stock. '
                    "Register the delivery under 'Stock in' first.")
            prods[pid] = p
        now = datetime.now().replace(microsecond=0)
        sid = next_id(ws)
        total = 0.0
        for pid, qty in wanted.items():
            p = prods[pid]
            price = float(p["Price"] or 0)
            line = round(price * qty, 2)
            total += line
            append(ws, [sid, now, pid, p["Name"], qty, price, line],
                   {2: DATE_FMT, 6: MONEY_FMT, 7: MONEY_FMT})
            sid += 1
        save_book(wb)
    return jsonify(ok=True, total=round(total, 2))


@app.post("/api/stock")
def add_stock():
    data = request.get_json(force=True)
    pid = parse_int(data.get("product_id"), "Product", 1)
    qty = parse_int(data.get("quantity"), "Quantity", 1)
    note = (data.get("note") or "").strip()
    when = parse_date(data.get("date"))
    with lock:
        wb = load_book()
        p = get_product(wb, pid)
        ws = wb["Stock in"]
        append(ws, [next_id(ws), when, pid, p["Name"], qty, note], {2: DATE_FMT})
        save_book(wb)
    return jsonify(ok=True)


@app.delete("/api/sales/<int:sid>")
def delete_sale(sid):
    with lock:
        wb = load_book()
        rec = find(wb["Sales"], sid)
        if not rec:
            raise ApiError("Sale not found.", 404)
        wb["Sales"].delete_rows(rec["_row"])
        save_book(wb)
    return jsonify(ok=True)


@app.delete("/api/stock/<int:sid>")
def delete_stock(sid):
    with lock:
        wb = load_book()
        rec = find(wb["Stock in"], sid)
        if not rec:
            raise ApiError("Entry not found.", 404)
        if stock_left(wb, rec["Product ID"]) - (rec["Quantity"] or 0) < 0:
            raise ApiError("Can't remove this delivery: more has already been sold than would be left.")
        wb["Stock in"].delete_rows(rec["_row"])
        save_book(wb)
    return jsonify(ok=True)


# --------------------------------------------------------------------------
# Excel report
# --------------------------------------------------------------------------

def in_range(d, start, end):
    d = to_dt(d)
    if d is None:
        return False
    return (start is None or d.date() >= start) and (end is None or d.date() <= end)


def write_table(ws, headers, data, formats=None, widths=None):
    style_header(ws, headers)
    for row in data:
        ws.append(row)
        r = ws.max_row
        for col, fmt in (formats or {}).items():
            ws.cell(row=r, column=col).number_format = fmt
    for col, w in (widths or {}).items():
        ws.column_dimensions[col].width = w


@app.get("/api/report.xlsx")
def report():
    start = date.fromisoformat(request.args["from"]) if request.args.get("from") else None
    end = date.fromisoformat(request.args["to"]) if request.args.get("to") else None
    with lock:
        wb = load_book()
        products = product_list(wb)
        sales = [s for s in rows(wb["Sales"]) if in_range(s["Date"], start, end)]
        stock = [s for s in rows(wb["Stock in"]) if in_range(s["Date"], start, end)]

    period_in = defaultdict(int)
    period_sold = defaultdict(int)
    period_rev = defaultdict(float)
    for s in stock:
        period_in[s["Product ID"]] += s["Quantity"] or 0
    for s in sales:
        period_sold[s["Product ID"]] += s["Quantity"] or 0
        period_rev[s["Product ID"]] += s["Total"] or 0

    out = Workbook()
    ws = out.active
    ws.title = "Summary"
    period = (f"{start or 'start'} to {end or 'today'}" if (start or end) else "All time")
    ws.append([f"Kiosk report – {period}"])
    ws["A1"].font = Font(bold=True, size=14)
    ws.append([f"Created {datetime.now():%Y-%m-%d %H:%M}"])
    ws.append([])
    headers = ["Product", "Price", "Received (period)", "Sold (period)",
               f"Revenue (period, {CURRENCY})", "In stock now", "Last sold", "Last stock in"]
    for col, name in enumerate(headers, start=1):
        c = ws.cell(row=4, column=col, value=name)
        c.font = HEADER_FONT
        c.fill = HEADER_FILL
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    ws.freeze_panes = "A5"
    shown = [p for p in products if p["active"] or period_in[p["id"]] or period_sold[p["id"]]]
    for p in sorted(shown, key=lambda p: p["name"].lower()):
        ws.append([p["name"], p["price"], period_in[p["id"]], period_sold[p["id"]],
                   round(period_rev[p["id"]], 2), p["left"], p["last_sold"], p["last_in"]])
        r = ws.max_row
        ws.cell(row=r, column=2).number_format = MONEY_FMT
        ws.cell(row=r, column=5).number_format = MONEY_FMT
        ws.cell(row=r, column=7).number_format = DATE_FMT
        ws.cell(row=r, column=8).number_format = DATE_FMT
        if p["left"] <= p["low_stock"]:
            for col in range(1, 9):
                ws.cell(row=r, column=col).fill = LOW_FILL
    last = max(ws.max_row, 5)
    ws.append(["TOTAL", None, f"=SUM(C5:C{last})", f"=SUM(D5:D{last})",
               f"=SUM(E5:E{last})", f"=SUM(F5:F{last})"])
    for col in range(1, 7):
        ws.cell(row=ws.max_row, column=col).font = TOTAL_FONT
    ws.cell(row=ws.max_row, column=5).number_format = MONEY_FMT
    ws.append([])
    ws.append(["Rows highlighted in orange are at or below their low-stock alert."])
    for col, w in zip("ABCDEFGH", (28, 10, 12, 12, 16, 12, 17, 17)):
        ws.column_dimensions[col].width = w
    ws.row_dimensions[4].height = 32

    sales.sort(key=lambda s: to_dt(s["Date"]))
    write_table(
        out.create_sheet("Sales"),
        ["Date", "Product", "Quantity", "Unit price", "Total"],
        [[to_dt(s["Date"]), s["Product"], s["Quantity"], s["Unit price"], s["Total"]] for s in sales],
        {1: DATE_FMT, 4: MONEY_FMT, 5: MONEY_FMT}, {"A": 18, "B": 28},
    )
    stock.sort(key=lambda s: to_dt(s["Date"]))
    write_table(
        out.create_sheet("Stock in"),
        ["Date", "Product", "Quantity", "Note"],
        [[to_dt(s["Date"]), s["Product"], s["Quantity"], s["Note"]] for s in stock],
        {1: DATE_FMT}, {"A": 18, "B": 28, "D": 30},
    )

    # Units sold per day per product
    names = sorted({s["Product"] for s in sales}, key=str.lower)
    by_day = defaultdict(lambda: defaultdict(int))
    rev_day = defaultdict(float)
    for s in sales:
        d = to_dt(s["Date"]).date()
        by_day[d][s["Product"]] += s["Quantity"] or 0
        rev_day[d] += s["Total"] or 0
    daily_rows = [[d] + [by_day[d].get(n, 0) for n in names] + [round(rev_day[d], 2)]
                  for d in sorted(by_day)]
    write_table(
        out.create_sheet("Sales per day"),
        ["Date"] + names + [f"Revenue ({CURRENCY})"],
        daily_rows, {1: "yyyy-mm-dd", len(names) + 2: MONEY_FMT}, {"A": 12},
    )

    buf = io.BytesIO()
    out.save(buf)
    buf.seek(0)
    suffix = f"{start or ''}_{end or ''}".strip("_") or datetime.now().strftime("%Y-%m-%d")
    return send_file(
        buf, as_attachment=True, download_name=f"kiosk-report-{suffix}.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


if __name__ == "__main__":
    host = os.environ.get("KIOSK_HOST", "0.0.0.0")
    port = int(os.environ.get("KIOSK_PORT", "5000"))
    print(f"Kiosk is running. Open http://localhost:{port} in your browser.")
    print(f"Data is saved in {DATA_FILE}")
    app.run(host=host, port=port, debug=False)
