from flask import Flask, request, render_template_string, send_file, url_for, abort
from openpyxl import load_workbook, Workbook
from reportlab.pdfgen import canvas
from reportlab.graphics.barcode import createBarcodeDrawing
from reportlab.graphics import renderPDF
from reportlab.lib.units import mm
from datetime import datetime
from pathlib import Path
from io import BytesIO
import threading
import socket
import shutil
import os
import re
import html


# =========================================================
# PATHS AND SETTINGS
# =========================================================
ROOT = Path(__file__).resolve().parent.parent
EXCEL_DIR = ROOT / "Excel"
BARCODE_DIR = ROOT / "Barcodes"
DB_FILE = EXCEL_DIR / "Parcel_Tracking_Template.xlsx"

LOCK = threading.RLock()

MASTER_HEADERS = [
    "Barcode_ID", "From_Address", "To_Address", "Invoice_Number",
    "Part_Name", "Part_Code",
    "Total_Boxes", "Quantity", "Created_Date",
]
SCAN_HEADERS = MASTER_HEADERS + ["Scan_Date", "Scan_Time"]
CUSTOMER_HEADERS = ["Customer_ID", "Customer_Name", "Mobile_Number", "Email", "Full_Address"]

app = Flask(__name__)
app.secret_key = "local-parcel-tracker"


# =========================================================
# HELPERS
# =========================================================
def clean_barcode(value):
    """Normalize barcode IDs read from Excel (handles ints, floats like 2612281.0, and strings)."""
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    text = re.sub(r"\s+", "", str(value)).strip().upper()
    if re.fullmatch(r"\d+\.0+", text):
        text = text.split(".", 1)[0]
    return text


def ensure_folders():
    EXCEL_DIR.mkdir(parents=True, exist_ok=True)
    BARCODE_DIR.mkdir(parents=True, exist_ok=True)


def save_workbook(wb):
    """Safely save an Excel workbook on Windows."""
    ensure_folders()

    buffer = BytesIO()
    wb.save(buffer)
    buffer.seek(0)

    if DB_FILE.exists():
        with DB_FILE.open("r+b") as target:
            target.seek(0)
            shutil.copyfileobj(buffer, target)
            target.truncate()
            target.flush()
            os.fsync(target.fileno())
    else:
        with DB_FILE.open("xb") as target:
            shutil.copyfileobj(buffer, target)
            target.flush()
            os.fsync(target.fileno())


def ensure_workbook():
    ensure_folders()

    if not DB_FILE.exists():
        wb = Workbook()
        ws = wb.active
        ws.title = "Parcel_Master"
        ws.append(MASTER_HEADERS)

        ws_scan = wb.create_sheet("Scan_Records")
        ws_scan.append(SCAN_HEADERS)

        ws_customers = wb.create_sheet("Customers")
        ws_customers.append(CUSTOMER_HEADERS)

        save_workbook(wb)
        wb.close()
        return

    wb = load_workbook(DB_FILE)
    changed = False

    if "Parcel_Master" not in wb.sheetnames:
        ws = wb.create_sheet("Parcel_Master", 0)
        ws.append(MASTER_HEADERS)
        changed = True

    if "Scan_Records" not in wb.sheetnames:
        ws = wb.create_sheet("Scan_Records")
        ws.append(SCAN_HEADERS)
        changed = True

    if "Customers" not in wb.sheetnames:
        ws = wb.create_sheet("Customers")
        ws.append(CUSTOMER_HEADERS)
        changed = True

    # Remove obsolete columns from existing workbooks while preserving all other data.
    for sheet_name in ("Parcel_Master", "Scan_Records"):
        ws = wb[sheet_name]
        for col in range(ws.max_column, 0, -1):
            header = str(ws.cell(1, col).value or "").strip()
            if header in ("Material_Quality", "Box_Quality"):
                ws.delete_cols(col, 1)
                changed = True

    for sheet_name, headers in (
        ("Parcel_Master", MASTER_HEADERS),
        ("Scan_Records", SCAN_HEADERS),
        ("Customers", CUSTOMER_HEADERS),
    ):
        ws = wb[sheet_name]
        existing_headers = [
            str(ws.cell(1, col).value or "").strip()
            for col in range(1, ws.max_column + 1)
        ]
        if not any(existing_headers):
            for col, header in enumerate(headers, start=1):
                ws.cell(1, col).value = header
            changed = True
            continue

        if sheet_name == "Scan_Records":
            for required_column in ("Quantity", "Created_Date"):
                if required_column not in existing_headers:
                    insert_at = existing_headers.index("Scan_Date") if "Scan_Date" in existing_headers else len(existing_headers)
                    ws.insert_cols(insert_at + 1, 1)
                    ws.cell(1, insert_at + 1).value = required_column
                    existing_headers.insert(insert_at, required_column)
                    changed = True

        for header in headers:
            if header not in existing_headers:
                ws.cell(1, ws.max_column + 1).value = header
                existing_headers.append(header)
                changed = True

    for sheet_name in ("Parcel_Master", "Scan_Records"):
        ws = wb[sheet_name]
        headers_now = [str(ws.cell(1, col).value or "").strip() for col in range(1, ws.max_column + 1)]
        try:
            barcode_col = headers_now.index("Barcode_ID") + 1
            created_col = headers_now.index("Created_Date") + 1
        except ValueError:
            continue
        for row_number in range(2, ws.max_row + 1):
            if ws.cell(row_number, created_col).value in (None, ""):
                barcode_value = clean_barcode(ws.cell(row_number, barcode_col).value)
                match = re.match(r"^(\d{8})PAR", barcode_value, re.IGNORECASE)
                if match:
                    try:
                        ws.cell(row_number, created_col).value = datetime.strptime(match.group(1), "%Y%m%d").date()
                        changed = True
                    except ValueError:
                        pass

    if changed:
        save_workbook(wb)

    wb.close()


def header_columns(ws):
    """Return worksheet header names mapped to their actual 1-based columns."""
    result = {}
    for col in range(1, ws.max_column + 1):
        name = str(ws.cell(1, col).value or "").strip()
        if name and name not in result:
            result[name] = col
    return result


def row_as_dict(ws, row_number):
    """Read a worksheet row by header name, not by assumed column order."""
    columns = header_columns(ws)
    return {name: ws.cell(row_number, col).value for name, col in columns.items()}


def append_by_headers(ws, record, required_headers=None):
    """Append values into the correct columns even if an older sheet is reordered."""
    columns = header_columns(ws)
    if required_headers:
        missing = [name for name in required_headers if name not in columns]
        if missing:
            raise ValueError("Missing Excel columns: " + ", ".join(missing))
    new_row = ws.max_row + 1
    for name, value in record.items():
        if name in columns:
            cell = ws.cell(new_row, columns[name])
            if name == "Barcode_ID":
                cell.value = str(value)
                cell.number_format = "@"  # Force text format in Excel
            else:
                cell.value = value
    return new_row


def next_barcode_id(ws):
    """Generate exactly 10 digits: YYMMDD + 4-digit daily serial (2612280001)."""
    today = datetime.now().strftime("%y%m%d")
    highest = 0
    existing_today = set()
    barcode_col = header_columns(ws).get("Barcode_ID")
    if barcode_col is None:
        raise ValueError("Parcel_Master is missing the Barcode_ID column.")

    pattern = re.compile(rf"^{re.escape(today)}(\d{{4}})$")
    for row in ws.iter_rows(min_row=2, min_col=barcode_col, max_col=barcode_col, values_only=True):
        value = clean_barcode(row[0])
        if value:
            existing_today.add(value)
        match = pattern.fullmatch(value)
        if match:
            highest = max(highest, int(match.group(1)))

    next_num = highest + 1
    while next_num <= 9999:
        candidate = f"{today}{next_num:04d}"
        if candidate not in existing_today:
            return candidate
        next_num += 1
    raise ValueError("Today's barcode serial limit (9999) has been reached.")


def get_sheet_count(ws):
    count = 0
    for row in ws.iter_rows(min_row=2, values_only=True):
        if any(cell not in (None, "") for cell in row):
            count += 1
    return count


def load_customers(read_only=True):
    """Return saved customers without changing existing customer IDs."""
    ensure_workbook()
    wb = load_workbook(DB_FILE, read_only=read_only, data_only=True)
    ws = wb["Customers"]
    customer_columns = header_columns(ws)
    customers = []
    for row_no in range(2, ws.max_row + 1):
        customer_id = ws.cell(row_no, customer_columns.get("Customer_ID", 1)).value
        if not customer_id:
            continue
        customers.append({
            name: ws.cell(row_no, col).value
            for name, col in customer_columns.items()
        })
    wb.close()
    return customers


def next_customer_id(ws):
    highest = 0
    customer_col = header_columns(ws).get("Customer_ID")
    if customer_col is None:
        raise ValueError("Customers sheet is missing Customer_ID column.")
    for row_no in range(2, ws.max_row + 1):
        match = re.fullmatch(r"CUS(\d+)", str(ws.cell(row_no, customer_col).value or "").strip().upper())
        if match:
            highest = max(highest, int(match.group(1)))
    return f"CUS{highest + 1:06d}"


def load_sheet_rows(sheet_name):
    with LOCK:
        ensure_workbook()
        wb = load_workbook(DB_FILE, read_only=True, data_only=True)
        ws = wb[sheet_name]
        cols = header_columns(ws)
        rows = []
        for r in range(2, ws.max_row + 1):
            rec = {name: ws.cell(r, col).value for name, col in cols.items()}
            if any(v not in (None, "") for v in rec.values()):
                if "Barcode_ID" in rec:
                    rec["Barcode_ID"] = clean_barcode(rec["Barcode_ID"])
                rows.append(rec)
        wb.close()
        return rows


# =========================================================
# SHIPPING LABEL PDF
# =========================================================
def make_label_pdf(records):
    """Create professional 100 x 75 mm labels: combined PDF + one PDF per barcode."""
    ensure_folders()
    filename = f"Parcel_Labels_{datetime.now():%Y%m%d_%H%M%S_%f}.pdf"
    combined_path = BARCODE_DIR / filename
    page_w, page_h = 100 * mm, 75 * mm

    NAVY = (0.055, 0.13, 0.23)
    BLUE = (0.10, 0.34, 0.58)
    LIGHT_BLUE = (0.91, 0.95, 0.98)
    MID_GREY = (0.43, 0.48, 0.54)
    DARK = (0.10, 0.13, 0.17)
    BORDER = (0.76, 0.81, 0.86)
    WHITE = (1, 1, 1)

    def fill(pdf, color):
        pdf.setFillColorRGB(*color)

    def stroke(pdf, color):
        pdf.setStrokeColorRGB(*color)

    def fit_text(pdf, text, max_width, font="Helvetica", size=6.5):
        value = str(text if text not in (None, "") else "-")
        pdf.setFont(font, size)
        if pdf.stringWidth(value, font, size) <= max_width:
            return value
        suffix = "..."
        while value and pdf.stringWidth(value + suffix, font, size) > max_width:
            value = value[:-1]
        return value + suffix if value else "-"

    def wrap_text(pdf, text, max_width, font="Helvetica", size=6.1, max_lines=3):
        words = str(text if text not in (None, "") else "-").split()
        lines, current = [], ""
        for word in words:
            if pdf.stringWidth(word, font, size) > max_width:
                if current:
                    lines.append(current)
                    current = ""
                piece = ""
                for char in word:
                    if pdf.stringWidth(piece + char, font, size) <= max_width:
                        piece += char
                    else:
                        if piece:
                            lines.append(piece)
                        piece = char
                current = piece
                continue

            candidate = f"{current} {word}".strip()
            if pdf.stringWidth(candidate, font, size) <= max_width:
                current = candidate
            else:
                if current:
                    lines.append(current)
                current = word

        if current:
            lines.append(current)

        if len(lines) > max_lines:
            lines = lines[:max_lines]
            lines[-1] = fit_text(pdf, lines[-1] + "...", max_width, font, size)
        return lines or ["-"]

    def address_card(pdf, x, y, width, height, heading, address):
        fill(pdf, LIGHT_BLUE)
        pdf.roundRect(x, y, width, height, 1.8 * mm, fill=1, stroke=0)
        fill(pdf, BLUE)
        pdf.setFont("Helvetica-Bold", 6.5)
        pdf.drawString(x + 2.2 * mm, y + height - 4.5 * mm, heading)

        fill(pdf, DARK)
        lines = wrap_text(pdf, address, width - 4.4 * mm)
        for i, line in enumerate(lines):
            pdf.setFont("Helvetica", 6.1)
            pdf.drawString(
                x + 2.2 * mm,
                y + height - 8.5 * mm - i * 3.2 * mm,
                line
            )

    def draw_label(pdf, rec):
        barcode_id = clean_barcode(rec["Barcode_ID"])

        fill(pdf, WHITE)
        pdf.rect(0, 0, page_w, page_h, fill=1, stroke=0)
        stroke(pdf, BORDER)
        pdf.setLineWidth(0.65)
        pdf.roundRect(2.2 * mm, 2.2 * mm, page_w - 4.4 * mm,
                      page_h - 4.4 * mm, 2 * mm, fill=0, stroke=1)

        fill(pdf, NAVY)
        pdf.roundRect(2.2 * mm, page_h - 14 * mm, page_w - 4.4 * mm,
                      11.8 * mm, 2 * mm, fill=1, stroke=0)
        pdf.rect(2.2 * mm, page_h - 14 * mm, page_w - 4.4 * mm,
                 3 * mm, fill=1, stroke=0)
        fill(pdf, WHITE)
        pdf.setFont("Helvetica-Bold", 10.5)
        pdf.drawString(5 * mm, page_h - 7.7 * mm, "PARCELTRACK")
        pdf.setFont("Helvetica-Bold", 6)
        pdf.drawRightString(page_w - 5 * mm, page_h - 7.4 * mm, "SHIPPING LABEL")
        pdf.setFont("Helvetica", 5.2)
        pdf.drawRightString(page_w - 5 * mm, page_h - 10.2 * mm, "HANDLE WITH CARE")

        margin, gap = 5 * mm, 3 * mm
        card_y, card_h = 43 * mm, 14 * mm
        card_w = (page_w - 2 * margin - gap) / 2
        address_card(pdf, margin, card_y, card_w, card_h,
                     "FROM / SENDER", rec.get("From_Address"))
        address_card(pdf, margin + card_w + gap, card_y, card_w, card_h,
                     "TO / RECEIVER", rec.get("To_Address"))

        info_x, info_y = margin, 30 * mm
        info_w, info_h = page_w - 2 * margin, 10.5 * mm
        stroke(pdf, BORDER)
        pdf.setLineWidth(0.55)
        pdf.roundRect(info_x, info_y, info_w, info_h, 1.5 * mm, fill=0, stroke=1)

        for x in (info_x + 33 * mm, info_x + 66 * mm):
            stroke(pdf, BORDER)
            pdf.line(x, info_y + 1.5 * mm, x, info_y + info_h - 1.5 * mm)

        fields = [
            (info_x + 2.2 * mm, "INVOICE NO.", rec.get("Invoice_Number", "-"), 29 * mm),
            (info_x + 35 * mm, "PART NAME", rec.get("Part_Name", "-"), 29 * mm),
            (info_x + 68 * mm, "PART CODE", rec.get("Part_Code", "-"), 24 * mm),
        ]
        for x, heading, value, width in fields:
            fill(pdf, MID_GREY)
            pdf.setFont("Helvetica-Bold", 5.2)
            pdf.drawString(x, info_y + 7.2 * mm, heading)
            fill(pdf, DARK)
            pdf.setFont("Helvetica-Bold", 6.1)
            pdf.drawString(
                x, info_y + 3 * mm,
                fit_text(pdf, value, width, "Helvetica-Bold", 6.1)
            )

        box_no = rec.get("Box_Number")
        total_boxes = rec.get("Total_Boxes", 1)
        box_text = f"BOX {box_no} OF {total_boxes}" if box_no else f"TOTAL BOXES: {total_boxes}"
        quantity_text = f"QTY: {rec.get('Quantity') or '-'}"
        fill(pdf, BLUE)
        pdf.setFont("Helvetica-Bold", 6.2)
        pdf.drawString(margin, 27.5 * mm, quantity_text)
        pdf.drawRightString(page_w - margin, 27.5 * mm, box_text)

        drawing = createBarcodeDrawing(
            "Code128",
            value=barcode_id,
            barHeight=16 * mm,
            barWidth=0.60,
            humanReadable=False,
            quiet=True,
        )
        barcode_x = (page_w - drawing.width) / 2
        pdf.saveState()
        pdf.translate(barcode_x, 7 * mm)
        renderPDF.draw(drawing, pdf, 0, 0)
        pdf.restoreState()

        fill(pdf, NAVY)
        pdf.setFont("Helvetica-Bold", 8)
        pdf.drawCentredString(page_w / 2, 4.6 * mm, barcode_id)
        fill(pdf, MID_GREY)
        pdf.setFont("Helvetica", 4.8)
        pdf.drawCentredString(page_w / 2, 2.6 * mm,
                              "SCAN BARCODE FOR PARCEL TRACKING")
        pdf.showPage()

    combined_pdf = canvas.Canvas(str(combined_path), pagesize=(page_w, page_h))
    individual_paths = []

    for index, rec in enumerate(records, start=1):
        label_record = dict(rec)
        label_record["Box_Number"] = index

        draw_label(combined_pdf, label_record)

        barcode_id = clean_barcode(rec["Barcode_ID"])
        individual_path = BARCODE_DIR / f"{barcode_id}.pdf"
        individual_pdf = canvas.Canvas(str(individual_path), pagesize=(page_w, page_h))
        draw_label(individual_pdf, label_record)
        individual_pdf.save()
        individual_paths.append(individual_path)

    combined_pdf.save()
    return combined_path, individual_paths


# =========================================================
# COMMON HTML
# =========================================================
BASE_STYLE = """
*{box-sizing:border-box}
:root{--navy:#10243a;--navy2:#173b5e;--blue:#1769aa;--blue2:#eaf3fb;--ink:#172b3f;--muted:#64748b;--line:#dce5ee;--bg:#f2f6fa;--green:#07845b}
body{margin:0;background:var(--bg);color:var(--ink);font-family:Inter,Segoe UI,Arial,sans-serif;font-size:14px}
.top{background:linear-gradient(110deg,var(--navy),var(--navy2));color:#fff;padding:20px 28px;box-shadow:0 3px 14px rgba(15,35,55,.16)}
.topin{max-width:1320px;margin:auto;display:flex;justify-content:space-between;align-items:center;gap:16px;flex-wrap:wrap}
.brand{font-weight:800;font-size:22px;letter-spacing:.2px}
.nav{display:flex;gap:7px;flex-wrap:wrap}
.nav a{color:#e7f1fa;text-decoration:none;padding:9px 12px;border-radius:8px;font-size:13px;font-weight:600}
.nav a:hover{background:rgba(255,255,255,.13);color:#fff}
.wrap{max-width:1320px;margin:30px auto;padding:0 22px 42px}
.muted{color:var(--muted);font-size:14px;line-height:1.6}
.card{background:#fff;border:1px solid var(--line);border-radius:14px;padding:24px;margin:0 0 18px;box-shadow:0 7px 24px rgba(24,54,80,.055)}
.btn,button{display:inline-flex;align-items:center;justify-content:center;gap:7px;background:var(--blue);color:#fff;text-decoration:none;border:0;border-radius:8px;padding:11px 16px;font-weight:700;font-size:13px;cursor:pointer;transition:background .15s,filter .15s,transform .15s;margin:4px 7px 4px 0;white-space:nowrap}
.btn:hover,button:hover{filter:brightness(.94);transform:translateY(-1px)}
form button,form .btn{vertical-align:middle}
form:not(.history-tools) button{margin-top:10px}
td .btn{margin:3px 6px 3px 0}
.btn:last-child,button:last-child{margin-right:0}
.action-group{display:flex;align-items:center;gap:8px;flex-wrap:wrap}
.action-group .btn{margin:0}
.history-tools{align-items:center}
.history-tools button,.history-tools .btn{margin:0}
form.search-form{display:flex;align-items:end;gap:10px;flex-wrap:wrap}
form.search-form input{flex:1 1 280px;margin:0}
form.search-form button,form.search-form .btn{margin:0}
.btn.secondary{background:#eaf1f7;color:#214b70;border:1px solid #d7e4ef}
.btn.green{background:var(--green)}
.grid{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:18px}
input,select,textarea{width:100%;padding:12px 13px;border:1px solid #cbd7e2;border-radius:8px;margin-top:7px;font-size:14px;color:var(--ink);background:#fff;outline:none}
input:focus,select:focus,textarea:focus{border-color:#4d91c8;box-shadow:0 0 0 3px rgba(23,105,170,.12)}
label{font-size:12px;font-weight:800;color:#334b60;letter-spacing:.25px}
.field{margin-bottom:16px}
h1{font-size:27px;margin:0 0 8px;letter-spacing:-.4px}h2{font-size:20px;margin:0 0 14px}h3{margin:0 0 8px}
.notice{background:#edf6fd;border:1px solid #cfe3f3;color:#245579;border-radius:10px;padding:14px 16px;margin:16px 0;overflow-wrap:anywhere}
.success{background:#ecfdf5;border:1px solid #a7f3d0;color:#065f46;border-radius:12px;padding:20px;margin-bottom:18px}
.error{background:#fff1f2;border:1px solid #fecdd3;color:#9f1239;border-radius:12px;padding:18px;overflow-wrap:anywhere}
.label-list{margin-top:18px}.label-item{padding:14px 0;border-bottom:1px solid var(--line)}.label-item:last-child{border-bottom:0}
table{width:100%;border-collapse:collapse}th{background:#f4f8fb;color:#38536b;text-align:left;font-size:12px;letter-spacing:.3px;text-transform:uppercase}th,td{padding:13px 12px;border-bottom:1px solid #e5ecf2;vertical-align:middle}tr:hover td{background:#fbfdff}
.barcode-id{font-family:Consolas,monospace;font-weight:800;letter-spacing:.3px;white-space:nowrap;color:#102f4b}
.table-wrap{overflow-x:auto}
.history-tools{display:flex;gap:10px;flex-wrap:wrap;margin:14px 0 18px}
.history-tools input{flex:1 1 260px;margin:0}
.history-tools button{margin:0}
.status-badge{display:inline-block;padding:5px 10px;border-radius:20px;font-size:11px;font-weight:800;white-space:nowrap}
.status-scanned{background:#dcfce7;color:#166534}
.status-pending{background:#fff7ed;color:#9a3412}
.count-line{display:flex;gap:12px;flex-wrap:wrap;margin:12px 0 18px}
.count-chip{background:#f4f8fb;border:1px solid var(--line);border-radius:10px;padding:10px 14px;font-weight:700}
.camera-box{margin:0 0 18px;padding:18px;border:1px solid var(--line);border-radius:14px;background:#fff}
.camera-controls{display:flex;gap:10px;flex-wrap:wrap;align-items:center;margin-bottom:12px}
#camera-reader{width:100%;max-width:520px;border-radius:12px;overflow:hidden;background:#0f2337}
.camera-status{font-size:13px;color:var(--muted)}
@media print{body{background:#fff!important;color:#000!important;font-size:10pt}.top,.no-print,form,.btn,button{display:none!important}.wrap{max-width:none;margin:0;padding:0}.card{box-shadow:none;border:0;padding:0;margin:0 0 10px}.table-wrap{overflow:visible!important}table{width:100%!important;min-width:0!important;border-collapse:collapse}th,td{border:1px solid #999!important;padding:6px!important;color:#000!important}thead{display:table-header-group}tr{break-inside:avoid}h1{font-size:18pt}}
@media(max-width:760px){.grid{grid-template-columns:1fr}.topin{align-items:flex-start}.wrap{margin:20px auto;padding:0 13px 30px}.card{padding:17px}.brand{font-size:19px}.nav{gap:4px}.nav a{padding:8px}.wrap h1{font-size:23px}.btn,button{padding:10px 12px;font-size:12px;margin:4px 5px 4px 0}.history-tools{gap:8px}.history-tools input{flex-basis:100%}.search-form input{flex-basis:100%}}
"""


def page(title, body):
    template = """
    <!doctype html><html><head>
    <meta name="viewport" content="width=device-width,initial-scale=1">
    <title>{{ title }}</title><style>""" + BASE_STYLE + """</style>
    </head><body><header class="top"><div class="topin">
    <div class="brand">▦ ParcelTrack <span style="font-size:11px;font-weight:500;opacity:.75">PARCEL MANAGEMENT</span></div><nav class="nav">
    <a href="/">Dashboard</a><a href="/entry">New Parcel</a><a href="/parcels">Parcels</a><a href="/scan">Scan Barcode</a><a href="/scan-history">Scan History</a><a href="/pending-parcels">Pending Parcels</a><a href="/customers">Customers</a><a href="/download-excel">Download Excel</a>
    </nav></div></header><main class="wrap">""" + body + """</main></body></html>
    """
    return render_template_string(template, title=title)


# =========================================================
# DASHBOARD
# =========================================================
@app.route("/")
def home():
    try:
        with LOCK:
            ensure_workbook()
            wb = load_workbook(DB_FILE, read_only=True, data_only=True)
            master_count = get_sheet_count(wb["Parcel_Master"])
            scan_count = get_sheet_count(wb["Scan_Records"])
            wb.close()

        body = """
        <div style="margin-bottom:22px">
          <h1>Parcel Barcode & Dispatch Tracking</h1>
          <p class="muted">Create one barcode for every box, print individual labels,
          and save the first scan automatically.</p>
        </div>

        <div class="grid">
          <section class="card">
            <p class="muted">PARCELS / BOXES REGISTERED</p>
            <h1>{{ master_count }}</h1>
          </section>
          <section class="card">
            <p class="muted">SUCCESSFUL SCANS</p>
            <h1>{{ scan_count }}</h1>
          </section>
        </div>

        <div class="grid" style="margin-top:18px">
          <section class="card">
            <h2>① New parcel entry</h2>
            <p class="muted">Enter invoice and material details. The app creates
            a different date-based barcode ID for each physical box.</p>
            <a class="btn" href="/entry">Create Parcel & Barcodes</a><a class="btn secondary" href="/customers">Manage Customers</a>
          </section>
          <section class="card">
            <h2>② Scan barcode</h2>
            <p class="muted">Use a USB barcode scanner or a supported mobile camera.
            Duplicate scans are rejected.</p>
            <a class="btn" href="/scan">Open Scanner</a>
          </section>
        </div>

        <div class="notice">
          <b>Excel data file:</b><br>{{ db_path }}<br><br>
          Close the workbook in Excel before adding or scanning parcels.
        </div>

        <a class="btn secondary" href="/download-excel">
          Download Current Excel Workbook
        </a>
        """

        return page(
            "Dashboard",
            render_template_string(
                body,
                master_count=master_count,
                scan_count=scan_count,
                db_path=str(DB_FILE),
            ),
        )

    except PermissionError:
        return page(
            "Excel File Locked",
            '<div class="error"><h2>Excel file access denied</h2>'
            '<p>Close the workbook and try again.</p></div>',
        ), 423

    except Exception as exc:
        return page(
            "Dashboard Error",
            f'<div class="error"><h2>Could not load dashboard</h2>'
            f'<p>{html.escape(str(exc))}</p></div>',
        ), 500


# =========================================================
# CUSTOMER MASTER
# =========================================================
@app.route("/customers", methods=["GET", "POST"])
def customers_page():
    wb = None
    try:
        if request.method == "POST":
            name = request.form.get("customer_name", "").strip()
            mobile = request.form.get("mobile_number", "").strip()
            email = request.form.get("email", "").strip()
            address = request.form.get("full_address", "").strip()
            if not name or not address:
                raise ValueError("Customer name and full address are required.")
            with LOCK:
                ensure_workbook()
                wb = load_workbook(DB_FILE)
                ws = wb["Customers"]
                customer_id = next_customer_id(ws)
                append_by_headers(ws, {
                    "Customer_ID": customer_id,
                    "Customer_Name": name,
                    "Mobile_Number": mobile,
                    "Email": email,
                    "Full_Address": address,
                }, CUSTOMER_HEADERS)
                save_workbook(wb)
                wb.close()
                wb = None
            return page("Customer Saved", f'<div class="success"><h2>Customer added successfully</h2><p>Customer ID: <b>{html.escape(customer_id)}</b></p><a class="btn" href="/customers">View Customers</a><a class="btn secondary" href="/entry">Create Parcel</a></div>')

        customers = load_customers()
        body = """
        <h1>Customer Management</h1>
        <p class="muted">Add sender and receiver companies once. Their saved contact and address details can be selected automatically during parcel entry.</p>
        <form method="post" class="card">
          <h2>Add New Customer</h2>
          <div class="grid">
            <div class="field"><label>CUSTOMER / COMPANY NAME *</label><input name="customer_name" placeholder="Company or customer name" required></div>
            <div class="field"><label>MOBILE NUMBER</label><input name="mobile_number" placeholder="Mobile number" inputmode="tel"></div>
            <div class="field"><label>EMAIL</label><input name="email" type="email" placeholder="Email address"></div>
            <div class="field" style="grid-column:1/-1"><label>FULL ADDRESS *</label><textarea name="full_address" rows="3" placeholder="Door no, street, area, city, state, PIN" required></textarea></div>
          </div>
          <button type="submit">Save Customer</button>
        </form>
        <section class="card" style="overflow-x:auto">
          <h2>Customer List ({{ customers|length }})</h2>
          <table style="min-width:760px"><thead><tr><th>Customer ID</th><th>Customer Name</th><th>Mobile</th><th>Email</th><th>Full Address</th></tr></thead><tbody>
          {% for c in customers %}<tr><td><b>{{ c.Customer_ID }}</b></td><td>{{ c.Customer_Name }}</td><td>{{ c.Mobile_Number or '-' }}</td><td>{{ c.Email or '-' }}</td><td style="white-space:pre-line">{{ c.Full_Address }}</td></tr>{% else %}<tr><td colspan="5">No customers added yet.</td></tr>{% endfor %}
          </tbody></table>
        </section>
        <a class="btn" href="/entry">Continue to New Parcel</a>
        """
        return page("Customers", render_template_string(body, customers=customers))
    except PermissionError:
        if wb is not None:
            wb.close()
        return page("Excel Locked", '<div class="error">Close the Excel workbook and try again.</div>'), 423
    except Exception as exc:
        if wb is not None:
            wb.close()
        return page("Customer Error", f'<div class="error">{html.escape(str(exc))}</div><a class="btn" href="/customers">Back</a>'), 400


# =========================================================
# NEW PARCEL ENTRY
# =========================================================
@app.route("/entry", methods=["GET", "POST"])
def entry():
    customers = load_customers()

    if request.method == "POST":
        wb = None

        try:
            total = int(request.form.get("total_boxes", "1"))
            quantity = float(request.form.get("quantity", "").strip())

            if not 1 <= total <= 500:
                raise ValueError("Total boxes must be between 1 and 500.")
            if quantity <= 0:
                raise ValueError("Quantity must be greater than zero.")

            created_date = datetime.now().date()
            common = {
                "From_Address": request.form.get("from_address", "").strip(),
                "To_Address": request.form.get("to_address", "").strip(),
                "Invoice_Number": request.form.get("invoice_number", "").strip(),
                "Part_Name": request.form.get("part_name", "").strip(),
                "Part_Code": request.form.get("part_code", "").strip(),
                "Total_Boxes": total,
                "Quantity": quantity,
                "Created_Date": created_date,
            }

            required = [
                "From_Address",
                "To_Address",
                "Invoice_Number",
                "Part_Name",
                "Part_Code",
            ]

            if not all(common[key] for key in required):
                raise ValueError("Please fill all required fields.")

            records = []

            with LOCK:
                ensure_workbook()
                wb = load_workbook(DB_FILE)
                ws = wb["Parcel_Master"]

                for _ in range(total):
                    barcode_id = next_barcode_id(ws)
                    record = {"Barcode_ID": barcode_id, **common}

                    append_by_headers(ws, record, MASTER_HEADERS)
                    records.append(record)

                save_workbook(wb)
                wb.close()
                wb = None

            combined_pdf_path, individual_pdf_paths = make_label_pdf(records)

            individual_urls = [
                {
                    "id": path.stem,
                    "url": url_for("download_labels", filename=path.name),
                }
                for path in individual_pdf_paths
            ]

            body = """
            <div class="success">
                <h2>Parcel saved successfully!</h2>
                <p>{{ total }} individual box barcode(s) generated.</p>
                <p><b>Barcode range:</b><br>
                {{ first }} – {{ last }}</p>

                <a class="btn" href="{{ pdf_url }}">
                    Download All Labels PDF
                </a>
            </div>

            <div class="card label-list">
                <h2>Individual Barcode Labels</h2>
                <p class="muted">
                    Each label is also saved separately using its barcode number.
                </p>

                {% for item in individual_urls %}
                    <div class="label-item">
                        <b>{{ item.id }}</b><br><br>
                        <a class="btn secondary" href="{{ item.url }}">
                            Download {{ item.id }} PDF
                        </a>
                    </div>
                {% endfor %}
            </div>
            """

            return page(
                "Parcel Created",
                render_template_string(
                    body,
                    total=total,
                    first=records[0]["Barcode_ID"],
                    last=records[-1]["Barcode_ID"],
                    pdf_url=url_for("download_labels", filename=combined_pdf_path.name),
                    individual_urls=individual_urls,
                ),
            )

        except PermissionError:
            if wb is not None:
                wb.close()
            return page("Excel Locked", '<div class="error">Close the Excel workbook and try again.</div>'), 423
        except Exception as exc:
            if wb is not None:
                wb.close()
            return page("Entry Error", f'<div class="error">{html.escape(str(exc))}</div><a class="btn" href="/entry">Back to Entry</a>'), 400

    form_body = """
    <h1>New Parcel Entry</h1>
    <p class="muted">Select saved customers or enter addresses manually, then generate one Code 128 barcode label per box (format: YYMMDD + 4-digit serial, e.g. 2612280001).</p>

    <form method="post" class="card">
      <div class="grid">
        <div class="field">
          <label>QUICK FILL FROM ADDRESS</label>
          <select id="from_preset" onchange="applyPreset('from_preset','from_address')">
            <option value="">-- Select saved customer --</option>
            {% for c in customers %}
              <option value="{{ c.Full_Address|e }}">{{ c.Customer_Name }} ({{ c.Customer_ID }})</option>
            {% endfor %}
          </select>
        </div>
        <div class="field">
          <label>QUICK FILL TO ADDRESS</label>
          <select id="to_preset" onchange="applyPreset('to_preset','to_address')">
            <option value="">-- Select saved customer --</option>
            {% for c in customers %}
              <option value="{{ c.Full_Address|e }}">{{ c.Customer_Name }} ({{ c.Customer_ID }})</option>
            {% endfor %}
          </select>
        </div>
        <div class="field">
          <label>FROM ADDRESS *</label>
          <textarea id="from_address" name="from_address" rows="3" required placeholder="Sender company & address"></textarea>
        </div>
        <div class="field">
          <label>TO ADDRESS *</label>
          <textarea id="to_address" name="to_address" rows="3" required placeholder="Receiver company & address"></textarea>
        </div>
        <div class="field">
          <label>INVOICE NUMBER *</label>
          <input name="invoice_number" required placeholder="e.g. INV-2026-001">
        </div>
        <div class="field">
          <label>PART CODE *</label>
          <input name="part_code" required placeholder="e.g. PRT-104">
        </div>
        <div class="field" style="grid-column:1/-1">
          <label>PART NAME *</label>
          <input name="part_name" required placeholder="e.g. Machined Shaft">
        </div>
        <div class="field">
          <label>TOTAL BOXES (1–500) *</label>
          <input type="number" name="total_boxes" min="1" max="500" value="1" required>
        </div>
        <div class="field">
          <label>QUANTITY *</label>
          <input type="number" step="any" min="0.01" name="quantity" required placeholder="e.g. 50">
        </div>
      </div>
      <button type="submit">Save Parcel & Generate Labels</button>
    </form>

    <script>
      function applyPreset(selectId, targetId) {
        const sel = document.getElementById(selectId);
        const ta = document.getElementById(targetId);
        if (sel && ta && sel.value) {
          ta.value = sel.value;
        }
      }
    </script>
    """
    return page("New Parcel", render_template_string(form_body, customers=customers))


# =========================================================
# PARCELS LIST
# =========================================================
@app.route("/parcels")
def parcels_page():
    q = request.args.get("q", "").strip().lower()
    rows = load_sheet_rows("Parcel_Master")
    scanned_ids = {
        clean_barcode(r.get("Barcode_ID"))
        for r in load_sheet_rows("Scan_Records")
    }

    filtered = []
    for r in reversed(rows):
        barcode = clean_barcode(r.get("Barcode_ID"))
        haystack = " ".join(str(v or "") for v in r.values()).lower()
        if q and q not in haystack:
            continue
        item = dict(r)
        item["Barcode_ID"] = barcode
        item["Scanned"] = barcode in scanned_ids
        item["Label_Exists"] = (BARCODE_DIR / f"{barcode}.pdf").exists()
        filtered.append(item)

    body = """
    <h1>Registered Parcels</h1>
    <div class="no-print"><button type="button" onclick="window.print()">Print Parcels</button></div>
    <p class="muted">All generated box barcodes stored in <b>Parcel_Master</b>.</p>

    <form method="get" class="card search-form">
      <input name="q" value="{{ q }}" placeholder="Search by barcode, invoice, part name, part code, or address">
      <button type="submit">Search</button>
      <a class="btn secondary" href="/parcels">Reset</a>
    </form>

    <section class="card table-wrap">
      <table style="min-width:980px">
        <thead>
          <tr>
            <th>Barcode ID</th><th>Invoice</th><th>Part Name</th><th>Part Code</th>
            <th>Qty</th><th>Boxes</th><th>Created</th><th>Status</th><th>Label</th>
          </tr>
        </thead>
        <tbody>
          {% for r in rows %}
          <tr>
            <td class="barcode-id">{{ r.Barcode_ID }}</td>
            <td>{{ r.Invoice_Number or '-' }}</td>
            <td>{{ r.Part_Name or '-' }}</td>
            <td>{{ r.Part_Code or '-' }}</td>
            <td>{{ r.Quantity or '-' }}</td>
            <td>{{ r.Total_Boxes or '-' }}</td>
            <td>{{ r.Created_Date or '-' }}</td>
            <td>
              {% if r.Scanned %}
                <span class="status-badge status-scanned">Scanned</span>
              {% else %}
                <span class="status-badge status-pending">Pending</span>
              {% endif %}
            </td>
            <td class="no-print">
              {% if r.Label_Exists %}
                <a class="btn secondary" href="{{ url_for('download_labels', filename=r.Barcode_ID ~ '.pdf') }}">PDF</a>
                <a class="btn" target="_blank" rel="noopener" href="{{ url_for('print_label', filename=r.Barcode_ID ~ '.pdf') }}">Print Label</a>
              {% else %}
                <span class="muted">Label not found</span>
              {% endif %}
            </td>
          </tr>
          {% else %}
          <tr><td colspan="9">No matching parcels found.</td></tr>
          {% endfor %}
        </tbody>
      </table>
    </section>
    """
    return page("Parcels", render_template_string(body, rows=filtered, q=q))


# =========================================================
# SCAN BARCODE (USB + MOBILE/WEBCAM)
# =========================================================
@app.route("/scan", methods=["GET", "POST"])
def scan_page():
    message_html = ""
    if request.method == "POST":
        barcode_input = clean_barcode(request.form.get("barcode_id", ""))
        wb = None
        try:
            if not barcode_input:
                raise ValueError("Please enter or scan a Barcode ID.")

            with LOCK:
                ensure_workbook()
                wb = load_workbook(DB_FILE)
                ws_master = wb["Parcel_Master"]
                ws_scan = wb["Scan_Records"]

                master_cols = header_columns(ws_master)
                m_barcode_col = master_cols.get("Barcode_ID")
                if not m_barcode_col:
                    raise ValueError("Parcel_Master is missing Barcode_ID.")

                master_record = None
                for row_no in range(2, ws_master.max_row + 1):
                    val = clean_barcode(ws_master.cell(row_no, m_barcode_col).value)
                    if val == barcode_input:
                        master_record = row_as_dict(ws_master, row_no)
                        break

                if not master_record:
                    raise LookupError(f"Barcode {barcode_input} was not found in Parcel_Master.")

                scan_cols = header_columns(ws_scan)
                s_barcode_col = scan_cols.get("Barcode_ID")
                if s_barcode_col:
                    for row_no in range(2, ws_scan.max_row + 1):
                        val = clean_barcode(ws_scan.cell(row_no, s_barcode_col).value)
                        if val == barcode_input:
                            raise ValueError(f"Duplicate scan rejected: {barcode_input} is already recorded.")

                now = datetime.now()
                scan_record = {
                    **master_record,
                    "Barcode_ID": barcode_input,
                    "Scan_Date": now.date(),
                    "Scan_Time": now.strftime("%H:%M:%S"),
                }
                append_by_headers(ws_scan, scan_record, SCAN_HEADERS)
                save_workbook(wb)
                wb.close()
                wb = None

            message_html = (
                f'<div class="success"><h2>Scan recorded</h2>'
                f'<p>Barcode <b>{html.escape(barcode_input)}</b> '
                f'(Invoice: <b>{html.escape(str(master_record.get("Invoice_Number") or "-"))}</b>) '
                f'saved to <b>Scan_Records</b>.</p></div>'
            )
        except PermissionError:
            if wb is not None:
                wb.close()
            message_html = '<div class="error">Excel file is locked. Close it and try again.</div>'
        except LookupError as exc:
            message_html = f'<div class="error">{html.escape(str(exc))}</div>'
        except Exception as exc:
            if wb is not None:
                wb.close()
            message_html = f'<div class="error">{html.escape(str(exc))}</div>'

    body = """
    <h1>Scan Parcel Barcode</h1>
    <p class="muted">Use a USB barcode scanner directly in the input box, or start the mobile/webcam scanner below. Duplicate scans are blocked.</p>
    {{ message_html|safe }}

    <form id="scan-form" method="post" class="card search-form">
      <input id="barcode_input" name="barcode_id" autofocus autocomplete="off" placeholder="Scan or enter 10-digit Barcode ID (e.g. 2612280001)">
      <button type="submit">Record Scan</button>
      <a class="btn secondary" href="/scan-history">View Scan History</a>
    </form>

    <section class="camera-box">
      <h2>Camera / Webcam Scanner</h2>
      <div class="camera-controls">
        <button type="button" id="start-cam-btn" class="btn green">Start Camera</button>
        <button type="button" id="stop-cam-btn" class="btn secondary" disabled>Stop Camera</button>
        <span id="camera-status" class="camera-status">Camera idle (HTTPS or localhost required).</span>
      </div>
      <div id="camera-reader"></div>
    </section>

    <script src="https://cdn.jsdelivr.net/npm/html5-qrcode@2.3.9/html5-qrcode.min.js"></script>
    <script>
      (function () {
        const input = document.getElementById("barcode_input");
        const form = document.getElementById("scan-form");
        const startBtn = document.getElementById("start-cam-btn");
        const stopBtn = document.getElementById("stop-cam-btn");
        const statusEl = document.getElementById("camera-status");

        let scanner = null;
        let submitting = false;
        let lastCode = "";
        let lastTime = 0;

        function submitBarcode(rawText) {
          const cleaned = (rawText || "").trim().toUpperCase();
          if (!cleaned || submitting) return;
          const now = Date.now();
          if (cleaned === lastCode && now - lastTime < 2500) return;

          lastCode = cleaned;
          lastTime = now;
          submitting = true;
          input.value = cleaned;
          statusEl.textContent = "Detected " + cleaned + " — saving scan...";
          stopCamera().finally(() => form.submit());
        }

        async function startCamera() {
          if (!navigator.mediaDevices || !navigator.mediaDevices.getUserMedia) {
            statusEl.textContent = "Camera API unavailable. Use HTTPS or localhost.";
            return;
          }
          if (typeof Html5Qrcode === "undefined") {
            statusEl.textContent = "Scanner library failed to load; use USB/manual input.";
            return;
          }

          scanner = scanner || new Html5Qrcode("camera-reader");
          const formats = typeof Html5QrcodeSupportedFormats !== "undefined"
            ? [
                Html5QrcodeSupportedFormats.CODE_128,
                Html5QrcodeSupportedFormats.CODE_39,
                Html5QrcodeSupportedFormats.EAN_13,
                Html5QrcodeSupportedFormats.QR_CODE,
              ]
            : undefined;

          try {
            startBtn.disabled = true;
            stopBtn.disabled = false;
            statusEl.textContent = "Starting camera...";

            await scanner.start(
              { facingMode: "environment" },
              {
                fps: 12,
                qrbox: { width: 420, height: 150 },
                aspectRatio: 2.5,
                disableFlip: false,
                formatsToSupport: formats,
              },
              (decodedText) => submitBarcode(decodedText),
              () => {}
            );
            statusEl.textContent = "Point camera at a Code 128 shipping barcode.";
          } catch (err) {
            startBtn.disabled = false;
            stopBtn.disabled = true;
            statusEl.textContent = "Camera error: " + (err && err.message ? err.message : err);
          }
        }

        async function stopCamera() {
          if (!scanner) return;
          try {
            if (scanner.isScanning) {
              await scanner.stop();
            }
            await scanner.clear();
          } catch (_) {
            // Ignore teardown errors on reload/stop
          } finally {
            startBtn.disabled = false;
            stopBtn.disabled = true;
            statusEl.textContent = "Camera stopped.";
          }
        }

        startBtn.addEventListener("click", startCamera);
        stopBtn.addEventListener("click", stopCamera);
        window.addEventListener("beforeunload", () => {
          if (scanner && scanner.isScanning) {
            scanner.stop().catch(() => {});
          }
        });
      })();
    </script>
    """
    return page("Scan Barcode", render_template_string(body, message_html=message_html))


# =========================================================
# SCAN HISTORY & PENDING PARCELS
# =========================================================
@app.route("/scan-history")
def scan_history_page():
    q = request.args.get("q", "").strip().lower()
    rows = load_sheet_rows("Scan_Records")
    filtered = [
        r for r in reversed(rows)
        if not q or q in " ".join(str(v or "") for v in r.values()).lower()
    ]
    body = """
    <h1>Scan History</h1>
    <div class="no-print"><button type="button" onclick="window.print()">Print Scan History</button></div>
    <p class="muted">Successful first-time scans saved in <b>Scan_Records</b>.</p>
    <form method="get" class="card history-tools">
      <input name="q" value="{{ q }}" placeholder="Filter scans by barcode, invoice, part, or date">
      <button type="submit">Filter</button>
      <a class="btn secondary" href="/scan-history">Reset</a>
    </form>
    <section class="card table-wrap">
      <table style="min-width:920px">
        <thead>
          <tr>
            <th>Barcode ID</th><th>Invoice</th><th>Part Name</th><th>Part Code</th>
            <th>Qty</th><th>Scan Date</th><th>Scan Time</th>
          </tr>
        </thead>
        <tbody>
          {% for r in rows %}
          <tr>
            <td class="barcode-id">{{ r.Barcode_ID }}</td>
            <td>{{ r.Invoice_Number or '-' }}</td>
            <td>{{ r.Part_Name or '-' }}</td>
            <td>{{ r.Part_Code or '-' }}</td>
            <td>{{ r.Quantity or '-' }}</td>
            <td>{{ r.Scan_Date or '-' }}</td>
            <td>{{ r.Scan_Time or '-' }}</td>
          </tr>
          {% else %}
          <tr><td colspan="7">No scans recorded yet.</td></tr>
          {% endfor %}
        </tbody>
      </table>
    </section>
    """
    return page("Scan History", render_template_string(body, rows=filtered, q=q))


@app.route("/pending-parcels")
def pending_parcels_page():
    master_rows = load_sheet_rows("Parcel_Master")
    scanned_ids = {
        clean_barcode(r.get("Barcode_ID"))
        for r in load_sheet_rows("Scan_Records")
    }
    pending = [
        r for r in master_rows
        if clean_barcode(r.get("Barcode_ID")) not in scanned_ids
    ]

    body = """
    <h1>Pending Parcels</h1>
    <div class="no-print"><button type="button" onclick="window.print()">Print Pending Parcels</button></div>
    <div class="count-line">
      <div class="count-chip">Registered: {{ total_count }}</div>
      <div class="count-chip">Scanned: {{ scanned_count }}</div>
      <div class="count-chip">Pending: {{ pending|length }}</div>
    </div>
    <section class="card table-wrap">
      <table style="min-width:900px">
        <thead>
          <tr>
            <th>Barcode ID</th><th>Invoice</th><th>Part Name</th><th>Part Code</th>
            <th>Boxes</th><th>Created</th><th>Status</th>
          </tr>
        </thead>
        <tbody>
          {% for r in pending %}
          <tr>
            <td class="barcode-id">{{ r.Barcode_ID }}</td>
            <td>{{ r.Invoice_Number or '-' }}</td>
            <td>{{ r.Part_Name or '-' }}</td>
            <td>{{ r.Part_Code or '-' }}</td>
            <td>{{ r.Total_Boxes or '-' }}</td>
            <td>{{ r.Created_Date or '-' }}</td>
            <td><span class="status-badge status-pending">Pending</span></td>
          </tr>
          {% else %}
          <tr><td colspan="7">All registered parcels have been scanned.</td></tr>
          {% endfor %}
        </tbody>
      </table>
    </section>
    """
    return page(
        "Pending Parcels",
        render_template_string(
            body,
            pending=pending,
            total_count=len(master_rows),
            scanned_count=len(scanned_ids),
        ),
    )


# =========================================================
# DOWNLOADS
# =========================================================
@app.route("/download-excel")
def download_excel():
    with LOCK:
        ensure_workbook()
        if not DB_FILE.exists():
            abort(404)
        return send_file(DB_FILE, as_attachment=True, download_name=DB_FILE.name)


@app.route("/labels/<filename>")
def download_labels(filename):
    safe_name = Path(filename).name
    if safe_name != filename or not safe_name.lower().endswith(".pdf"):
        abort(400)
    target = (BARCODE_DIR / safe_name).resolve()
    if BARCODE_DIR.resolve() not in target.parents or not target.exists():
        abort(404)
    return send_file(target, as_attachment=True, download_name=safe_name)


@app.route("/print-label/<filename>")
def print_label(filename):
    """Open one label PDF inline so the user can print it from the browser/PDF viewer."""
    safe_name = Path(filename).name
    if safe_name != filename or not safe_name.lower().endswith(".pdf"):
        abort(400)
    target = (BARCODE_DIR / safe_name).resolve()
    if BARCODE_DIR.resolve() not in target.parents or not target.exists():
        abort(404)
    response = send_file(target, mimetype="application/pdf", as_attachment=False, download_name=safe_name)
    response.headers["Content-Disposition"] = f'inline; filename="{safe_name}"'
    return response


# =========================================================
# ENTRYPOINT
# =========================================================
def get_local_ip():
    try:
        with socket.socket(socket.AF_INET, socket.SOCK_DGRAM) as s:
            s.connect(("8.8.8.8", 80))
            return s.getsockname()[0]
    except OSError:
        return "127.0.0.1"


if __name__ == "__main__":
    ensure_workbook()
    port = int(os.environ.get("PORT", "5000"))
    print(f"ParcelTrack running at http://127.0.0.1:{port} (LAN: http://{get_local_ip()}:{port})")
    app.run(host="0.0.0.0", port=port, debug=False)