from flask import Flask, request, render_template_string, send_file, url_for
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
    "Part_Name", "Part_Code", "Material_Quality", "Box_Quality",
    "Total_Boxes", "Quantity", "Created_Date",
]
SCAN_HEADERS = MASTER_HEADERS + ["Scan_Date", "Scan_Time"]
CUSTOMER_HEADERS = ["Customer_ID", "Customer_Name", "Mobile_Number", "Email", "Full_Address"]

app = Flask(__name__)
app.secret_key = "local-parcel-tracker"


# =========================================================
# EXCEL HELPERS
# =========================================================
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

    # Add newly introduced columns to existing workbooks without deleting data.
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

        # Keep Scan_Records in the same parcel-column order, followed by scan timestamps.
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

    # Backfill legacy creation dates from the date prefix in existing barcodes.
    # Barcodes without a YYYYMMDD prefix are left blank rather than guessed.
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
                barcode_value = str(ws.cell(row_number, barcode_col).value or "").strip()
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


def load_database():
    ensure_workbook()
    return load_workbook(DB_FILE)


def next_barcode_id(ws):
    """
    Generate barcode format:
    YYYYMMDDPAR000001

    Serial number starts from 000001 for each new date.
    """
    today = datetime.now().strftime("%Y%m%d")
    highest = 0

    for row in ws.iter_rows(
        min_row=2, min_col=1, max_col=1, values_only=True
    ):
        value = str(row[0] or "").strip().upper()
        match = re.fullmatch(r"(\d{8})PAR(\d+)", value)

        if match and match.group(1) == today:
            highest = max(highest, int(match.group(2)))

    return f"{today}PAR{highest + 1:06d}"


def get_sheet_count(ws):
    return max(0, ws.max_row - 1)


def load_customers(read_only=True):
    """Return saved customers without changing existing customer IDs."""
    ensure_workbook()
    wb = load_workbook(DB_FILE, read_only=read_only, data_only=True)
    ws = wb["Customers"]
    customers = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row or not row[0]:
            continue
        item = dict(zip(CUSTOMER_HEADERS, row[:len(CUSTOMER_HEADERS)]))
        customers.append(item)
    wb.close()
    return customers


def next_customer_id(ws):
    highest = 0
    for row in ws.iter_rows(min_row=2, min_col=1, max_col=1, values_only=True):
        match = re.fullmatch(r"CUS(\d+)", str(row[0] or "").strip().upper())
        if match:
            highest = max(highest, int(match.group(1)))
    return f"CUS{highest + 1:06d}"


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
        barcode_id = str(rec["Barcode_ID"])

        fill(pdf, WHITE)
        pdf.rect(0, 0, page_w, page_h, fill=1, stroke=0)
        stroke(pdf, BORDER)
        pdf.setLineWidth(0.65)
        pdf.roundRect(2.2 * mm, 2.2 * mm, page_w - 4.4 * mm,
                      page_h - 4.4 * mm, 2 * mm, fill=0, stroke=1)

        # Branded header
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

        # Sender and receiver panels
        margin, gap = 5 * mm, 3 * mm
        card_y, card_h = 43 * mm, 14 * mm
        card_w = (page_w - 2 * margin - gap) / 2
        address_card(pdf, margin, card_y, card_w, card_h,
                     "FROM / SENDER", rec.get("From_Address"))
        address_card(pdf, margin + card_w + gap, card_y, card_w, card_h,
                     "TO / RECEIVER", rec.get("To_Address"))

        # Shipment details panel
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

        # Box sequence only (quality fields removed from the entry screen).
        box_no = rec.get("Box_Number")
        total_boxes = rec.get("Total_Boxes", 1)
        box_text = f"BOX {box_no} OF {total_boxes}" if box_no else f"TOTAL BOXES: {total_boxes}"
        quantity_text = f"QTY: {rec.get('Quantity') or '-'}"
        fill(pdf, BLUE)
        pdf.setFont("Helvetica-Bold", 6.2)
        pdf.drawString(margin, 27.5 * mm, quantity_text)
        pdf.drawRightString(page_w - margin, 27.5 * mm, box_text)

        # Code 128 barcode: 12 mm height, maximum 80 mm width.
        drawing = createBarcodeDrawing(
            "Code128", value=barcode_id,
            barHeight=12 * mm, barWidth=0.42,
            humanReadable=False
        )
        max_barcode_width = 80 * mm
        scale_x = min(1.0, max_barcode_width / drawing.width)
        rendered_width = drawing.width * scale_x
        barcode_x = (page_w - rendered_width) / 2

        # Scale horizontally only so the barcode height remains exactly 12 mm.
        pdf.saveState()
        pdf.translate(barcode_x, 7 * mm)
        pdf.scale(scale_x, 1.0)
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

        barcode_id = str(rec["Barcode_ID"])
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

/* History and pending lists */
.table-wrap{overflow-x:auto}
.history-tools{display:flex;gap:10px;flex-wrap:wrap;margin:14px 0 18px}
.history-tools input{flex:1 1 260px;margin:0}
.history-tools button{margin:0}
.status-badge{display:inline-block;padding:5px 10px;border-radius:20px;font-size:11px;font-weight:800;white-space:nowrap}
.status-scanned{background:#dcfce7;color:#166534}
.status-pending{background:#fff7ed;color:#9a3412}
.count-line{display:flex;gap:12px;flex-wrap:wrap;margin:12px 0 18px}
.count-chip{background:#f4f8fb;border:1px solid var(--line);border-radius:10px;padding:10px 14px;font-weight:700}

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
                ws.append([customer_id, name, mobile, email, address])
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
        if wb is not None: wb.close()
        return page("Excel Locked", '<div class="error">Close the Excel workbook and try again.</div>'), 423
    except Exception as exc:
        if wb is not None: wb.close()
        return page("Customer Error", f'<div class="error">{html.escape(str(exc))}</div><a class="btn" href="/customers">Back</a>'), 400


# =========================================================
# NEW PARCEL ENTRY
# =========================================================
@app.route("/entry", methods=["GET", "POST"])
def entry():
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
                "Material_Quality": "",
                "Box_Quality": "",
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

                    ws.append([
                        record.get(header)
                        for header in MASTER_HEADERS
                    ])

                    records.append(record)

                save_workbook(wb)
                wb.close()
                wb = None

            # Excel rows are saved before PDF generation.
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
                            Download Label PDF
                        </a>
                    </div>
                {% endfor %}
            </div>

            <div class="notice">
                <b>Saved to Excel:</b><br>{{ db_path }}
                <br><br>
                <b>PDF folder:</b><br>{{ barcode_path }}
                <br><br>
                Sheet: Parcel_Master
            </div>

            <p>
                <a class="btn secondary" href="/entry">Add Another Parcel</a>
                <a class="btn secondary" href="/">Dashboard</a>
            </p>
            """

            return page(
                "Parcel Saved",
                render_template_string(
                    body,
                    total=total,
                    first=records[0]["Barcode_ID"],
                    last=records[-1]["Barcode_ID"],
                    pdf_url=url_for(
                        "download_labels",
                        filename=combined_pdf_path.name,
                    ),
                    individual_urls=individual_urls,
                    db_path=str(DB_FILE),
                    barcode_path=str(BARCODE_DIR),
                ),
            )

        except PermissionError:
            if wb is not None:
                wb.close()

            return page(
                "Excel File Locked",
                '<div class="error"><h2>Could not write to Excel</h2>'
                '<p>Close Parcel_Tracking_Template.xlsx in Excel and try again. '
                'Also check whether another program is using the file.</p></div>',
            ), 423

        except Exception as exc:
            if wb is not None:
                wb.close()

            return page(
                "Entry Error",
                f'<div class="error"><h2>Could not save parcel / generate label</h2>'
                f'<p>{html.escape(str(exc))}</p>'
                f'<p>If the Excel row was saved, check Parcel_Master before '
                f'retrying to avoid duplicate entries.</p>'
                f'<a class="btn" href="/entry">Back</a></div>',
            ), 400

    customers = load_customers()
    body = """
    <h1>New Parcel Entry</h1>
    <p class="muted">Choose sender and receiver from your saved customer list. Their saved address details will appear automatically. You can edit the address for this parcel if needed.</p>
    <form class="card" method="post">
      <div class="grid">
        <div class="field">
          <label>FROM CUSTOMER / SENDER *</label>
          <select id="from_customer" onchange="fillCustomer('from')" required>
            <option value="">Select sender customer</option>
            {% for c in customers %}<option value="{{ c.Customer_ID }}" data-name="{{ c.Customer_Name|e }}" data-address="{{ c.Full_Address|e }}">{{ c.Customer_Name }} ({{ c.Customer_ID }})</option>{% endfor %}
          </select>
          <label style="display:block;margin-top:12px">FROM ADDRESS DETAILS *</label>
          <textarea id="from_address" name="from_address" rows="3" placeholder="Sender name and complete address" required></textarea>
        </div>
        <div class="field">
          <label>TO CUSTOMER / RECEIVER *</label>
          <select id="to_customer" onchange="fillCustomer('to')" required>
            <option value="">Select receiver customer</option>
            {% for c in customers %}<option value="{{ c.Customer_ID }}" data-name="{{ c.Customer_Name|e }}" data-address="{{ c.Full_Address|e }}">{{ c.Customer_Name }} ({{ c.Customer_ID }})</option>{% endfor %}
          </select>
          <label style="display:block;margin-top:12px">TO ADDRESS DETAILS *</label>
          <textarea id="to_address" name="to_address" rows="3" placeholder="Receiver name and complete address" required></textarea>
        </div>
        <div class="field"><label>INVOICE NUMBER *</label><input name="invoice_number" placeholder="INV-1001" required></div>
        <div class="field"><label>PART NAME *</label><input name="part_name" placeholder="Part / material name" required></div>
        <div class="field"><label>PART CODE *</label><input name="part_code" placeholder="PART-001" required></div>
        <div class="field"><label>QUANTITY *</label><input name="quantity" type="number" min="0.01" step="any" placeholder="Enter total material quantity" required></div>
        <div class="field"><label>TOTAL BOXES *</label><input name="total_boxes" type="number" min="1" max="500" value="1" required></div>
      </div>
      {% if not customers %}<div class="notice">No customers saved yet. <a href="/customers">Add customers first</a>, then return here to create a parcel.</div>{% endif %}
      <button type="submit">Save Details & Generate Individual Barcodes</button>
      <a class="btn secondary" href="/customers">Add / View Customers</a>
    </form>
    <script>
    function fillCustomer(which) {
      const select = document.getElementById(which + '_customer');
      const option = select.options[select.selectedIndex];
      const name = option.dataset.name || '';
      const address = option.dataset.address || '';
      document.getElementById(which + '_address').value = name ? name + String.fromCharCode(10) + address : '';
    }
    </script>
    """
    return page("New Parcel", render_template_string(body, customers=customers))


# =========================================================
# DOWNLOAD BARCODE PDF
# =========================================================
@app.route("/download-labels/<path:filename>")
def download_labels(filename):
    safe_name = Path(filename).name

    if safe_name != filename or not re.fullmatch(r"[A-Za-z0-9_.-]+\.pdf", safe_name):
        return "Invalid filename", 400

    pdf_path = BARCODE_DIR / safe_name

    if not pdf_path.is_file():
        return "File not found", 404

    return send_file(pdf_path, as_attachment=True)


# =========================================================
# OPEN / PRINT INDIVIDUAL BARCODE LABEL IN BROWSER
# =========================================================
@app.route("/print-label/<barcode_id>")
def print_label(barcode_id):
    if not re.fullmatch(r"[A-Za-z0-9]+", barcode_id):
        return "Invalid barcode ID", 400

    pdf_path = BARCODE_DIR / f"{barcode_id}.pdf"
    if not pdf_path.is_file():
        return "Barcode label PDF not found", 404

    return send_file(
        pdf_path,
        mimetype="application/pdf",
        as_attachment=False,
        download_name=f"{barcode_id}.pdf",
    )


# =========================================================
# DOWNLOAD EXCEL
# =========================================================
@app.route("/download-excel")
def download_excel():
    try:
        with LOCK:
            ensure_workbook()

        return send_file(
            DB_FILE,
            as_attachment=True,
            download_name="Parcel_Tracking_Template.xlsx",
        )

    except PermissionError:
        return page(
            "Excel File Locked",
            '<div class="error">Excel file is currently unavailable. '
            'Close Excel and retry.</div>',
        ), 423


# =========================================================
# BARCODE SCANNER
# =========================================================
@app.route("/scan", methods=["GET", "POST"])
def scan():
    if request.method == "POST":
        barcode_id = request.form.get("barcode_id", "").strip().upper()

        if not barcode_id:
            return page(
                "Scan",
                '<div class="error">Please scan a barcode ID.</div>',
            ), 400

        wb = None

        try:
            with LOCK:
                ensure_workbook()
                wb = load_workbook(DB_FILE)

                master = wb["Parcel_Master"]
                scans = wb["Scan_Records"]

                already_scanned = {
                    str(row[0]).strip().upper()
                    for row in scans.iter_rows(
                        min_row=2,
                        min_col=1,
                        max_col=1,
                        values_only=True,
                    )
                    if row[0]
                }

                if barcode_id in already_scanned:
                    wb.close()
                    wb = None

                    return page(
                        "Already Scanned",
                        f'<div class="error"><h2>Already Scanned</h2>'
                        f'<p>{html.escape(barcode_id)} was scanned earlier. '
                        f'No duplicate record was saved.</p>'
                        f'<a class="btn" href="/scan">Back to Scanner</a></div>',
                    )

                record = None

                for row in master.iter_rows(min_row=2, values_only=True):
                    if row and str(row[0] or "").strip().upper() == barcode_id:
                        record = dict(
                            zip(MASTER_HEADERS, row[:len(MASTER_HEADERS)])
                        )
                        break

                if record is None:
                    wb.close()
                    wb = None

                    return page(
                        "Barcode Not Found",
                        f'<div class="error"><h2>Barcode not found</h2>'
                        f'<p>{html.escape(barcode_id)} is not in Parcel_Master.</p>'
                        f'<a class="btn" href="/scan">Try again</a></div>',
                    ), 404

                now = datetime.now()

                scan_row = [
                    record.get(header)
                    for header in MASTER_HEADERS
                ] + [
                    now.date(),
                    now.time().replace(microsecond=0),
                ]

                scans.append(scan_row)
                save_workbook(wb)

                wb.close()
                wb = None

            return page(
                "Scan Saved",
                f'<div class="success"><h2>Scan saved successfully</h2>'
                f'<p>Barcode: <b>{html.escape(barcode_id)}</b></p>'
                f'<p>Scan date: {now:%d-%m-%Y}</p>'
                f'<p>Scan time: {now:%I:%M:%S %p}</p>'
                f'<p>Parcel details copied into Scan_Records.</p>'
                f'<a class="btn" href="/scan">Scan next box</a></div>',
            )

        except PermissionError:
            if wb is not None:
                wb.close()

            return page(
                "Excel File Locked",
                '<div class="error"><h2>Could not write to Excel</h2>'
                '<p>Close Parcel_Tracking_Template.xlsx in Excel and try again.</p>'
                '</div>',
            ), 423

        except Exception as exc:
            if wb is not None:
                wb.close()

            return page(
                "Scan Error",
                f'<div class="error"><h2>Could not save scan</h2>'
                f'<p>{html.escape(str(exc))}</p>'
                f'<a class="btn" href="/scan">Back to Scanner</a></div>',
            ), 400

    body = """
    <h1>Barcode Scanner</h1>
    <p class="muted">
      USB scanner: click the input field and scan the Code 128 barcode.
      Most scanners send Enter automatically.
    </p>

    <div class="card">
      <form method="post">
        <label>BARCODE ID</label>
        <input name="barcode_id" id="barcode_id"
               placeholder="Scan full barcode, e.g. 20261224PAR000006"
               autofocus required>
        <button type="submit">Save First Scan</button>
      </form>
    </div>

    <div class="card" style="margin-top:16px">
      <h2>Mobile camera</h2>
      <p class="muted">
        Open this page on your phone using the same Wi-Fi network.
        Camera permission may require HTTPS. If blocked, use a USB scanner
        or configure HTTPS.
      </p>
      <div id="reader" style="max-width:420px"></div>
      <p id="camera_status" class="muted"></p>
    </div>

    <script src="https://unpkg.com/html5-qrcode"></script>
    <script>
      const statusText = document.getElementById("camera_status");
      const barcodeInput = document.getElementById("barcode_id");

      if (typeof Html5Qrcode !== "undefined") {
        const scanner = new Html5Qrcode("reader");

        Html5Qrcode.getCameras().then(cameras => {
          if (!cameras.length) {
            statusText.textContent = "No camera found.";
            return;
          }

          scanner.start(
            { facingMode: "environment" },
            {
              fps: 10,
              qrbox: { width: 280, height: 120 },
              formatsToSupport: [
                Html5QrcodeSupportedFormats.CODE_128
              ]
            },
            decodedText => {
              barcodeInput.value = decodedText.trim();
              scanner.stop();
              statusText.textContent =
                "Barcode captured. Tap Save First Scan.";
            },
            () => {}
          ).catch(error => {
            statusText.textContent = "Camera unavailable: " + error;
          });

        }).catch(error => {
          statusText.textContent =
            "Camera permission unavailable: " + error;
        });

      } else {
        statusText.textContent =
          "Scanner library did not load. Use USB scanner.";
      }
    </script>
    """

    # Show the latest scan records, including the complete barcode value.
    history = []
    try:
        with LOCK:
            ensure_workbook()
            history_wb = load_workbook(DB_FILE, read_only=True, data_only=True)
            scan_ws = history_wb["Scan_Records"]
            headers = [cell.value for cell in scan_ws[1]]
            for row in scan_ws.iter_rows(min_row=2, values_only=True):
                if not row or not row[0]:
                    continue
                item = dict(zip(headers, row))
                history.append(item)
            history_wb.close()
        history.reverse()
        history = history[:20]
    except Exception:
        history = []

    history_html = render_template_string("""
      <section class="card" style="margin-top:18px;overflow-x:auto">
        <h2>Recent Scan History</h2>
        <table style="min-width:680px">
          <thead><tr><th>Full Barcode ID</th><th>From</th><th>To</th><th>Scan Date</th><th>Scan Time</th></tr></thead>
          <tbody>
          {% for r in history %}
            <tr>
              <td><span class="barcode-id">{{ r.get('Barcode_ID') or '-' }}</span></td>
              <td>{{ r.get('From_Address') or '-' }}</td>
              <td>{{ r.get('To_Address') or '-' }}</td>
              <td>{{ r.get('Scan_Date') or '-' }}</td>
              <td>{{ r.get('Scan_Time') or '-' }}</td>
            </tr>
          {% else %}
            <tr><td colspan="5" style="text-align:center;color:#64748b">No scans recorded yet.</td></tr>
          {% endfor %}
          </tbody>
        </table>
      </section>
    """, history=history)
    return page("Scan Barcode", body + history_html)


# =========================================================
# PARCEL LOOKUP HELPERS
# =========================================================
def find_parcel_row(ws, barcode_id):
    target = str(barcode_id).strip().upper()
    for row_number in range(2, ws.max_row + 1):
        current = str(ws.cell(row_number, 1).value or "").strip().upper()
        if current == target:
            return row_number
    return None


def read_parcel_row(ws, row_number):
    values = [ws.cell(row_number, col).value for col in range(1, len(MASTER_HEADERS) + 1)]
    return dict(zip(MASTER_HEADERS, values))


# =========================================================
# EXISTING PARCELS / SEARCH
# =========================================================
@app.route("/parcels")
def parcels():
    try:
        search = request.args.get("q", "").strip().lower()
        with LOCK:
            ensure_workbook()
            wb = load_workbook(DB_FILE, read_only=True, data_only=True)
            ws = wb["Parcel_Master"]
            records = []
            for row in ws.iter_rows(min_row=2, values_only=True):
                if not row or not row[0]:
                    continue
                record = dict(zip(MASTER_HEADERS, row[:len(MASTER_HEADERS)]))
                if search:
                    searchable = " ".join(str(v or "") for v in record.values()).lower()
                    if search not in searchable:
                        continue
                barcode_id = str(record["Barcode_ID"])
                records.append({**record, "pdf_exists": (BARCODE_DIR / f"{barcode_id}.pdf").is_file()})
            wb.close()

        body = """
        <h1>Existing Parcels / Barcode List</h1>
        <p class="muted">Search, edit, print and download saved parcel entries.</p>
        <div class="card">
          <form method="get" action="/parcels" class="search-form">
            <label>SEARCH BARCODE / INVOICE / PART / ADDRESS</label>
            <input name="q" value="{{ search }}" placeholder="Enter barcode, invoice, part code...">
            <button type="submit">Search</button>
            <a class="btn secondary" href="/parcels">Clear</a>
          </form>
        </div>
        <div class="notice"><b>Records found:</b> {{ records|length }}</div>
        <div class="card" style="overflow-x:auto">
          <table style="width:100%;border-collapse:collapse;min-width:900px">
            <thead><tr style="background:#eff6ff;text-align:left">
              <th style="padding:12px">Barcode ID</th><th style="padding:12px">Invoice</th>
              <th style="padding:12px">Part Name</th><th style="padding:12px">Part Code</th>
              <th style="padding:12px">Quantity</th><th style="padding:12px">Total Boxes</th><th style="padding:12px">Created Date</th><th style="padding:12px">Actions</th>
            </tr></thead><tbody>
            {% for r in records %}<tr>
              <td style="padding:12px"><b class="barcode-id">{{ r.Barcode_ID }}</b></td>
              <td style="padding:12px">{{ r.Invoice_Number or '-' }}</td>
              <td style="padding:12px">{{ r.Part_Name or '-' }}</td>
              <td style="padding:12px">{{ r.Part_Code or '-' }}</td>
              <td style="padding:12px">{{ r.Quantity or '-' }}</td>
              <td style="padding:12px">{{ r.Total_Boxes or '-' }}</td>
              <td style="padding:12px">{{ show_date(r.Created_Date) }}</td>
              <td style="padding:12px">
                <a class="btn secondary" href="{{ url_for('edit_parcel', barcode_id=r.Barcode_ID) }}">Edit</a>
                {% if r.pdf_exists %}
                  <a class="btn" target="_blank" href="{{ url_for('print_label', barcode_id=r.Barcode_ID) }}">Print</a>
                  <a class="btn secondary" href="{{ url_for('download_labels', filename=r.Barcode_ID ~ '.pdf') }}">Download</a>
                {% else %}
                  <a class="btn" href="{{ url_for('regenerate_label', barcode_id=r.Barcode_ID) }}">Create PDF</a>
                {% endif %}
              </td>
            </tr>{% else %}
              <tr><td colspan="8" style="padding:25px;text-align:center">No parcel records found.</td></tr>
            {% endfor %}</tbody>
          </table>
        </div>
        """
        return page("Existing Parcels", render_template_string(body, records=records, search=search, show_date=_display_value))
    except Exception as exc:
        return page("Parcel Error", f'<div class="error">{html.escape(str(exc))}</div>'), 500


# =========================================================
# EDIT EXISTING PARCEL
# =========================================================
@app.route("/edit/<barcode_id>", methods=["GET", "POST"])
def edit_parcel(barcode_id):
    wb = None
    try:
        with LOCK:
            ensure_workbook()
            wb = load_workbook(DB_FILE)
            ws = wb["Parcel_Master"]
            found_row = find_parcel_row(ws, barcode_id)
            if found_row is None:
                wb.close()
                return page("Parcel Not Found", '<div class="error">Parcel record not found.</div>'), 404
            existing = read_parcel_row(ws, found_row)

            if request.method == "POST":
                total = int(request.form.get("total_boxes", "1"))
                quantity = float(request.form.get("quantity", "").strip())
                if not 1 <= total <= 500:
                    raise ValueError("Total boxes must be between 1 and 500.")
                if quantity <= 0:
                    raise ValueError("Quantity must be greater than zero.")
                updated = {
                    "Barcode_ID": existing["Barcode_ID"],
                    "From_Address": request.form.get("from_address", "").strip(),
                    "To_Address": request.form.get("to_address", "").strip(),
                    "Invoice_Number": request.form.get("invoice_number", "").strip(),
                    "Part_Name": request.form.get("part_name", "").strip(),
                    "Part_Code": request.form.get("part_code", "").strip(),
                    "Material_Quality": existing.get("Material_Quality", "") or "",
                    "Box_Quality": existing.get("Box_Quality", "") or "",
                    "Total_Boxes": total,
                    "Quantity": quantity,
                    "Created_Date": existing.get("Created_Date") or datetime.now().date(),
                }
                required = ["From_Address", "To_Address", "Invoice_Number", "Part_Name", "Part_Code"]
                if not all(updated[key] for key in required):
                    raise ValueError("Please fill all required fields.")
                for col, header in enumerate(MASTER_HEADERS, start=1):
                    ws.cell(found_row, col).value = updated[header]
                scans = wb["Scan_Records"]
                for scan_row in range(2, scans.max_row + 1):
                    scan_id = str(scans.cell(scan_row, 1).value or "").strip().upper()
                    if scan_id == str(barcode_id).strip().upper():
                        for col, header in enumerate(MASTER_HEADERS, start=1):
                            scans.cell(scan_row, col).value = updated[header]
                save_workbook(wb)
                wb.close()
                wb = None
                make_label_pdf([updated])
                return page("Parcel Updated", f'<div class="success"><h2>Parcel updated successfully!</h2><p>Barcode: <b>{html.escape(str(barcode_id))}</b></p><p>Excel and matching scan details updated. Label PDF refreshed.</p><a class="btn" href="/parcels">View All Parcels</a><a class="btn secondary" target="_blank" href="/print-label/{html.escape(str(barcode_id))}">Print Updated Label</a></div>')
            wb.close()
            wb = None

        body = """
        <h1>Edit Existing Parcel</h1><p class="muted">Barcode ID remains unchanged.</p>
        <form method="post" class="card">
          <div class="field"><label>BARCODE ID</label><input value="{{ r.Barcode_ID }}" disabled></div>
          <div class="grid">
            <div class="field"><label>FROM ADDRESS *</label><input name="from_address" value="{{ r.From_Address or '' }}" required></div>
            <div class="field"><label>TO ADDRESS *</label><input name="to_address" value="{{ r.To_Address or '' }}" required></div>
            <div class="field"><label>INVOICE NUMBER *</label><input name="invoice_number" value="{{ r.Invoice_Number or '' }}" required></div>
            <div class="field"><label>PART NAME *</label><input name="part_name" value="{{ r.Part_Name or '' }}" required></div>
            <div class="field"><label>PART CODE *</label><input name="part_code" value="{{ r.Part_Code or '' }}" required></div>
            <div class="field"><label>QUANTITY *</label><input name="quantity" type="number" min="0.01" step="any" value="{{ r.Quantity or '' }}" required></div>
            <div class="field"><label>TOTAL BOXES *</label><input name="total_boxes" type="number" min="1" max="500" value="{{ r.Total_Boxes or 1 }}" required></div>
          </div>
          <button type="submit">Save Updated Details</button><a class="btn secondary" href="/parcels">Cancel</a>
        </form>
        """
        return page("Edit Parcel", render_template_string(body, r=existing))
    except PermissionError:
        if wb is not None: wb.close()
        return page("Excel Locked", '<div class="error">Close Excel and try again.</div>'), 423
    except Exception as exc:
        if wb is not None: wb.close()
        return page("Edit Error", f'<div class="error">{html.escape(str(exc))}<br><a href="/parcels">Back to Parcels</a></div>'), 400


# =========================================================
# REGENERATE A MISSING INDIVIDUAL LABEL
# =========================================================
@app.route("/regenerate-label/<barcode_id>")
def regenerate_label(barcode_id):
    wb = None
    try:
        with LOCK:
            ensure_workbook()
            wb = load_workbook(DB_FILE, read_only=True, data_only=True)
            ws = wb["Parcel_Master"]
            row_number = find_parcel_row(ws, barcode_id)
            if row_number is None:
                wb.close()
                return "Parcel not found", 404
            record = read_parcel_row(ws, row_number)
            wb.close()
            wb = None
        make_label_pdf([record])
        return page("Label Created", f'<div class="success"><h2>Barcode PDF created</h2><p>{html.escape(str(barcode_id))}</p><a class="btn" target="_blank" href="/print-label/{html.escape(str(barcode_id))}">Print</a><a class="btn secondary" href="/parcels">Back to Parcels</a></div>')
    except Exception as exc:
        if wb is not None: wb.close()
        return page("Label Error", f'<div class="error">{html.escape(str(exc))}</div>'), 500



# =========================================================
# SCAN HISTORY AND PENDING PARCELS
# =========================================================
def _sheet_records(ws):
    """Read a worksheet using its own header row (safe with older workbooks)."""
    headers = [str(cell.value or "").strip() for cell in ws[1]]
    records = []
    for values in ws.iter_rows(min_row=2, values_only=True):
        if not values or not any(value is not None for value in values):
            continue
        item = {header: values[index] if index < len(values) else None
                for index, header in enumerate(headers) if header}
        if item.get("Barcode_ID"):
            records.append(item)
    return records


def _display_value(value):
    if value is None or value == "":
        return "-"
    if hasattr(value, "strftime"):
        try:
            return value.strftime("%d-%m-%Y")
        except Exception:
            pass
    return str(value)


@app.route("/scan-history")
def scan_history():
    search = request.args.get("q", "").strip().lower()
    wb = None
    try:
        with LOCK:
            ensure_workbook()
            wb = load_workbook(DB_FILE, read_only=True, data_only=True)
            records = _sheet_records(wb["Scan_Records"])
            wb.close()
            wb = None
        records.reverse()
        if search:
            records = [r for r in records if search in " ".join(_display_value(v) for v in r.values()).lower()]
        columns = [
            ("Barcode_ID", "Barcode ID"), ("Invoice_Number", "Invoice"),
            ("Part_Name", "Part Name"), ("Part_Code", "Part Code"),
            ("From_Address", "From"), ("To_Address", "To"),
            ("Quantity", "Quantity"), ("Total_Boxes", "Total Boxes"),
            ("Created_Date", "Created Date"), ("Scan_Date", "Scan Date"), ("Scan_Time", "Scan Time"),
        ]
        body = render_template_string("""
          <h1>Scan History</h1>
          <p class="muted">Successfully scanned boxes. Newest scans appear first.</p>
          <div class="count-line"><div class="count-chip">Scanned records: {{ records|length }}</div></div>
          <form class="history-tools" method="get">
            <input name="q" value="{{ search }}" placeholder="Search barcode, invoice, part, address...">
            <button type="submit">Search</button><a class="btn secondary" href="/scan-history">Clear</a>
          </form>
          <section class="card table-wrap"><table><thead><tr>
          {% for key,label in columns %}<th>{{ label }}</th>{% endfor %}<th>Status</th>
          </tr></thead><tbody>
          {% for record in records %}<tr>
            {% for key,label in columns %}<td>{% if key == 'Barcode_ID' %}<span class="barcode-id">{{ record.get(key) or '-' }}</span>{% else %}{{ show(record.get(key)) }}{% endif %}</td>{% endfor %}
            <td><span class="status-badge status-scanned">SCANNED</span></td>
          </tr>{% else %}<tr><td colspan="{{ columns|length + 1 }}" style="text-align:center;color:#64748b">No scan records found.</td></tr>{% endfor %}
          </tbody></table></section>
          <a class="btn" href="/scan">Scan Another Parcel</a>
        """, records=records, columns=columns, search=search, show=_display_value)
        return page("Scan History", body)
    except Exception as exc:
        if wb is not None:
            wb.close()
        return page("Scan History Error", f'<div class="error">{html.escape(str(exc))}</div>'), 500


@app.route("/pending-parcels")
def pending_parcels():
    search = request.args.get("q", "").strip().lower()
    wb = None
    try:
        with LOCK:
            ensure_workbook()
            wb = load_workbook(DB_FILE, read_only=True, data_only=True)
            master_records = _sheet_records(wb["Parcel_Master"])
            scan_records = _sheet_records(wb["Scan_Records"])
            wb.close()
            wb = None
        scanned_ids = {str(r.get("Barcode_ID", "")).strip().upper() for r in scan_records}
        pending = [r for r in master_records if str(r.get("Barcode_ID", "")).strip().upper() not in scanned_ids]
        if search:
            pending = [r for r in pending if search in " ".join(_display_value(v) for v in r.values()).lower()]
        columns = [
            ("Barcode_ID", "Barcode ID"), ("Invoice_Number", "Invoice"),
            ("Part_Name", "Part Name"), ("Part_Code", "Part Code"),
            ("From_Address", "From"), ("To_Address", "To"),
            ("Quantity", "Quantity"), ("Total_Boxes", "Total Boxes"),
            ("Created_Date", "Created Date"),
        ]
        body = render_template_string("""
          <h1>Pending Parcels</h1>
          <p class="muted">Registered box barcodes that have not been scanned yet. A successful scan automatically removes that barcode from this list.</p>
          <div class="count-line"><div class="count-chip">Pending boxes: {{ records|length }}</div><div class="count-chip">Total scanned records: {{ scanned_count }}</div></div>
          <form class="history-tools" method="get">
            <input name="q" value="{{ search }}" placeholder="Search barcode, invoice, part, address...">
            <button type="submit">Search</button><a class="btn secondary" href="/pending-parcels">Clear</a>
          </form>
          <section class="card table-wrap"><table><thead><tr>
          {% for key,label in columns %}<th>{{ label }}</th>{% endfor %}<th>Status</th><th>Action</th>
          </tr></thead><tbody>
          {% for record in records %}<tr>
            {% for key,label in columns %}<td>{% if key == 'Barcode_ID' %}<span class="barcode-id">{{ record.get(key) or '-' }}</span>{% else %}{{ show(record.get(key)) }}{% endif %}</td>{% endfor %}
            <td><span class="status-badge status-pending">PENDING</span></td>
            <td><a class="btn" href="/scan">Scan</a></td>
          </tr>{% else %}<tr><td colspan="{{ columns|length + 2 }}" style="text-align:center;color:#64748b">No pending parcels. All registered barcodes have been scanned.</td></tr>{% endfor %}
          </tbody></table></section>
          <a class="btn secondary" href="/parcels">View All Parcels</a>
        """, records=pending, columns=columns, search=search, scanned_count=len(scanned_ids), show=_display_value)
        return page("Pending Parcels", body)
    except Exception as exc:
        if wb is not None:
            wb.close()
        return page("Pending Parcels Error", f'<div class="error">{html.escape(str(exc))}</div>'), 500


# =========================================================
# LOCAL IP AND STARTUP
# =========================================================
def get_local_ip():
    sock = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)

    try:
        sock.connect(("8.8.8.8", 80))
        ip = sock.getsockname()[0]
    except Exception:
        ip = "127.0.0.1"
    finally:
        sock.close()

    return ip


if __name__ == "__main__":
    ensure_workbook()

    print("\nParcelTrack is running")
    print("This PC: http://127.0.0.1:5000")
    print(f"Same Wi-Fi: http://{get_local_ip()}:5000")
    print(f"EXACT EXCEL FILE: {DB_FILE}")
    print("Keep this window open. Press Ctrl+C to stop.\n")

    app.run(host="0.0.0.0", port=5000, debug=False)
