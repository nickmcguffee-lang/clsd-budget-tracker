import csv
import io
import math
from datetime import date
from flask import Flask, render_template, request, redirect, url_for, flash, make_response
from flask_sqlalchemy import SQLAlchemy
from sqlalchemy import or_
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn

app = Flask(__name__)
app.config['SQLALCHEMY_DATABASE_URI'] = 'sqlite:///clsd.db'
app.secret_key = 'clsd_tracker_dev_key'
db = SQLAlchemy(app)

TA_RATE = 95.0
PPS_DEFAULT = 84.0


class Budget(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    category = db.Column(db.String(50))
    year = db.Column(db.Integer)
    budget = db.Column(db.Float)


class Shipment(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    month = db.Column(db.String(20))
    total_sets = db.Column(db.Integer, default=0)
    total_books = db.Column(db.Integer, default=0)
    total_shipping = db.Column(db.Float, default=0)
    ta_hrs_yr2 = db.Column(db.Float, default=0)
    ta_hrs_yr1_committed = db.Column(db.Float, default=0)
    invoice_number = db.Column(db.String(20))
    invoice_date = db.Column(db.String(20))
    invoiced = db.Column(db.Boolean, default=False)
    price_per_set = db.Column(db.Float, default=84.0)

    @property
    def sets_yr1(self):
        return math.ceil((self.total_sets or 0) / 2)

    @property
    def sets_yr2(self):
        return math.floor((self.total_sets or 0) / 2)

    @property
    def shipping_yr1(self):
        return (self.total_shipping or 0) / 2

    @property
    def shipping_yr2(self):
        return (self.total_shipping or 0) / 2

    @property
    def cost_yr1(self):
        return self.sets_yr1 * (self.price_per_set or PPS_DEFAULT)

    @property
    def cost_yr2(self):
        return self.sets_yr2 * (self.price_per_set or PPS_DEFAULT)

    @property
    def ta_hours(self):
        return (self.ta_hrs_yr2 or 0) + (self.ta_hrs_yr1_committed or 0)

    @property
    def ta_cost_yr2(self):
        return (self.ta_hrs_yr2 or 0) * TA_RATE

    @property
    def ta_cost_yr1(self):
        return (self.ta_hrs_yr1_committed or 0) * TA_RATE

    @property
    def ta_cost(self):
        """Total TA cost (Year 1 + Year 2 combined)."""
        return (self.ta_hours or 0) * TA_RATE

    @property
    def total_yr1(self):
        return self.cost_yr1 + self.shipping_yr1 + (self.extra_orders_yr1 or 0)

    @property
    def total_yr2(self):
        return self.cost_yr2 + self.shipping_yr2 + (self.extra_orders_yr2 or 0) + self.ta_cost_yr2

    @property
    def has_data(self):
        return (self.total_sets or 0) > 0 or (self.ta_hours or 0) > 0

    extra_order_items = db.relationship('ExtraOrder', backref='shipment', lazy=True)

    @property
    def extra_orders_yr1(self):
        return sum(eo.total or 0 for eo in self.extra_order_items if eo.year == 1)

    @property
    def extra_orders_yr2(self):
        return sum(eo.total or 0 for eo in self.extra_order_items if eo.year == 2)

    @property
    def extra_orders_desc(self):
        descs = [eo.description for eo in self.extra_order_items if eo.description]
        return '; '.join(descs) if descs else None


class ExtraOrder(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    shipment_id = db.Column(db.Integer, db.ForeignKey('shipment.id'), nullable=False)
    city = db.Column(db.String(100))
    description = db.Column(db.String(200))
    quantity = db.Column(db.Float, default=0)
    unit_price = db.Column(db.Float, default=0)
    shipping = db.Column(db.Float, default=0)
    total = db.Column(db.Float, default=0)
    year = db.Column(db.Integer, default=2)
    invoice_number = db.Column(db.String(20))


class ShipmentCityBreakdown(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    shipment_id = db.Column(db.Integer, db.ForeignKey('shipment.id'), nullable=False)
    city = db.Column(db.String(100))
    sets = db.Column(db.Integer, default=0)
    year = db.Column(db.Integer, default=2)


class ShipmentSiteRow(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    shipment_id = db.Column(db.Integer, db.ForeignKey('shipment.id'), nullable=False)
    teacher = db.Column(db.String(200))
    city = db.Column(db.String(100))
    sets = db.Column(db.Integer, default=0)
    year = db.Column(db.Integer, default=2)
    address = db.Column(db.String(200))
    zip_code = db.Column(db.String(10))


MONTH_ABBRS = {'Jan': 1, 'Feb': 2, 'Mar': 3, 'Apr': 4, 'May': 5, 'Jun': 6,
               'Jul': 7, 'Aug': 8, 'Sep': 9, 'Oct': 10, 'Nov': 11, 'Dec': 12}


def normalize_month(sheet_name):
    """Convert 'October 2025' to 'Oct 2025'."""
    parts = sheet_name.strip().split()
    if len(parts) == 2:
        return f"{parts[0][:3]} {parts[1]}"
    return sheet_name


def month_sort_key(month_str):
    parts = month_str.split()
    if len(parts) == 2:
        return (int(parts[1]), MONTH_ABBRS.get(parts[0], 0))
    return (9999, 0)


@app.template_filter('currency')
def currency_filter(value):
    if value is None:
        return '—'
    return "${:,.2f}".format(float(value))


@app.template_filter('dc')
def dash_currency_filter(value):
    """Currency or dash if zero/None."""
    if not value:
        return '—'
    return "${:,.2f}".format(float(value))


def _shipment_totals(shipments):
    """Compute Yr1/Yr2 BD and TA costs for a list of shipments."""
    yr1_bd = sum(s.total_yr1 for s in shipments)
    yr2_bd = sum(s.cost_yr2 + s.shipping_yr2 + (s.extra_orders_yr2 or 0) for s in shipments)
    yr1_ta = sum(s.ta_cost_yr1 for s in shipments)
    yr2_ta = sum(s.ta_cost_yr2 for s in shipments)
    return yr1_bd, yr2_bd, yr1_ta, yr2_ta


def get_pending_summary():
    """Year 2 only — Year 1 is fully billed."""
    pending = Shipment.query.filter(
        Shipment.invoiced == False,
        or_(Shipment.total_sets > 0, Shipment.ta_hrs_yr2 > 0)
    ).all()

    months = []
    total_sets_yr2 = 0
    total_ta_hrs_yr2 = 0
    total_amount = 0.0

    for s in pending:
        months.append(s.month)
        total_sets_yr2 += s.sets_yr2
        total_ta_hrs_yr2 += (s.ta_hrs_yr2 or 0)
        total_amount += s.cost_yr2 + s.shipping_yr2 + (s.extra_orders_yr2 or 0) + s.ta_cost_yr2

    return {
        'shipments': pending,
        'months': months,
        'total_sets_yr2': total_sets_yr2,
        'total_ta_hrs_yr2': total_ta_hrs_yr2,
        'total_amount': total_amount,
        'count': len(pending)
    }


@app.route("/")
def home():
    yr1 = Budget.query.filter_by(year=1).all()
    yr2 = Budget.query.filter_by(year=2).all()

    all_shipments = Shipment.query.all()
    invoiced_shipments = Shipment.query.filter_by(invoiced=True).all()

    yr1_bd_u, yr2_bd_u, yr1_ta_u, yr2_ta_u = _shipment_totals(all_shipments)
    _, yr2_bd_i, _, yr2_ta_i = _shipment_totals(invoiced_shipments)
    yr1_bd_i = yr1_bd_u  # Year 1 BD is fully billed
    yr1_ta_i = 0          # Year 1 TA is committed but not yet invoiced

    computed = {
        'yr1': {
            'book': {'used': yr1_bd_u, 'invoiced': yr1_bd_i},
            'ta':   {'used': yr1_ta_u, 'invoiced': yr1_ta_i},
        },
        'yr2': {
            'book': {'used': yr2_bd_u, 'invoiced': yr2_bd_i},
            'ta':   {'used': yr2_ta_u, 'invoiced': yr2_ta_i},
        },
    }

    yr1_budget = sum(item.budget for item in yr1)
    yr2_budget = sum(item.budget for item in yr2)
    total_budget = yr1_budget + yr2_budget
    total_used = yr1_bd_u + yr2_bd_u + yr2_ta_u
    total_invoiced = yr1_bd_i + yr2_bd_i + yr2_ta_i

    yr2_bd_budget = sum(item.budget for item in yr2 if item.category == 'Book Distribution')
    yr2_remaining_bd = yr2_bd_budget - yr2_bd_u
    split_active = yr2_remaining_bd > 0

    # TA Summary
    non_invoiced_shipments = [s for s in all_shipments if not s.invoiced]
    yr2_ta_hrs_invoiced  = sum(s.ta_hrs_yr2 or 0 for s in invoiced_shipments)
    yr2_ta_hrs_pending   = sum(s.ta_hrs_yr2 or 0 for s in non_invoiced_shipments)
    yr1_ta_hrs_committed = sum(s.ta_hrs_yr1_committed or 0 for s in all_shipments)
    yr2_ta_budget_val = sum(item.budget for item in yr2 if item.category == 'Technical Assistance')
    yr1_ta_budget_val = sum(item.budget for item in yr1 if item.category == 'Technical Assistance')
    ta_summary = {
        'total_hours':        yr2_ta_hrs_invoiced + yr2_ta_hrs_pending + yr1_ta_hrs_committed,
        'yr2_invoiced_hrs':   yr2_ta_hrs_invoiced,
        'yr2_pending_hrs':    yr2_ta_hrs_pending,
        'yr1_committed_hrs':  yr1_ta_hrs_committed,
        'yr2_invoiced_cost':  yr2_ta_hrs_invoiced  * TA_RATE,
        'yr2_pending_cost':   yr2_ta_hrs_pending   * TA_RATE,
        'yr1_committed_cost': yr1_ta_hrs_committed * TA_RATE,
        'yr2_budget':         yr2_ta_budget_val,
        'yr1_budget':         yr1_ta_budget_val,
        'yr2_remaining':      yr2_ta_budget_val - (yr2_ta_hrs_invoiced + yr2_ta_hrs_pending) * TA_RATE,
        'yr1_remaining':      yr1_ta_budget_val - yr1_ta_hrs_committed * TA_RATE,
    }

    pending = get_pending_summary()
    return render_template(
        "index.html",
        yr1=yr1, yr2=yr2,
        computed=computed,
        total_budget=total_budget,
        total_used=total_used,
        total_invoiced=total_invoiced,
        pending=pending,
        ta_rate=TA_RATE,
        split_active=split_active,
        yr2_remaining_bd=yr2_remaining_bd,
        ta_summary=ta_summary,
    )


@app.route("/shipments")
def shipments():
    all_shipments = Shipment.query.all()
    extra_orders = ExtraOrder.query.join(Shipment).order_by(Shipment.id).all()
    return render_template("shipments.html", shipments=all_shipments,
                           extra_orders=extra_orders, ta_rate=TA_RATE)


@app.route("/shipments/update/<int:id>", methods=["POST"])
def update_shipment(id):
    s = Shipment.query.get(id)
    s.total_sets = int(request.form.get("total_sets") or 0)
    s.total_books = s.total_sets * 32
    s.total_shipping = float(request.form.get("total_shipping") or 0)
    s.ta_hrs_yr2 = float(request.form.get("ta_hrs_yr2") or 0)
    s.ta_hrs_yr1_committed = float(request.form.get("ta_hrs_yr1_committed") or 0)
    s.price_per_set = float(request.form.get("price_per_set") or 84)
    s.invoice_number = request.form.get("invoice_number") or None
    s.invoice_date = request.form.get("invoice_date") or None
    s.invoiced = request.form.get("invoiced") == "on"
    db.session.commit()
    flash("Shipment saved successfully.", "success")
    return redirect(url_for("shipments"))


@app.route("/extra-order/save", methods=["POST"])
def save_extra_order():
    eo_id = request.form.get("extra_order_id")
    is_new = not eo_id
    if eo_id:
        eo = ExtraOrder.query.get(int(eo_id))
    else:
        eo = ExtraOrder()

    # Resolve shipment_id from month name or direct id
    month_name = request.form.get("month", "").strip()
    if month_name:
        s = Shipment.query.filter_by(month=month_name).first()
        eo.shipment_id = s.id if s else int(request.form.get("shipment_id") or 0)
    else:
        eo.shipment_id = int(request.form.get("shipment_id") or 0)
    eo.city = request.form.get("city", "").strip() or None
    eo.description = request.form.get("description", "").strip()
    eo.quantity = float(request.form.get("quantity") or 0)
    eo.unit_price = float(request.form.get("unit_price") or 0)
    eo.shipping = float(request.form.get("shipping") or 0)
    eo.total = (eo.quantity * eo.unit_price) + eo.shipping
    eo.year = 2 if request.form.get("year_2") == "on" else 1
    eo.invoice_number = request.form.get("invoice_number", "").strip() or None

    if is_new:
        db.session.add(eo)
    db.session.commit()
    flash("Extra order saved.", "success")
    return redirect(url_for("shipments"))


@app.route("/extra-order/delete/<int:id>", methods=["POST"])
def delete_extra_order(id):
    eo = ExtraOrder.query.get(id)
    if eo:
        db.session.delete(eo)
        db.session.commit()
    flash("Extra order deleted.", "success")
    return redirect(url_for("shipments"))


@app.route("/invoice")
def invoice():
    pending = Shipment.query.filter(
        Shipment.invoiced == False,
        or_(Shipment.total_sets > 0, Shipment.ta_hrs_yr2 > 0)
    ).all()
    pending_ids = [s.id for s in pending]
    extras_by_month = {}
    if pending_ids:
        all_extras = ExtraOrder.query.filter(
            ExtraOrder.shipment_id.in_(pending_ids),
            ExtraOrder.year == 2,
        ).all()
        for eo in all_extras:
            extras_by_month.setdefault(eo.shipment_id, []).append(eo)
    return render_template("invoice.html", pending=pending,
                           extras_by_month=extras_by_month, ta_rate=TA_RATE)


@app.route("/invoice/save", methods=["POST"])
def save_invoice():
    invoice_number = request.form.get("invoice_number", "").strip()
    invoice_date = request.form.get("invoice_date", "").strip()
    month_ids = request.form.getlist("month_ids")
    for sid in month_ids:
        s = Shipment.query.get(int(sid))
        if s:
            s.invoiced = True
            s.invoice_number = invoice_number
            s.invoice_date = invoice_date
    db.session.commit()
    flash("Invoice saved. Selected months marked as invoiced.", "success")
    return redirect(url_for("shipments"))


@app.route("/invoice/summary-doc", methods=["POST"])
def invoice_summary_doc():
    invoice_number = request.form.get("invoice_number", "").strip() or "DRAFT"
    month_ids = [int(x) for x in request.form.getlist("month_ids")]
    if not month_ids:
        flash("No months selected.", "error")
        return redirect(url_for("invoice"))

    shipments = Shipment.query.filter(Shipment.id.in_(month_ids)).all()
    shipments.sort(key=lambda s: month_sort_key(s.month))
    ship_ids = [s.id for s in shipments]

    extras_by_month = {}
    if ship_ids:
        all_extras = ExtraOrder.query.filter(
            ExtraOrder.shipment_id.in_(ship_ids),
            ExtraOrder.year == 2,
        ).all()
        for eo in all_extras:
            extras_by_month.setdefault(eo.shipment_id, []).append(eo)

    # ── Build document ──
    doc = Document()
    style = doc.styles['Normal']
    style.font.name = 'Calibri'
    style.font.size = Pt(10)

    # Email body above the table
    email_lines = [
        'Hi Chris,',
        '',
        'Could you please create an invoice for NCFF with the following details:',
    ]
    for line in email_lines:
        p = doc.add_paragraph()
        r = p.add_run(line)
        r.font.name = 'Calibri'
        r.font.size = Pt(10)

    # ── Table ──
    table = doc.add_table(rows=1, cols=4)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = True

    for col, width in zip(table.columns, [Inches(4.0), Inches(0.7), Inches(1.1), Inches(1.1)]):
        col.width = width

    NAVY = '1F4E79'
    LIGHT_BLUE = 'BDD7EE'

    def set_cell_shading(cell, color):
        tc_pr = cell._element.get_or_add_tcPr()
        shd = tc_pr.makeelement(qn('w:shd'), {
            qn('w:val'): 'clear', qn('w:color'): 'auto', qn('w:fill'): color,
        })
        tc_pr.append(shd)

    # Style header row
    hdr = table.rows[0]
    for i, label in enumerate(['DESCRIPTION', 'QTY', 'UNIT PRICE', 'AMOUNT']):
        cell = hdr.cells[i]
        cell.text = ''
        p = cell.paragraphs[0]
        r = p.add_run(label)
        r.bold = True
        r.font.name = 'Calibri'
        r.font.size = Pt(9)
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        if i > 0:
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        set_cell_shading(cell, NAVY)

    def fmt_currency(n):
        return '${:,.2f}'.format(n)

    def add_row(desc, qty, price, amount, bold=False, fill=None):
        row = table.add_row()
        vals = [desc, qty, price, amount]
        for i, val in enumerate(vals):
            cell = row.cells[i]
            cell.text = ''
            p = cell.paragraphs[0]
            r = p.add_run(str(val))
            r.bold = bold
            r.font.name = 'Calibri'
            r.font.size = Pt(10)
            if i > 0:
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            if fill:
                set_cell_shading(cell, fill)
        return row

    subtotal = 0
    total_ta_hrs = 0

    for s in shipments:
        pps = s.price_per_set or PPS_DEFAULT
        cost2 = s.cost_yr2
        ship2 = s.shipping_yr2
        eo_shipping = sum(eo.shipping or 0 for eo in extras_by_month.get(s.id, []))
        combined_ship = ship2 + eo_shipping
        total_ta_hrs += (s.ta_hrs_yr2 or 0)

        # Month label row
        add_row(s.month.upper(), '', '', '', bold=True, fill=LIGHT_BLUE)

        # Book sets
        if s.sets_yr2 > 0:
            subtotal += cost2
            add_row(
                f'Monthly Book Sets',
                str(s.sets_yr2), fmt_currency(pps), fmt_currency(cost2)
            )

        # Extra orders
        for eo in extras_by_month.get(s.id, []):
            eo_amount = (eo.quantity or 0) * (eo.unit_price or 0)
            subtotal += eo_amount
            add_row(
                eo.description,
                str(int(eo.quantity or 0)),
                fmt_currency(eo.unit_price or 0),
                fmt_currency(eo_amount)
            )

        # Shipping
        if combined_ship > 0:
            subtotal += combined_ship
            add_row(
                'Shipping and Handling',
                '1', fmt_currency(combined_ship), fmt_currency(combined_ship)
            )

    # Technical Assistance
    if total_ta_hrs > 0:
        ta_cost = total_ta_hrs * TA_RATE
        subtotal += ta_cost
        add_row('TECHNICAL ASSISTANCE', '', '', '', bold=True, fill=LIGHT_BLUE)
        add_row(
            'Technical Assistance Hours',
            str(int(total_ta_hrs)),
            f'${TA_RATE:.2f}/hr',
            fmt_currency(ta_cost)
        )

    # Taxes row
    add_row('Taxes', '', '', '')

    # Blank row
    add_row('', '', '', '')

    # Subtotal
    add_row('Subtotal', '', '', fmt_currency(subtotal), bold=True)

    # Total Due — amount left blank for accountant
    add_row('TOTAL DUE', '', '', '', bold=True)

    # ── Set table borders ──
    tbl = table._tbl
    tbl_pr = tbl.tblPr if tbl.tblPr is not None else tbl.makeelement(qn('w:tblPr'), {})
    borders = tbl_pr.makeelement(qn('w:tblBorders'), {})
    for edge in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        el = borders.makeelement(qn(f'w:{edge}'), {
            qn('w:val'): 'single', qn('w:sz'): '4',
            qn('w:space'): '0', qn('w:color'): 'CCCCCC',
        })
        borders.append(el)
    tbl_pr.append(borders)

    # Closing lines after table
    closing_lines = [
        '',
        'I attached a spreadsheet to help with calculating taxes. '
        'Let me know if you need any other information.',
        '',
        'Thanks,',
        'Nick',
    ]
    for line in closing_lines:
        p = doc.add_paragraph()
        r = p.add_run(line)
        r.font.name = 'Calibri'
        r.font.size = Pt(10)

    # ── Return as download ──
    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    filename = f'CLSD_YR2_Inv_{invoice_number}_Chris.docx'
    response = make_response(buf.getvalue())
    response.headers['Content-Type'] = (
        'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
    )
    response.headers['Content-Disposition'] = f'attachment; filename="{filename}"'
    return response


@app.route("/import/ncff-report", methods=["POST"])
def ncff_report():
    month_ids = [int(x) for x in request.form.getlist("month_ids")]
    if not month_ids:
        flash("No months selected.", "error")
        return redirect(url_for("import_page"))

    shipments = Shipment.query.filter(Shipment.id.in_(month_ids)).all()
    shipments.sort(key=lambda s: month_sort_key(s.month))

    FULL_MONTHS = {
        'Jan': 'January', 'Feb': 'February', 'Mar': 'March', 'Apr': 'April',
        'May': 'May', 'Jun': 'June', 'Jul': 'July', 'Aug': 'August',
        'Sep': 'September', 'Oct': 'October', 'Nov': 'November', 'Dec': 'December',
    }

    arial = Font(name='Arial')
    arial_bold = Font(name='Arial', bold=True)
    navy_fill = PatternFill(start_color='1F4E79', end_color='1F4E79', fill_type='solid')
    white_bold = Font(name='Arial', bold=True, color='FFFFFF')
    headers = [
        'name of teacher or home visitor',
        'Number of sets',
        'building address',
        'city',
        'state',
        'zip',
    ]
    col_widths = [30, 14, 25, 14, 8, 10]

    wb = Workbook()
    wb.remove(wb.active)  # remove default sheet

    for s in shipments:
        site_rows = ShipmentSiteRow.query.filter_by(
            shipment_id=s.id, year=2,
        ).order_by(ShipmentSiteRow.sets.desc()).all()

        # Full month name for tab (e.g. "January 2026")
        parts = s.month.split()
        tab_name = f"{FULL_MONTHS.get(parts[0], parts[0])} {parts[1]}" if len(parts) == 2 else s.month

        ws = wb.create_sheet(tab_name)

        # Header row
        for c, h in enumerate(headers, 1):
            cell = ws.cell(row=1, column=c, value=h)
            cell.font = white_bold
            cell.fill = navy_fill

        # Data rows
        row = 2
        total_sets = 0
        for sr in site_rows:
            ws.cell(row=row, column=1, value=sr.teacher).font = arial
            ws.cell(row=row, column=2, value=sr.sets).font = arial
            ws.cell(row=row, column=3, value=sr.address or '').font = arial
            ws.cell(row=row, column=4, value=sr.city).font = arial
            ws.cell(row=row, column=5, value='NE').font = arial
            ws.cell(row=row, column=6, value=sr.zip_code or '').font = arial
            total_sets += sr.sets
            row += 1

        # Blank row + Total
        row += 1
        ws.cell(row=row, column=1, value='Total').font = arial_bold
        ws.cell(row=row, column=2, value=total_sets).font = arial_bold

        # Column widths
        for c, w in enumerate(col_widths, 1):
            ws.column_dimensions[get_column_letter(c)].width = w

    # If no sheets were created (no data), add a placeholder
    if not wb.sheetnames:
        ws = wb.create_sheet("No Data")
        ws.cell(row=1, column=1, value="No Year 2 site rows found for selected months.")

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)

    months_str = '_'.join(s.month.replace(' ', '_') for s in shipments)
    filename = f"NCFF_CLSD_YR2_Shipment_Report_{months_str}.xlsx"

    resp = make_response(buf.getvalue())
    resp.headers['Content-Disposition'] = f'attachment; filename="{filename}"'
    resp.headers['Content-Type'] = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    return resp


@app.route("/report")
def report():
    all_shipments = Shipment.query.order_by(Shipment.id).all()
    all_shipments.sort(key=lambda s: month_sort_key(s.month))

    # Filter by selected month IDs (default: months with data)
    selected_ids = request.args.getlist('month_ids')
    if selected_ids:
        selected_ids = [int(x) for x in selected_ids]
    else:
        selected_ids = [s.id for s in all_shipments if s.has_data]
    filtered = [s for s in all_shipments if s.id in selected_ids]

    # Totals for filtered range
    totals = {
        'sets':       sum(s.total_sets or 0 for s in filtered),
        'books':      sum(s.total_books or 0 for s in filtered),
        'shipping':   sum(s.total_shipping or 0 for s in filtered),
        'set_cost':   sum((s.total_sets or 0) * (s.price_per_set or 84) for s in filtered),
        'ta_hrs_yr2': sum(s.ta_hrs_yr2 or 0 for s in filtered),
        'ta_hrs_yr1': sum(s.ta_hrs_yr1_committed or 0 for s in filtered),
        'ta_cost':    sum(s.ta_cost for s in filtered),
        'extra':      sum((s.extra_orders_yr1 or 0) + (s.extra_orders_yr2 or 0) for s in filtered),
        'sets_yr1':   sum(s.sets_yr1 for s in filtered),
        'cost_yr1':   sum(s.cost_yr1 for s in filtered),
        'ship_yr1':   sum(s.shipping_yr1 for s in filtered),
        'total_yr1':  sum(s.total_yr1 for s in filtered),
        'sets_yr2':   sum(s.sets_yr2 for s in filtered),
        'cost_yr2':   sum(s.cost_yr2 for s in filtered),
        'ship_yr2':   sum(s.shipping_yr2 for s in filtered),
        'ta_cost_yr2': sum(s.ta_cost_yr2 for s in filtered),
        'total_yr2':  sum(s.total_yr2 for s in filtered),
    }

    # Budget data (full year)
    yr1 = Budget.query.filter_by(year=1).all()
    yr2 = Budget.query.filter_by(year=2).all()
    yr1_bd_u, yr2_bd_u, yr1_ta_u, yr2_ta_u = _shipment_totals(all_shipments)
    invoiced_shipments = [s for s in all_shipments if s.invoiced]
    non_invoiced = [s for s in all_shipments if not s.invoiced]
    _, yr2_bd_i, _, yr2_ta_i = _shipment_totals(invoiced_shipments)

    computed = {
        'yr1': {
            'book': {'used': yr1_bd_u, 'invoiced': yr1_bd_u},
            'ta':   {'used': yr1_ta_u, 'invoiced': 0},
        },
        'yr2': {
            'book': {'used': yr2_bd_u, 'invoiced': yr2_bd_i},
            'ta':   {'used': yr2_ta_u, 'invoiced': yr2_ta_i},
        },
    }

    ta_summary = {
        'total_hours':       sum(s.ta_hours for s in all_shipments),
        'yr2_invoiced_hrs':  sum(s.ta_hrs_yr2 or 0 for s in invoiced_shipments),
        'yr2_pending_hrs':   sum(s.ta_hrs_yr2 or 0 for s in non_invoiced),
        'yr1_committed_hrs': sum(s.ta_hrs_yr1_committed or 0 for s in all_shipments),
        'yr2_invoiced_cost': sum(s.ta_hrs_yr2 or 0 for s in invoiced_shipments) * TA_RATE,
        'yr2_pending_cost':  sum(s.ta_hrs_yr2 or 0 for s in non_invoiced) * TA_RATE,
        'yr1_committed_cost': sum(s.ta_hrs_yr1_committed or 0 for s in all_shipments) * TA_RATE,
    }

    return render_template(
        "report.html",
        shipments=filtered, all_shipments=all_shipments,
        selected_ids=selected_ids, totals=totals,
        yr1=yr1, yr2=yr2, computed=computed,
        ta_summary=ta_summary, ta_rate=TA_RATE,
        today=date.today().strftime('%B %d, %Y'),
    )


@app.route("/report/csv")
def report_csv():
    all_shipments = Shipment.query.order_by(Shipment.id).all()
    all_shipments.sort(key=lambda s: month_sort_key(s.month))

    selected_ids = request.args.getlist('month_ids')
    if selected_ids:
        selected_ids = [int(x) for x in selected_ids]
    else:
        selected_ids = [s.id for s in all_shipments if s.has_data]
    filtered = [s for s in all_shipments if s.id in selected_ids]

    si = io.StringIO()
    w = csv.writer(si)
    w.writerow([
        'Month', 'Total Sets', 'Total Books', '$/Set', 'Set Cost',
        'Shipping', 'TA Hrs Yr2', 'TA Hrs Yr1 Committed', 'TA Cost',
        'Extra Orders Yr1', 'Extra Orders Yr2', 'Extra Description',
        'Invoice #', 'Invoice Date', 'Status',
        'Sets Yr1', 'Cost Yr1', 'Ship Yr1', 'Total Yr1',
        'Sets Yr2', 'Cost Yr2', 'Ship Yr2', 'TA Cost Yr2', 'Total Yr2',
    ])
    for s in filtered:
        pps = s.price_per_set or 84.0
        w.writerow([
            s.month, s.total_sets or 0, s.total_books or 0,
            pps, (s.total_sets or 0) * pps, s.total_shipping or 0,
            s.ta_hrs_yr2 or 0, s.ta_hrs_yr1_committed or 0, s.ta_cost,
            s.extra_orders_yr1 or 0, s.extra_orders_yr2 or 0,
            s.extra_orders_desc or '',
            s.invoice_number or '', s.invoice_date or '',
            'Invoiced' if s.invoiced else ('Pending' if s.has_data else 'No Data'),
            s.sets_yr1, s.cost_yr1, s.shipping_yr1, s.total_yr1,
            s.sets_yr2, s.cost_yr2, s.shipping_yr2, s.ta_cost_yr2, s.total_yr2,
        ])

    resp = make_response(si.getvalue())
    resp.headers["Content-Disposition"] = "attachment; filename=clsd_report.csv"
    resp.headers["Content-Type"] = "text/csv"
    return resp


# ── Import & Spreadsheet Generation ──────────────────────────────

@app.route("/import")
def import_page():
    all_shipments = Shipment.query.all()
    all_shipments.sort(key=lambda s: month_sort_key(s.month))
    imported_param = request.args.get('imported', '')
    imported_ids = [int(x) for x in imported_param.split(',') if x.strip().isdigit()] if imported_param else None
    return render_template("import.html", shipments=all_shipments, imported_ids=imported_ids)


@app.route("/import/upload", methods=["POST"])
def import_upload():
    file = request.files.get('file')
    if not file or not file.filename.endswith('.xlsx'):
        flash("Please upload an .xlsx file.", "error")
        return redirect(url_for("import_page"))

    dfs = pd.read_excel(file, sheet_name=None, header=0)
    imported_months = []

    for sheet_name, df in dfs.items():
        month_name = normalize_month(sheet_name)

        # Columns by index: 0=teacher, 1=sets, 6=address, 7=city, 9=zip
        orig_teacher = df.columns[0]
        orig_sets    = df.columns[1]
        orig_address = df.columns[6] if len(df.columns) > 6 else None
        orig_city    = df.columns[7]
        orig_zip     = df.columns[9] if len(df.columns) > 9 else None

        # Keep only valid rows: city not NaN/empty, sets not NaN/zero
        mask = (
            df[orig_city].notna()
            & (df[orig_city].astype(str).str.strip() != '')
            & df[orig_sets].notna()
            & (df[orig_sets] > 0)
        )
        df = df[mask].copy()
        if df.empty:
            continue

        # Rename to clean names so itertuples works with getattr
        renames = {orig_teacher: 'teacher', orig_sets: 'sets', orig_city: 'city'}
        if orig_address:
            renames[orig_address] = 'address'
        if orig_zip:
            renames[orig_zip] = 'zip_code'
        df = df.rename(columns=renames)
        df['sets'] = df['sets'].astype(int)
        df['city'] = df['city'].astype(str).str.strip()
        df['teacher'] = df['teacher'].astype(str).str.strip()
        if 'address' in df.columns:
            df['address'] = df['address'].fillna('').astype(str).str.strip()
        else:
            df['address'] = ''
        if 'zip_code' in df.columns:
            df['zip_code'] = df['zip_code'].fillna('').astype(str).str.strip()
            # Normalize zip to 5 digits
            df['zip_code'] = df['zip_code'].apply(
                lambda z: z.split('.')[0].split('-')[0].zfill(5)[:5] if z else ''
            )
        else:
            df['zip_code'] = ''

        # ── Year 1 / Year 2 split ──
        total_sets = int(df['sets'].sum())
        yr2_target = total_sets // 2  # floor

        # Sort: sets descending first, city ascending as tiebreaker
        rows_sorted = sorted(
            df.itertuples(index=False),
            key=lambda r: (-r.sets, r.city.lower()),
        )

        # Accumulate intact rows into Year 2 until running total >= yr2_target
        yr2_rows = []
        yr1_rows = []
        running = 0
        filled = False
        for r in rows_sorted:
            if not filled:
                yr2_rows.append(r)
                running += r.sets
                if running >= yr2_target:
                    filled = True
            else:
                yr1_rows.append(r)

        # ── Group each list by city only ──
        def group_by_city(row_list):
            groups = {}
            for r in row_list:
                groups[r.city] = groups.get(r.city, 0) + r.sets
            return groups

        yr2_groups = group_by_city(yr2_rows)
        yr1_groups = group_by_city(yr1_rows)

        # Update or create Shipment
        shipment = Shipment.query.filter_by(month=month_name).first()
        if not shipment:
            shipment = Shipment(month=month_name, price_per_set=84.0)
            db.session.add(shipment)
        shipment.total_sets = total_sets
        shipment.total_books = total_sets * 32
        shipment.price_per_set = 84.0
        db.session.flush()

        # Replace city breakdowns (both years)
        ShipmentCityBreakdown.query.filter_by(shipment_id=shipment.id).delete()
        for city, sets in yr2_groups.items():
            db.session.add(ShipmentCityBreakdown(
                shipment_id=shipment.id, city=city, sets=sets, year=2,
            ))
        for city, sets in yr1_groups.items():
            db.session.add(ShipmentCityBreakdown(
                shipment_id=shipment.id, city=city, sets=sets, year=1,
            ))

        # Replace site-level rows (audit trail)
        ShipmentSiteRow.query.filter_by(shipment_id=shipment.id).delete()
        for r in yr2_rows:
            db.session.add(ShipmentSiteRow(
                shipment_id=shipment.id,
                teacher=r.teacher,
                city=r.city,
                sets=r.sets,
                year=2,
                address=getattr(r, 'address', ''),
                zip_code=getattr(r, 'zip_code', ''),
            ))
        for r in yr1_rows:
            db.session.add(ShipmentSiteRow(
                shipment_id=shipment.id,
                teacher=r.teacher,
                city=r.city,
                sets=r.sets,
                year=1,
                address=getattr(r, 'address', ''),
                zip_code=getattr(r, 'zip_code', ''),
            ))
        imported_months.append(month_name)

    db.session.commit()
    flash(f"Imported {len(imported_months)} month(s): {', '.join(imported_months)}", "success")
    imported_ids = [str(Shipment.query.filter_by(month=m).first().id) for m in imported_months]
    return redirect(url_for("import_page", imported=','.join(imported_ids)))


@app.route("/import/generate", methods=["POST"])
def generate_spreadsheet():
    month_ids = request.form.getlist("month_ids")
    if not month_ids:
        flash("No months selected.", "error")
        return redirect(url_for("import_page"))

    shipments = Shipment.query.filter(
        Shipment.id.in_([int(m) for m in month_ids])
    ).all()
    shipments.sort(key=lambda s: month_sort_key(s.month))
    months = [s.month for s in shipments]

    # Collect Year 2 city data across all selected months (no zip)
    all_cities = {}
    for s in shipments:
        for b in ShipmentCityBreakdown.query.filter_by(shipment_id=s.id, year=2).all():
            if b.city not in all_cities:
                all_cities[b.city] = {m: 0 for m in months}
            all_cities[b.city][s.month] = b.sets
    sorted_cities = sorted(all_cities.keys())

    # Pull Year 2 extra orders from DB for selected months
    extras = ExtraOrder.query.filter(
        ExtraOrder.shipment_id.in_([s.id for s in shipments]),
        ExtraOrder.year == 2,
    ).all()

    # ── Styles ──
    arial = Font(name='Arial')
    arial_bold = Font(name='Arial', bold=True)
    yellow = PatternFill(start_color='FFFF00', end_color='FFFF00', fill_type='solid')
    green = PatternFill(start_color='00B050', end_color='00B050', fill_type='solid')
    currency_fmt = '$#,##0.00'

    # ══════════════════════════════════════════
    #  Tab 1: City Breakdown (Year 2 only)
    # ══════════════════════════════════════════
    wb = Workbook()
    ws = wb.active
    ws.title = "City Breakdown"

    num_months = len(months)
    col_total_sets = 2 + num_months       # City + month cols
    col_unit_price = col_total_sets + 1
    col_total_cost = col_unit_price + 1

    # Header row
    headers = ['City'] + months + ['Total Sets', 'Unit Price', 'Total Cost']
    for c, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=c, value=h)
        cell.font = arial_bold
        cell.fill = yellow

    # ── Section: Monthly Book Sets ──
    light_blue = PatternFill(start_color='D6E4F0', end_color='D6E4F0', fill_type='solid')
    row = 2
    for col_i in range(1, col_total_cost + 1):
        cell = ws.cell(row=row, column=col_i)
        cell.fill = light_blue
    ws.cell(row=row, column=1, value='MONTHLY BOOK SETS').font = arial_bold
    row += 1

    sum_total_sets = 0
    sum_total_cost = 0.0

    for city in sorted_cities:
        month_data = all_cities[city]
        ts = sum(month_data.values())
        tc = ts * 84.0
        sum_total_sets += ts
        sum_total_cost += tc

        ws.cell(row=row, column=1, value=city).fill = yellow
        ws.cell(row=row, column=1).font = arial

        for i, m in enumerate(months):
            ws.cell(row=row, column=2 + i, value=month_data[m]).font = arial

        ws.cell(row=row, column=col_total_sets, value=ts).font = arial
        c = ws.cell(row=row, column=col_unit_price, value=84.0)
        c.font = arial
        c.number_format = currency_fmt
        c = ws.cell(row=row, column=col_total_cost, value=tc)
        c.font = arial
        c.number_format = currency_fmt
        row += 1

    # Book sets subtotal
    ws.cell(row=row, column=1, value='Book Sets Subtotal').font = arial_bold
    ws.cell(row=row, column=col_total_sets, value=sum_total_sets).font = arial_bold
    for i, m in enumerate(months):
        month_sum = sum(all_cities[city][m] for city in sorted_cities)
        ws.cell(row=row, column=2 + i, value=month_sum).font = arial_bold
    c = ws.cell(row=row, column=col_total_cost, value=sum_total_cost)
    c.font = arial_bold
    c.number_format = currency_fmt
    row += 1

    # ── Section: Extra Orders ── (shipping excluded, this sheet is for tax calc)
    extra_cost_total = 0.0
    if extras:
        row += 1  # blank row
        for col_i in range(1, col_total_cost + 1):
            cell = ws.cell(row=row, column=col_i)
            cell.fill = light_blue
        ws.cell(row=row, column=1, value='EXTRA ORDERS').font = arial_bold
        row += 1

        for eo in extras:
            eo_cost = (eo.quantity or 0) * (eo.unit_price or 0)
            extra_cost_total += eo_cost
            if eo.city:
                ws.cell(row=row, column=1, value=eo.city).font = arial
            ws.cell(row=row, column=col_total_sets, value=eo.description).font = arial
            c = ws.cell(row=row, column=col_total_cost, value=eo_cost)
            c.font = arial
            c.number_format = currency_fmt
            row += 1

        # Extra orders subtotal
        ws.cell(row=row, column=1, value='Extra Orders Subtotal').font = arial_bold
        c = ws.cell(row=row, column=col_total_cost, value=extra_cost_total)
        c.font = arial_bold
        c.number_format = currency_fmt
        row += 1

    # ── Grand Total ──
    row += 1  # blank row
    ws.cell(row=row, column=1, value='Grand Total').font = arial_bold
    c = ws.cell(row=row, column=col_total_cost, value=sum_total_cost + extra_cost_total)
    c.font = arial_bold
    c.number_format = currency_fmt

    # Column widths
    ws.column_dimensions['A'].width = 20
    for i in range(num_months):
        ws.column_dimensions[get_column_letter(2 + i)].width = 12
    ws.column_dimensions[get_column_letter(col_total_sets)].width = 12
    ws.column_dimensions[get_column_letter(col_unit_price)].width = 12
    ws.column_dimensions[get_column_letter(col_total_cost)].width = 14

    # ══════════════════════════════════════════
    #  Tax Calc tab — consolidated cost per city
    # ══════════════════════════════════════════
    city_totals = {}

    # Add book set costs per city
    for city in sorted_cities:
        ts = sum(all_cities[city].values())
        city_totals[city] = ts * 84.0

    # Add extra order costs per city (shipping excluded)
    for eo in extras:
        eo_cost = (eo.quantity or 0) * (eo.unit_price or 0)
        city_name = eo.city or 'Unassigned'
        city_totals[city_name] = city_totals.get(city_name, 0) + eo_cost

    ws_tax = wb.create_sheet("Tax Calc")
    # Move to second position (after City Breakdown)
    wb.move_sheet("Tax Calc", offset=-len(wb.sheetnames) + 2)

    tax_headers = ['City', 'Total Cost']
    for c, h in enumerate(tax_headers, 1):
        cell = ws_tax.cell(row=1, column=c, value=h)
        cell.font = arial_bold
        cell.fill = yellow

    trow = 2
    grand = 0.0
    for city in sorted(city_totals.keys()):
        amt = city_totals[city]
        grand += amt
        ws_tax.cell(row=trow, column=1, value=city).font = arial
        c = ws_tax.cell(row=trow, column=2, value=amt)
        c.font = arial
        c.number_format = currency_fmt
        trow += 1

    # Total row
    ws_tax.cell(row=trow, column=1, value='Total').font = arial_bold
    c = ws_tax.cell(row=trow, column=2, value=grand)
    c.font = arial_bold
    c.number_format = currency_fmt

    ws_tax.column_dimensions['A'].width = 20
    ws_tax.column_dimensions['B'].width = 16

    # ══════════════════════════════════════════
    #  Monthly Site Breakdown tabs (one per month)
    # ══════════════════════════════════════════
    all_site_rows = ShipmentSiteRow.query.filter(
        ShipmentSiteRow.shipment_id.in_([s.id for s in shipments])
    ).all()

    # Group by shipment_id
    site_by_sid = {}
    for sr in all_site_rows:
        site_by_sid.setdefault(sr.shipment_id, []).append(sr)

    audit_headers = ['Teacher Name', 'Building Name', 'City', 'Sets', 'Assigned Year']

    for s in shipments:
        rows_for_month = site_by_sid.get(s.id, [])
        if not rows_for_month:
            continue

        # Sort: year 2 (green) first, then year 1; within each year, sets descending
        rows_for_month.sort(key=lambda r: (r.year, -r.sets))

        ws2 = wb.create_sheet(s.month)

        for c, h in enumerate(audit_headers, 1):
            cell = ws2.cell(row=1, column=c, value=h)
            cell.font = arial_bold
            cell.fill = yellow

        arow = 2
        for sr in rows_for_month:
            ws2.cell(row=arow, column=1, value=sr.teacher).font = arial
            ws2.cell(row=arow, column=2, value='').font = arial
            ws2.cell(row=arow, column=3, value=sr.city).font = arial
            ws2.cell(row=arow, column=4, value=sr.sets).font = arial
            ws2.cell(row=arow, column=5, value=sr.year).font = arial

            if sr.year == 2:
                for col in range(1, 6):
                    ws2.cell(row=arow, column=col).fill = green
            arow += 1

        ws2.column_dimensions['A'].width = 25
        ws2.column_dimensions['B'].width = 20
        ws2.column_dimensions['C'].width = 20
        ws2.column_dimensions['D'].width = 10
        ws2.column_dimensions['E'].width = 14

    # Save and return
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)

    month_str = '_'.join(m.replace(' ', '_') for m in months)
    filename = f"CLSD_Tax_Report_{month_str}.xlsx"

    resp = make_response(buf.getvalue())
    resp.headers["Content-Disposition"] = f"attachment; filename={filename}"
    resp.headers["Content-Type"] = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    return resp


if __name__ == "__main__":
    with app.app_context():
        db.drop_all()
        db.create_all()

        db.session.add_all([
            Budget(category="Book Distribution", year=1, budget=283500),
            Budget(category="Technical Assistance", year=1, budget=13820.38),
            Budget(category="Book Distribution", year=2, budget=65621),
            Budget(category="Technical Assistance", year=2, budget=5000),
        ])

        # Columns: month, total_sets, total_books, total_shipping,
        #          ta_hrs_yr2, ta_hrs_yr1_committed, inv_num, inv_date, invoiced, pps
        rows = [
            # Oct 2025: 13 hrs Yr2 invoiced; 57 hrs committed to Yr1 (not yet invoiced)
            ("Oct 2025", 103, 3296,  607,  13, 57, "1028", "2026-01-28", True,  84.0),
            ("Nov 2025", 141, 4512,  944,   0,  0, "1028", "2026-01-28", True,  84.0),
            ("Dec 2025", 168, 5376, 1165,   0,  0, "1028", "2026-01-28", True,  84.0),
            ("Jan 2026", 175, 5600, 1178,   0,  0, None,   None,         False, 84.0),
            ("Feb 2026", 176, 5632, 1184,   0,  0, None,   None,         False, 84.0),
            # Mar 2026: 15 hrs Yr2 pending (not yet invoiced)
            ("Mar 2026", 176, 5632, 1187,  15,  0, None,   None,         False, 84.0),
            ("Apr 2026",   0,    0,    0,   0,  0, None,   None,         False, 84.0),
            ("May 2026",   0,    0,    0,   0,  0, None,   None,         False, 84.0),
            ("Jun 2026",   0,    0,    0,   0,  0, None,   None,         False, 84.0),
            ("Jul 2026",   0,    0,    0,   0,  0, None,   None,         False, 84.0),
            ("Aug 2026",   0,    0,    0,   0,  0, None,   None,         False, 84.0),
            ("Sep 2026",   0,    0,    0,   0,  0, None,   None,         False, 84.0),
        ]
        for r in rows:
            db.session.add(Shipment(
                month=r[0], total_sets=r[1], total_books=r[2],
                total_shipping=r[3], ta_hrs_yr2=r[4], ta_hrs_yr1_committed=r[5],
                invoice_number=r[6], invoice_date=r[7], invoiced=r[8],
                price_per_set=r[9]
            ))
        db.session.commit()

        # Seed extra orders
        oct = Shipment.query.filter_by(month='Oct 2025').first()
        mar = Shipment.query.filter_by(month='Mar 2026').first()
        db.session.add(ExtraOrder(
            shipment_id=oct.id,
            description='Welcome Packets + Schuyler Stands',
            quantity=1, unit_price=5084.40, total=5084.40,
            year=2, invoice_number='1028',
        ))
        db.session.add(ExtraOrder(
            shipment_id=mar.id, city='Schuyler',
            description='Schuyler Week of the Young Child Books',
            quantity=200, unit_price=2.75, shipping=20.0, total=570.0, year=2,
        ))
        db.session.add(ExtraOrder(
            shipment_id=mar.id, city='Crete',
            description='Crete Kinder Roundup Books',
            quantity=200, unit_price=2.75, shipping=20.0, total=570.0, year=2,
        ))
        db.session.add(ExtraOrder(
            shipment_id=mar.id, city='Schuyler',
            description='Rex Bakes a Cake',
            quantity=20, unit_price=2.75, shipping=0.0, total=55.0, year=2,
        ))
        db.session.add(ExtraOrder(
            shipment_id=mar.id, city='Schuyler',
            description='Schuyler Book Stands',
            quantity=9, unit_price=220.0, shipping=0.0, total=1980.0, year=2,
        ))
        db.session.add(ExtraOrder(
            shipment_id=mar.id, city='Walthill',
            description='Walthill Book Stand Books',
            quantity=2, unit_price=220.0, shipping=0.0, total=440.0, year=2,
        ))
        db.session.commit()

    app.run(debug=True, port=5001)
