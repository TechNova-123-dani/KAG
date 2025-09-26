from flask import Flask, render_template, request, redirect, send_file, abort, url_for
from flask_sqlalchemy import SQLAlchemy
from datetime import datetime
import io
from reportlab.pdfgen import canvas
import pandas as pd
from openpyxl import Workbook
import csv

app = Flask(__name__)
app.config['SQLALCHEMY_DATABASE_URI'] = 'sqlite:///ledger.db'
db = SQLAlchemy(app)

class Ledger(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    date_of_issue = db.Column(db.String(20))
    item_name = db.Column(db.String(50))
    item_description = db.Column(db.String(200))
    quantity_bought = db.Column(db.Integer)
    quantity_issued = db.Column(db.Integer)
    balance = db.Column(db.Integer)
    amount = db.Column(db.Float)
    voucher_no = db.Column(db.String(50))
    purpose = db.Column(db.String(100))
    sign_of_issuer = db.Column(db.String(50))
    sign_of_receiver = db.Column(db.String(50))
    remarks = db.Column(db.String(300))

class AuditLog(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    timestamp = db.Column(db.String(30))
    record_id = db.Column(db.Integer, nullable=True)
    action = db.Column(db.String(20))
    details = db.Column(db.String(500))
    user = db.Column(db.String(50), default="System Admin")

def month_year_from_date(s):
    try:
        dt = datetime.strptime(s, "%Y-%m-%d")
        return dt.strftime("%B %Y")
    except Exception:
        return "Unknown"

def log_action(record_id, action, details):
    a = AuditLog(timestamp=datetime.utcnow().strftime("%Y-%m-%d %H:%M:%S UTC"),
                 record_id=record_id, action=action, details=details, user="System Admin")
    db.session.add(a)
    db.session.commit()

@app.route('/')
def index():
    records = Ledger.query.order_by(Ledger.date_of_issue).all()
    grouped = {}
    for r in records:
        key = month_year_from_date(r.date_of_issue or "")
        grouped.setdefault(key, []).append(r)
    def sort_key(k):
        if k == "Unknown":
            return datetime.max
        return datetime.strptime(k, "%B %Y")
    grouped_sorted = dict(sorted(grouped.items(), key=lambda kv: sort_key(kv[0])))
    return render_template('index.html', grouped_records=grouped_sorted)

@app.route('/add', methods=['GET', 'POST'])
def add_entry():
    if request.method == 'POST':
        qb = int(request.form.get('quantity_bought') or 0)
        qi = int(request.form.get('quantity_issued') or 0)
        balance = qb - qi
        amount = float(request.form.get('amount') or 0)
        entry = Ledger(
            date_of_issue=request.form.get('date_of_issue') or "",
            item_name=request.form.get('item_name') or "",
            item_description=request.form.get('item_description') or "",
            quantity_bought=qb,
            quantity_issued=qi,
            balance=balance,
            amount=amount,
            voucher_no=request.form.get('voucher_no') or "",
            purpose=request.form.get('purpose') or "",
            sign_of_issuer=request.form.get('sign_of_issuer') or "",
            sign_of_receiver=request.form.get('sign_of_receiver') or "",
            remarks=request.form.get('remarks') or ""
        )
        db.session.add(entry)
        db.session.commit()
        log_action(entry.id, "create", f"Created record {entry.id}")
        return redirect('/')
    return render_template('add_entry.html')

@app.route('/edit/<int:record_id>', methods=['GET', 'POST'])
def edit_entry(record_id):
    record = Ledger.query.get_or_404(record_id)
    if request.method == 'POST':
        before = {k: getattr(record, k) for k in record.__table__.columns.keys()}
        record.date_of_issue = request.form.get('date_of_issue') or ""
        record.item_name = request.form.get('item_name') or ""
        record.item_description = request.form.get('item_description') or ""
        record.quantity_bought = int(request.form.get('quantity_bought') or 0)
        record.quantity_issued = int(request.form.get('quantity_issued') or 0)
        record.balance = record.quantity_bought - record.quantity_issued
        record.amount = float(request.form.get('amount') or 0)
        record.voucher_no = request.form.get('voucher_no') or ""
        record.purpose = request.form.get('purpose') or ""
        record.sign_of_issuer = request.form.get('sign_of_issuer') or ""
        record.sign_of_receiver = request.form.get('sign_of_receiver') or ""
        record.remarks = request.form.get('remarks') or ""
        db.session.commit()
        after = {k: getattr(record, k) for k in record.__table__.columns.keys()}
        details = f"Before: {before} | After: {after}"
        log_action(record.id, "edit", details)
        return redirect('/')
    return render_template('edit_entry.html', r=record)

@app.route('/delete/<int:record_id>', methods=['POST'])
def delete_entry(record_id):
    record = Ledger.query.get_or_404(record_id)
    db.session.delete(record)
    db.session.commit()
    log_action(record_id, "delete", f"Deleted record {record_id}")
    return redirect('/')

@app.route('/print/<int:record_id>')
def print_record(record_id):
    record = Ledger.query.get_or_404(record_id)
    buffer = io.BytesIO()
    p = canvas.Canvas(buffer, pagesize=(595, 842))
    p.setFont("Helvetica-Bold", 16)
    p.drawCentredString(297, 800, "Consumable Stores Ledger - Record")
    p.setFont("Helvetica", 11)
    p.drawString(50, 770, f"Record ID: {record.id}")
    p.drawString(350, 770, f"Date: {record.date_of_issue}")
    y = 740
    lines = [
        ("Item Name", record.item_name),
        ("Description", record.item_description),
        ("Quantity Bought", str(record.quantity_bought)),
        ("Quantity Issued", str(record.quantity_issued)),
        ("Balance", str(record.balance)),
        ("Amount (KES)", f"{record.amount:.2f}"),
        ("Voucher No", record.voucher_no),
        ("Purpose", record.purpose),
        ("Issuer", record.sign_of_issuer),
        ("Receiver", record.sign_of_receiver),
        ("Remarks", record.remarks),
    ]
    for label, val in lines:
        p.setFont("Helvetica-Bold", 10)
        p.drawString(50, y, f"{label}:")
        p.setFont("Helvetica", 10)
        p.drawString(170, y, val or "-")
        y -= 22
        if y < 60:
            p.showPage()
            y = 800
    p.showPage()
    p.save()
    buffer.seek(0)
    filename = f"ledger_record_{record.id}.pdf"
    return send_file(buffer, as_attachment=True, download_name=filename, mimetype='application/pdf')

@app.route('/export/month/<month_year>/pdf')
def export_month_pdf(month_year):
    # month_year in format "January 2025"
    records = Ledger.query.all()
    selected = [r for r in records if month_year_from_date(r.date_of_issue) == month_year]
    buffer = io.BytesIO()
    p = canvas.Canvas(buffer, pagesize=(595, 842))
    p.setFont("Helvetica-Bold", 14)
    p.drawCentredString(297, 800, f"{month_year} Report - Consumable Stores Ledger")
    y = 770
    for r in selected:
        p.setFont("Helvetica-Bold", 11)
        p.drawString(50, y, f"ID {r.id} - Date: {r.date_of_issue} - Item: {r.item_name} - Qty Bought: {r.quantity_bought} - Issued: {r.quantity_issued} - Balance: {r.balance} - Amount: {r.amount:.2f}")
        y -= 18
        if y < 100:
            p.showPage()
            y = 800
    p.showPage()
    p.save()
    buffer.seek(0)
    filename = f"{month_year.replace(' ', '_')}_report.pdf"
    log_action(None, "export_month_pdf", f"Exported {month_year} PDF with {len(selected)} records")
    return send_file(buffer, as_attachment=True, download_name=filename, mimetype='application/pdf')

@app.route('/export/month/<month_year>/excel')
def export_month_excel(month_year):
    records = Ledger.query.all()
    selected = [r for r in records if month_year_from_date(r.date_of_issue) == month_year]
    # create DataFrame
    rows = []
    for r in selected:
        rows.append({
            "ID": r.id,
            "Date": r.date_of_issue,
            "Item": r.item_name,
            "Description": r.item_description,
            "Bought": r.quantity_bought,
            "Issued": r.quantity_issued,
            "Balance": r.balance,
            "Amount": r.amount,
            "Voucher": r.voucher_no,
            "Purpose": r.purpose,
            "Issuer": r.sign_of_issuer,
            "Receiver": r.sign_of_receiver,
            "Remarks": r.remarks,
        })
    df = pd.DataFrame(rows)
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine='openpyxl') as writer:
        df.to_excel(writer, index=False, sheet_name=month_year[:31])
    buffer.seek(0)
    filename = f"{month_year.replace(' ', '_')}_report.xlsx"
    log_action(None, "export_month_excel", f"Exported {month_year} Excel with {len(selected)} records")
    return send_file(buffer, as_attachment=True, download_name=filename, mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

@app.route('/audit')
def audit():
    logs = AuditLog.query.order_by(AuditLog.timestamp.desc()).all()
    return render_template('audit.html', logs=logs)

@app.route('/audit/export/pdf')
def export_audit_pdf():
    logs = AuditLog.query.order_by(AuditLog.timestamp.desc()).all()
    buffer = io.BytesIO()
    p = canvas.Canvas(buffer, pagesize=(595, 842))
    p.setFont("Helvetica-Bold", 14)
    p.drawCentredString(297, 800, "Audit Logs - Consumable Stores Ledger")
    y = 770
    for l in logs:
        p.setFont("Helvetica", 10)
        p.drawString(50, y, f"{l.timestamp} | ID:{l.record_id} | {l.action} | {l.user} | {l.details[:80]}")
        y -= 16
        if y < 100:
            p.showPage()
            y = 800
    p.showPage()
    p.save()
    buffer.seek(0)
    log_action(None, "export_audit_pdf", f"Exported audit logs PDF ({len(logs)} entries)")
    return send_file(buffer, as_attachment=True, download_name="audit_logs.pdf", mimetype='application/pdf')

@app.route('/audit/export/excel')
def export_audit_excel():
    logs = AuditLog.query.order_by(AuditLog.timestamp.desc()).all()
    rows = []
    for l in logs:
        rows.append({
            "Timestamp": l.timestamp,
            "Record ID": l.record_id,
            "Action": l.action,
            "User": l.user,
            "Details": l.details
        })
    df = pd.DataFrame(rows)
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine='openpyxl') as writer:
        df.to_excel(writer, index=False, sheet_name="AuditLogs")
    buffer.seek(0)
    log_action(None, "export_audit_excel", f"Exported audit logs Excel ({len(logs)} entries)")
    return send_file(buffer, as_attachment=True, download_name="audit_logs.xlsx", mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

if __name__ == "__main__":
    with app.app_context():
        db.create_all()
    app.run(debug=True)
