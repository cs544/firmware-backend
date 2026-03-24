from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, Image, PageBreak
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.units import inch
from flask import Flask, request, jsonify, send_file, make_response
from flask_cors import CORS
from flask_sqlalchemy import SQLAlchemy
from datetime import datetime
import io
import os
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment

app = Flask(__name__)
CORS(app, resources={r"/*": {"origins": "*"}}, supports_credentials=True)

CORS(app)

app.config['SQLALCHEMY_DATABASE_URI'] = 'sqlite:///modules.db'
app.config['SQLALCHEMY_TRACK_MODIFICATIONS'] = False

db = SQLAlchemy(app)

# ============================
# DATABASE MODEL
# ============================
class Module(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    module_type = db.Column(db.String(100))
    phase = db.Column(db.String(50))
    duty = db.Column(db.String(50))
    other_features = db.Column(db.String(200))
    module_article_number = db.Column(db.String(100))
    description = db.Column(db.String(200))
    firmware_article_number = db.Column(db.String(100))
    firmware_version = db.Column(db.String(100))
    approval_status = db.Column(db.String(100))
    approval_wd = db.Column(db.String(100))
    ecn_released = db.Column(db.String(10))
    ecn_no = db.Column(db.String(100))
    ecn_date = db.Column(db.String(100))
    errata_sheet_no = db.Column(db.String(100))
    released_by = db.Column(db.String(100))
    created_at = db.Column(db.DateTime, default=datetime.utcnow)

    def to_dict(self):
        return {
            "id": self.id,
            "moduleType": self.module_type,
            "phase": self.phase,
            "duty": self.duty,
            "otherFeatures": self.other_features,
            "moduleArticleNumber": self.module_article_number,
            "description": self.description,
            "firmwareArticleNumber": self.firmware_article_number,
            "firmwareVersion": self.firmware_version,
            "approvalStatus": self.approval_status,
            "approvalWD": self.approval_wd,
            "ecnReleased": self.ecn_released,
            "ecnNo": self.ecn_no,
            "ecnDate": self.ecn_date,
            "errataSheetNo": self.errata_sheet_no,
            "releasedBy": self.released_by,
            "createdAt": self.created_at.strftime("%Y-%m-%d")
        }

# ============================
# ROUTES
# ============================

@app.route("/modules", methods=["POST", "OPTIONS"])
def create_module():

    if request.method == "OPTIONS":
        return jsonify({"message": "OK"}), 200

    data = request.get_json()

    module = Module(
        module_type=data.get("moduleType"),
        phase=data.get("phase"),
        duty=data.get("duty"),
        other_features=data.get("otherFeatures"),
        module_article_number=data.get("moduleArticleNumber"),
        description=data.get("description"),
        firmware_article_number=data.get("firmwareArticleNumber"),
        firmware_version=data.get("firmwareVersion"),
        approval_status=data.get("approvalStatus"),
        approval_wd=data.get("approvalWD"),
        ecn_released=data.get("ecnReleased"),
        ecn_no=data.get("ecnNo"),
        ecn_date=data.get("ecnDate"),
        errata_sheet_no=data.get("errataSheetNo"),
        released_by=data.get("releasedBy"),
    )

    db.session.add(module)
    db.session.commit()

    return jsonify({"message": "Module created successfully"}), 201

@app.route("/modules/<int:id>", methods=["GET"])
def get_module_by_id(id):
    module = Module.query.get(id)
    if not module:
        return jsonify({"error": "Module not found"}), 404
    return jsonify(module.to_dict())

@app.route("/modules", methods=["GET"])
def get_modules():
    modules = Module.query.order_by(Module.id.desc()).all()
    return jsonify([m.to_dict() for m in modules])

@app.route("/modules/<int:id>", methods=["PUT"])
def update_module(id):
    module = Module.query.get(id)
    if not module:
        return jsonify({"error": "Module not found"}), 404
    data = request.json
    module.module_type = data.get("moduleType")
    module.phase = data.get("phase")
    module.duty = data.get("duty")
    module.other_features = data.get("otherFeatures")
    module.module_article_number = data.get("moduleArticleNumber")
    module.description = data.get("description")
    module.firmware_article_number = data.get("firmwareArticleNumber")
    module.firmware_version = data.get("firmwareVersion")
    module.approval_status = data.get("approvalStatus")
    module.approval_wd = data.get("approvalWD")
    module.ecn_released = data.get("ecnReleased")
    module.ecn_no = data.get("ecnNo")
    module.ecn_date = data.get("ecnDate")
    module.errata_sheet_no = data.get("errataSheetNo")
    module.released_by = data.get("releasedBy")
    db.session.commit()
    return jsonify({"message": "Module updated successfully"})

# ===========EXCEL===========


@app.route("/export/excel", methods=["GET"])
def export_excel():
    modules = Module.query.all()

    data = []
    for m in modules:
        data.append({
            "ID": m.id,
            "Module Type": m.module_type,
            "Phase": m.phase,
            "Duty": m.duty,
            "Other Features": m.other_features,
            "Module Article Number": m.module_article_number,
            "Description": m.description,
            "Firmware Article Number": m.firmware_article_number,
            "Firmware Version": m.firmware_version,
            "Approval Status": m.approval_status,
            "Approval WD": m.approval_wd,
            "ECN Released": m.ecn_released,
            "ECN No": m.ecn_no,
            "ECN Date": m.ecn_date,
            "Errata Sheet No": m.errata_sheet_no,
            "Released By": m.released_by,
            "Created At": m.created_at.strftime("%Y-%m-%d")
        })

    df = pd.DataFrame(data)
    df = df[[
    "ID",
    "Module Type",
    "Phase",
    "Duty",
    "Other Features",
    "Module Article Number",
    "Description",
    "Firmware Article Number",
    "Firmware Version",
    "Approval Status",
    "Approval WD",
    "ECN Released",
    "ECN No",
    "ECN Date",
    "Errata Sheet No",
    "Released By",
    "Created At"
]]

    file_path = "modules.xlsx"

    # 👇 Write starting from row 3 (index=2)
    df.to_excel(file_path, index=False, startrow=2)

    # 👇 Load workbook for styling
    wb = load_workbook(file_path)
    ws = wb.active

    # =========================
    # ✅ HEADER STYLE (ROW 3)
    # =========================
    for cell in ws[3]:
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center")

    # =========================
    # ✅ AUTO COLUMN WIDTH
    # =========================
    for column in ws.columns:
        max_length = 0
        col_letter = column[0].column_letter

        for cell in column:
            try:
                if cell.value:
                    max_length = max(max_length, len(str(cell.value)))
            except:
                pass

        ws.column_dimensions[col_letter].width = max_length + 4

    # =========================
    # ✅ CENTER ALIGN DATA
    # =========================
    for row in ws.iter_rows(min_row=4):
        for cell in row:
            cell.alignment = Alignment(horizontal="center", vertical="center")

    wb.save(file_path)

    return send_file(file_path, as_attachment=True)

@app.route("/modules/<int:id>", methods=["DELETE"])
def delete_module(id):
    module = Module.query.get(id)
    if not module:
        return jsonify({"error": "Module not found"}), 404
    db.session.delete(module)
    db.session.commit()
    return jsonify({"message": "Module deleted successfully"})

# ============================
# ERRATA MODEL
# ============================
class Errata(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    sheet_no = db.Column(db.String(100))
    short_description = db.Column(db.Text, nullable=True)
    fault_description = db.Column(db.Text, nullable=True)
    cause_of_fault = db.Column(db.Text, nullable=True)
    scope_limitation = db.Column(db.Text, nullable=True)
    corrective_action = db.Column(db.Text, nullable=True)
    immediate_action = db.Column(db.Text, nullable=True)
    long_term_action = db.Column(db.Text, nullable=True)
    time_schedule = db.Column(db.Text, nullable=True)
    issue_rows = db.Column(db.JSON, nullable=True)
    signature_rows = db.Column(db.JSON, nullable=True)
    created_at = db.Column(db.DateTime, default=datetime.utcnow)

@app.route("/errata", methods=["GET"])
def get_errata():
    errata_rows = Errata.query.order_by(Errata.id.desc()).all()
    return jsonify([{
        "id": e.id, "sheetNo": e.sheet_no, "shortDescription": e.short_description,
        "faultDescription": e.fault_description, "causeOfFault": e.cause_of_fault,
        "scopeLimitation": e.scope_limitation, "correctiveAction": e.corrective_action,
        "immediateAction": e.immediate_action, "longTermAction": e.long_term_action,
        "timeSchedule": e.time_schedule, "issueRows": e.issue_rows,
        "signatureRows": e.signature_rows, "createdAt": e.created_at.strftime('%Y-%m-%d %H:%M:%S')
    } for e in errata_rows])

@app.route("/errata", methods=["POST"])
def save_errata():
    if request.method == "OPTIONS":
        return jsonify({"message": "OK"}), 204
    try:
        data = request.get_json(force=True, silent=True)
        if not data:
            return jsonify({"error": "Invalid JSON payload"}), 400
        
        # ✅ Exact field mapping to database
        errata = Errata(
            sheet_no=data.get("sheetNo"),
            short_description=data.get("shortDescription"),
            fault_description=data.get("faultDescription"),
            cause_of_fault=data.get("causeOfFault"),
            scope_limitation=data.get("scopeLimitation"),
            corrective_action=data.get("correctiveAction"),
            immediate_action=data.get("immediateAction"),
            long_term_action=data.get("longTermAction"),
            time_schedule=data.get("timeSchedule"),
        )
        db.session.add(errata)
        db.session.commit()
        return jsonify({"message": "Errata saved successfully", "id": errata.id}), 201
    except Exception as e:
        db.session.rollback()
        return jsonify({"error": str(e)}), 500

@app.route("/errata/<string:sheet_no>", methods=["PUT"])
def update_errata(sheet_no):
    try:
        data = request.get_json(force=True, silent=True)
        if not data:
            return jsonify({"error": "Invalid JSON payload"}), 400

        errata = Errata.query.filter_by(sheet_no=sheet_no).first()
        if not errata:
            return jsonify({"error": "Errata record not found"}), 404

        if data.get("issueRows"):
            errata.issue_rows = data.get("issueRows")
        if data.get("signatureRows"):
            errata.signature_rows = data.get("signatureRows")

        db.session.commit()
        return jsonify({"message": "Page 3 data updated successfully"}), 200
    except Exception as e:
        db.session.rollback()
        return jsonify({"error": str(e)}), 500

# ============================
# PDF GENERATION
# ============================
@app.route("/errata/pdf", methods=["POST", "GET"])
def generate_errata_pdf():
    try:
        data = {}
        sheet_no = None
        errata_record = None

        if request.method == "GET":
            sheet_no = request.args.get("sheet_no")
            if not sheet_no:
                return jsonify({"error": "sheet_no parameter required"}), 400
        else:
            json_data = request.get_json(force=True, silent=True)
            if not json_data:
                return jsonify({"error": "No data provided"}), 400
            sheet_no = json_data.get("sheetNo")
            data = json_data

        # ✅ Exact field retrieval from database
        if sheet_no:
            errata_record = Errata.query.filter_by(sheet_no=sheet_no).first()
            if errata_record:
                data = {
                    "sheetNo": errata_record.sheet_no,
                    "shortDescription": errata_record.short_description,
                    "faultDescription": errata_record.fault_description,
                    "causeOfFault": errata_record.cause_of_fault,
                    "scopeLimitation": errata_record.scope_limitation,
                    "correctiveAction": errata_record.corrective_action,
                    "immediateAction": errata_record.immediate_action,
                    "longTermAction": errata_record.long_term_action,
                    "timeSchedule": errata_record.time_schedule,
                    "issueRows": errata_record.issue_rows,
                    "signatureRows": errata_record.signature_rows
                }
            else:
                return jsonify({"error": "Errata record not found"}), 404

        if not data.get("sheetNo"):
            data["sheetNo"] = sheet_no

        sheet_no = data.get("sheetNo", "Unknown")
        buffer = io.BytesIO()

        doc = SimpleDocTemplate(buffer, pagesize=A4, margins=20)
        styles = getSampleStyleSheet()
        elements = []

        logo = None
        try:
            if os.path.exists("static/logo.png"):
                logo = Image("static/logo.png", width=120, height=40)
        except Exception:
            pass

        header_style = ParagraphStyle(name='header_center', fontSize=12, alignment=1)
        header_data = [
            Paragraph("AUMA India Pvt Ltd<br/> (CIN No:U74999KA1983PTC00541)<br/> Regd. Office: Plot No. 38-A & 39-B, <br/> Phase II Peenya Industrial Area, <br/>Bangalore<br/>Ph: 080-3041 2222", styles["Normal"]),
            Paragraph("<b>ERROR DESCRIPTION ERRATA SHEET</b>", header_style)
        ]
        col_widths = [170, 350]
        
        if logo:
            header_data.append(logo)
            col_widths = [170, 200, 150]

        header = Table([header_data], colWidths=col_widths)
        header.setStyle(TableStyle([("GRID", (0, 0), (-1, -1), 1.5, colors.black), ("ALIGN", (1, 0), (1, 0), "CENTER"), ("VALIGN", (1, 0), (1, 0), "MIDDLE")]))

        def section(title, value):
            content_style = ParagraphStyle(
                name='content',
                fontSize=10,
                leading=12,
                alignment=0,
                wordWrap='CJK'
            )
            # ✅ Show actual data or empty string (not "No data entered")
            display_value = value or ""
            return Table([
                [Paragraph(f"<b>{title}</b>", styles["Normal"])],
                [Paragraph(display_value, content_style)]
            ], colWidths=[520], rowHeights=[25, 80], style=[("GRID",(0,0),(-1,-1),1,colors.black), ("ALIGN",(0,0),(-1,-1),"LEFT"), ("VALIGN",(0,0),(-1,-1),"TOP")])

        # ================= PAGE 1 =================
        elements.append(header)
        title_style = ParagraphStyle(name='title', fontSize=14, textColor=colors.black, alignment=1)
        elements.append(Table([[Paragraph("<b>Title / Problem / Issue</b>", title_style)]], colWidths=[520], style=[("GRID",(0,0),(-1,-1),1.5,colors.black), ("ALIGN",(0,0),(-1,-1),"CENTER"), ("VALIGN",(0,0),(-1,-1),"MIDDLE")]))
        elements.append(Table([[f"Document No : {sheet_no}", "Page 1 of 3"]], colWidths=[260,260], style=[("GRID",(0,0),(-1,-1),1.5,colors.black)]))
        
        elements.append(section("Short description", data.get("shortDescription")))
        elements.append(section("1. Fault description", data.get("faultDescription")))
        elements.append(section("2. Cause of fault", data.get("causeOfFault")))
        elements.append(section("3. Scope / limitation", data.get("scopeLimitation")))
        elements.append(section("4. Troubleshooting measures / Corrective actions", data.get("correctiveAction")))

        # ================= PAGE 2 =================
        elements.append(PageBreak())
        elements.append(header)
        elements.append(Table([[Paragraph("<b>Title / Problem / Issue</b>", title_style)]], colWidths=[520], style=[("GRID",(0,0),(-1,-1),1.5,colors.black), ("ALIGN",(0,0),(-1,-1),"CENTER"), ("VALIGN",(0,0),(-1,-1),"MIDDLE")]))
        elements.append(Table([[f"Document No : {sheet_no}", "Page 2 of 3"]], colWidths=[260,260], style=[("GRID",(0,0),(-1,-1),1.5,colors.black)]))
        
        elements.append(section("5. Immediate corrective action", data.get("immediateAction")))
        elements.append(section("6. Long-term corrective measures", data.get("longTermAction")))
        elements.append(section("7. Time Schedule", data.get("timeSchedule")))

        # ================= PAGE 3 =================
        elements.append(PageBreak())
        elements.append(header)

        elements.append(Table(
            [["Title / Problem / Issue"]],
            colWidths=[520],
            style=[("GRID",(0,0),(-1,-1),1.5,colors.black)]
        ))

        elements.append(Table(
            [[f"Document No : {sheet_no}", "Page 3 of 3"]],
            colWidths=[260,260],
            style=[("GRID",(0,0),(-1,-1),1.5,colors.black)]
        ))

        issue_data = [["Issue", "Name", "Date", "Changed Points"]]
        saved_issue_rows = data.get("issueRows", [])
        for row in saved_issue_rows:
            issue_data.append([row.get("issue", ""), row.get("name", ""), row.get("date", ""), row.get("changedPoints", "")])
        while len(issue_data) < 4:
            issue_data.append(["", "", "", ""])

        issue_table = Table(issue_data, colWidths=[130,130,130,130])
        issue_table.setStyle(TableStyle([("GRID",(0,0),(-1,-1),1,colors.black)]))
        elements.append(issue_table)

        saved_signature_rows = data.get("signatureRows", {})
        sign_data = [
            ["Stage", "Department", "Name", "Date"],
            ["Created", "R&D", saved_signature_rows.get("created", {}).get("name", ""), saved_signature_rows.get("created", {}).get("date", "")],
            ["Reviewed", "R&D", saved_signature_rows.get("reviewed", {}).get("name", ""), saved_signature_rows.get("reviewed", {}).get("date", "")],
            ["Checked", "QM", saved_signature_rows.get("checked", {}).get("name", ""), saved_signature_rows.get("checked", {}).get("date", "")],
            ["Released", "R&D", saved_signature_rows.get("released", {}).get("name", ""), saved_signature_rows.get("released", {}).get("date", "")],
        ]

        sign_table = Table(sign_data, colWidths=[130,130,130,130])
        sign_table.setStyle(TableStyle([("GRID",(0,0),(-1,-1),1,colors.black)]))

        elements.append(Spacer(1,20))
        elements.append(sign_table)

        doc.build(elements)
        buffer.seek(0)

        return send_file(buffer, as_attachment=True, download_name=f"Errata_{sheet_no}.pdf", mimetype="application/pdf")

    except Exception as e:
        print(f"PDF ERROR: {e}")
        return jsonify({"error": str(e)}), 500

# ============================
# GENERAL PDF
# ============================
@app.route("/export/pdf", methods=["GET"])
def export_pdf():
    try:
        buffer = io.BytesIO()
        doc = SimpleDocTemplate(buffer, pagesize=landscape(A4), margins=20)
        elements = []
        styles = getSampleStyleSheet()
        elements.append(Paragraph("<b>Module Entry System</b>", styles["Title"]))
        elements.append(Spacer(1, 0.3 * inch))
        
        modules = Module.query.all()
        small_style = ParagraphStyle(name='small', fontSize=7, leading=9)
        header_style = ParagraphStyle(name='header', fontSize=8, textColor=colors.white, leading=10)

        headers = ["ID", "Module<br/>Type", "Phase", "Duty", "Other<br/>Features", "Module<br/>Article<br/>Number", "Description", "Firmware<br/>Article<br/>Number", "Firmware<br/>Version", "Approval<br/>Status", "Approval<br/>WD", "ECN<br/>No", "ECN<br/>Date", "Errata<br/>Sheet", "Released<br/>By", "Created<br/>At"]
        data = [[Paragraph(h, header_style) for h in headers]]

        for m in modules:
            row = [m.id, m.module_type, m.phase, m.duty, m.other_features, m.module_article_number, m.description, m.firmware_article_number, m.firmware_version, m.approval_status, m.approval_wd, m.ecn_no, m.ecn_date, m.errata_sheet_no, m.released_by, m.created_at.strftime("%Y-%m-%d")]
            data.append([Paragraph(str(cell), small_style) for cell in row])

        page_width = landscape(A4)[0] - 40
        col_width = page_width / len(headers)
        table = Table(data, colWidths=[col_width]*len(headers), repeatRows=1)
        table.setStyle(TableStyle([
            ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor("#1e2a38")),
            ('GRID', (0, 0), (-1, -1), 0.25, colors.grey),
            ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
            ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
            ('ROWBACKGROUNDS', (0, 1), (-1, -1), [colors.whitesmoke, colors.lightgrey]),
            ('LEFTPADDING', (0, 0), (-1, -1), 4),
            ('RIGHTPADDING', (0, 0), (-1, -1), 4),
        ]))
        elements.append(table)
        doc.build(elements)
        buffer.seek(0)
        return send_file(buffer, as_attachment=False, mimetype="application/pdf")
    except Exception as e:
        print("PDF ERROR:", e)
        return jsonify({"error": str(e)}), 500

if __name__ == "__main__":
    with app.app_context():
        db.create_all()
    
import os

if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port)