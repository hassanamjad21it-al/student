from flask import Flask, request, jsonify, send_file
from flask_cors import CORS
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from datetime import datetime
import os
import json

app = Flask(__name__)
CORS(app)

DATA_FILE = "students.json"
EXCEL_FILE = "students_data.xlsx"

def load_students():
    if os.path.exists(DATA_FILE):
        with open(DATA_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    return []

def save_students(students):
    with open(DATA_FILE, "w", encoding="utf-8") as f:
        json.dump(students, f, ensure_ascii=False, indent=2)

def generate_excel(students):
    wb = Workbook()
    ws = wb.active
    ws.title = "بيانات الطلاب"

    header_font = Font(name="Arial", bold=True, color="FFFFFF", size=12)
    header_fill = PatternFill("solid", start_color="1A3C5E")
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin = Side(border_style="thin", color="CCCCCC")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    alt_fill = PatternFill("solid", start_color="EEF4FB")

    headers = ["#", "الاسم الكامل", "رقم الهاتف", "البريد الإلكتروني",
               "المرحلة الدراسية", "الكورس المطلوب", "تاريخ التسجيل"]
    col_widths = [5, 25, 16, 30, 18, 25, 20]

    ws.row_dimensions[1].height = 35
    for col, (header, width) in enumerate(zip(headers, col_widths), 1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = center
        cell.border = border
        ws.column_dimensions[get_column_letter(col)].width = width

    for i, student in enumerate(students, 2):
        ws.row_dimensions[i].height = 22
        row_fill = alt_fill if i % 2 == 0 else PatternFill("solid", start_color="FFFFFF")
        values = [
            i - 1,
            student.get("fullName", ""),
            student.get("phone", ""),
            student.get("email", ""),
            student.get("level", ""),
            student.get("course", ""),
            student.get("registeredAt", ""),
        ]
        for col, val in enumerate(values, 1):
            cell = ws.cell(row=i, column=col, value=val)
            cell.font = Font(name="Arial", size=11)
            cell.fill = row_fill
            cell.alignment = center
            cell.border = border

    summary_row = len(students) + 2
    ws.row_dimensions[summary_row].height = 28
    cell = ws.cell(row=summary_row, column=1, value=f"إجمالي الطلاب المسجلين: {len(students)}")
    cell.font = Font(name="Arial", bold=True, size=12, color="1A3C5E")
    cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.merge_cells(f"A{summary_row}:G{summary_row}")
    cell.fill = PatternFill("solid", start_color="D6E8F7")
    cell.border = border

    ws.sheet_view.rightToLeft = True
    wb.save(EXCEL_FILE)

@app.route("/register", methods=["POST"])
def register():
    data = request.get_json()
    required = ["fullName", "phone", "email", "level", "course"]
    for field in required:
        if not data.get(field):
            return jsonify({"error": f"الحقل مطلوب: {field}"}), 400

    students = load_students()

    if any(s["email"] == data["email"] for s in students):
        return jsonify({"error": "هذا البريد الإلكتروني مسجل مسبقاً"}), 409

    student = {
        "id": len(students) + 1,
        "fullName": data["fullName"],
        "phone": data["phone"],
        "email": data["email"],
        "level": data["level"],
        "course": data["course"],
        "registeredAt": datetime.now().strftime("%Y-%m-%d %H:%M"),
    }
    students.append(student)
    save_students(students)
    generate_excel(students)

    return jsonify({"message": "تم التسجيل بنجاح!", "student": student}), 201

@app.route("/students", methods=["GET"])
def get_students():
    students = load_students()
    return jsonify({"count": len(students), "students": students})

@app.route("/download", methods=["GET"])
def download():
    students = load_students()
    if not students:
        return jsonify({"error": "لا يوجد طلاب مسجلون بعد"}), 404
    generate_excel(students)
    return send_file(
        EXCEL_FILE,
        as_attachment=True,
        download_name=f"طلاب_المعهد_{datetime.now().strftime('%Y%m%d')}.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

@app.route("/stats", methods=["GET"])
def stats():
    students = load_students()
    courses = {}
    levels = {}
    for s in students:
        c = s.get("course", "غير محدد")
        l = s.get("level", "غير محدد")
        courses[c] = courses.get(c, 0) + 1
        levels[l] = levels.get(l, 0) + 1
    return jsonify({"total": len(students), "byCourse": courses, "byLevel": levels})

if __name__ == "__main__":
    app.run(debug=True, port=5000)