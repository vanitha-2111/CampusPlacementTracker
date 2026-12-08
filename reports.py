
import os
import sqlite3
from io import BytesIO
from datetime import datetime
from xml.sax.saxutils import escape

from flask import (
    Blueprint, render_template_string, session,
    redirect, url_for, send_file, flash
)

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

from reportlab.lib import colors
from reportlab.lib.pagesizes import landscape, A4
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
)


reports_bp = Blueprint("reports", __name__)

DATABASE = os.path.join(os.path.dirname(__file__), "placement.db")


def get_student_reports(email):
    """Fetch only the logged-in student's records."""

    connection = sqlite3.connect(DATABASE)
    connection.row_factory = sqlite3.Row
    cursor = connection.cursor()

    cursor.execute("""
        SELECT problem_name, platform, difficulty, practice_date
        FROM coding_practice
        WHERE student_email = ?
        ORDER BY id DESC
    """, (email,))
    coding_records = [dict(row) for row in cursor.fetchall()]

    cursor.execute("""
        SELECT topic, attempted, correct, accuracy, practice_date
        FROM aptitude_practice
        WHERE student_email = ?
        ORDER BY id DESC
    """, (email,))
    aptitude_records = [dict(row) for row in cursor.fetchall()]

    cursor.execute("""
        SELECT company, job_role, application_date, status
        FROM job_applications
        WHERE student_email = ?
        ORDER BY id DESC
    """, (email,))
    job_records = [dict(row) for row in cursor.fetchall()]

    cursor.execute("""
        SELECT name
        FROM students
        WHERE email = ?
    """, (email,))
    student = cursor.fetchone()

    connection.close()

    student_name = student["name"] if student else "Student"

    return student_name, coding_records, aptitude_records, job_records


def login_required():
    return "email" in session


@reports_bp.route("/reports")
def report_home():
    if not login_required():
        return redirect(url_for("login"))

    email = session["email"]
    name, coding, aptitude, jobs = get_student_reports(email)

    return render_template_string("""
    <!DOCTYPE html>
    <html>
    <head>
        <title>Placement Reports</title>
        <meta name="viewport" content="width=device-width, initial-scale=1">
        <style>
            * {
                box-sizing: border-box;
            }

            body {
                font-family: Arial, sans-serif;
                background: #f4f6fb;
                margin: 0;
                padding: 30px;
                color: #263238;
            }

            .container {
                max-width: 850px;
                margin: 30px auto;
                background: white;
                padding: 35px;
                border-radius: 12px;
                box-shadow: 0 4px 15px rgba(0,0,0,0.08);
            }

            h1 {
                color: #263c75;
                margin-bottom: 8px;
            }

            .subtitle {
                color: #666;
                margin-bottom: 25px;
            }

            .stats {
                display: grid;
                grid-template-columns: repeat(3, 1fr);
                gap: 15px;
                margin: 25px 0;
            }

            .stat {
                background: #eef2ff;
                padding: 20px;
                text-align: center;
                border-radius: 10px;
            }

            .stat h2 {
                color: #263c75;
                margin: 0 0 8px;
            }

            .stat p {
                margin: 0;
                color: #555;
            }

            .download {
                display: block;
                text-decoration: none;
                text-align: center;
                padding: 15px;
                margin: 15px 0;
                border-radius: 8px;
                color: white;
                font-weight: bold;
            }

            .excel {
                background: #198754;
            }

            .pdf {
                background: #dc3545;
            }

            .back {
                display: inline-block;
                margin-top: 20px;
                color: #263c75;
                text-decoration: none;
                font-weight: bold;
            }

            @media(max-width: 600px) {
                body {
                    padding: 10px;
                }

                .container {
                    padding: 20px;
                }

                .stats {
                    grid-template-columns: 1fr;
                }
            }
        </style>
    </head>

    <body>
        <div class="container">
            <h1>Placement Progress Reports</h1>
            <p class="subtitle">
                Welcome, {{ name }}! Download your placement preparation records.
            </p>

            <div class="stats">
                <div class="stat">
                    <h2>{{ coding_count }}</h2>
                    <p>Coding Problems</p>
                </div>

                <div class="stat">
                    <h2>{{ aptitude_count }}</h2>
                    <p>Aptitude Records</p>
                </div>

                <div class="stat">
                    <h2>{{ job_count }}</h2>
                    <p>Job Applications</p>
                </div>
            </div>

            <h3>Download Complete Report</h3>

            <a class="download excel" href="{{ url_for('reports.download_excel') }}">
                Download Excel Report
            </a>

            <a class="download pdf" href="{{ url_for('reports.download_pdf') }}">
                Download PDF Report
            </a>

            <a class="back" href="{{ url_for('index') }}">
                ← Back to Dashboard
            </a>
        </div>
    </body>
    </html>
    """,
    name=name,
    coding_count=len(coding),
    aptitude_count=len(aptitude),
    job_count=len(jobs))


@reports_bp.route("/download/excel")
def download_excel():
    if not login_required():
        return redirect(url_for("login"))

    email = session["email"]
    name, coding, aptitude, jobs = get_student_reports(email)

    workbook = Workbook()

    # Coding sheet
    sheet = workbook.active
    sheet.title = "Coding Practice"

    coding_headers = [
        "Problem Name", "Platform", "Difficulty", "Practice Date"
    ]
    sheet.append(coding_headers)

    for record in coding:
        sheet.append([
            record["problem_name"],
            record["platform"],
            record["difficulty"],
            record["practice_date"]
        ])

    # Aptitude sheet
    sheet = workbook.create_sheet("Aptitude Practice")

    aptitude_headers = [
        "Topic", "Attempted", "Correct", "Accuracy", "Practice Date"
    ]
    sheet.append(aptitude_headers)

    for record in aptitude:
        sheet.append([
            record["topic"],
            record["attempted"],
            record["correct"],
            record["accuracy"],
            record["practice_date"]
        ])

    # Job applications sheet
    sheet = workbook.create_sheet("Job Applications")

    job_headers = [
        "Company", "Job Role", "Application Date", "Status"
    ]
    sheet.append(job_headers)

    for record in jobs:
        sheet.append([
            record["company"],
            record["job_role"],
            record["application_date"],
            record["status"]
        ])

    # Format all worksheets
    for sheet in workbook.worksheets:
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions

        for cell in sheet[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill(
                start_color="263C75",
                end_color="263C75",
                fill_type="solid"
            )
            cell.alignment = Alignment(horizontal="center")

        for column in sheet.columns:
            max_length = 0
            column_letter = get_column_letter(column[0].column)

            for cell in column:
                value = str(cell.value) if cell.value is not None else ""
                max_length = max(max_length, len(value))

            sheet.column_dimensions[column_letter].width = min(
                max(max_length + 4, 15), 40
            )

    output = BytesIO()
    workbook.save(output)
    output.seek(0)

    return send_file(
        output,
        as_attachment=True,
        download_name="Placement_Progress_Report.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )


@reports_bp.route("/download/pdf")
def download_pdf():
    if not login_required():
        return redirect(url_for("login"))

    email = session["email"]
    name, coding, aptitude, jobs = get_student_reports(email)

    output = BytesIO()

    document = SimpleDocTemplate(
        output,
        pagesize=landscape(A4),
        rightMargin=12 * mm,
        leftMargin=12 * mm,
        topMargin=15 * mm,
        bottomMargin=15 * mm
    )

    styles = getSampleStyleSheet()
    content = []

    content.append(Paragraph(
        "Campus Placement Progress Report",
        styles["Title"]
    ))

    content.append(Paragraph(
        "Student: " + escape(str(name)),
        styles["Normal"]
    ))

    content.append(Paragraph(
        "Email: " + escape(str(email)),
        styles["Normal"]
    ))

    content.append(Paragraph(
        "Generated on: " + datetime.now().strftime("%d-%m-%Y %H:%M"),
        styles["Normal"]
    ))

    content.append(Spacer(1, 15))

    def add_section(title, headers, records, fields):
        content.append(Paragraph(title, styles["Heading2"]))

        table_data = [[
            Paragraph("<b>" + escape(str(header)) + "</b>", styles["BodyText"])
            for header in headers
        ]]

        if records:
            for record in records:
                row = []

                for field in fields:
                    value = record.get(field, "")
                    if value is None:
                        value = ""

                    row.append(Paragraph(
                        escape(str(value)),
                        styles["BodyText"]
                    ))

                table_data.append(row)
        else:
            table_data.append([
                Paragraph("No records available.", styles["BodyText"])
            ] + [""] * (len(headers) - 1))

        column_width = 270 * mm / len(headers)

        table = Table(
            table_data,
            colWidths=[column_width] * len(headers),
            repeatRows=1
        )

        table.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#263C75")),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("LEFTPADDING", (0, 0), (-1, -1), 6),
            ("RIGHTPADDING", (0, 0), (-1, -1), 6),
            ("TOPPADDING", (0, 0), (-1, -1), 7),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 7),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1),
             [colors.white, colors.HexColor("#F1F3F8")])
        ]))

        content.append(table)
        content.append(Spacer(1, 18))

    add_section(
        "1. Coding Practice",
        ["Problem Name", "Platform", "Difficulty", "Practice Date"],
        coding,
        ["problem_name", "platform", "difficulty", "practice_date"]
    )

    add_section(
        "2. Aptitude Practice",
        ["Topic", "Attempted", "Correct", "Accuracy", "Practice Date"],
        aptitude,
        ["topic", "attempted", "correct", "accuracy", "practice_date"]
    )

    add_section(
        "3. Job Applications",
        ["Company", "Job Role", "Application Date", "Status"],
        jobs,
        ["company", "job_role", "application_date", "status"]
    )

    document.build(content)
    output.seek(0)

    return send_file(
        output,
        as_attachment=True,
        download_name="Placement_Progress_Report.pdf",
        mimetype="application/pdf"
    )
