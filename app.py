import csv
import io
import os
import zipfile
from datetime import date
from functools import wraps

from dotenv import load_dotenv
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt
from flask import Flask, render_template, request, send_file, jsonify, session, redirect, url_for

load_dotenv()

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 2 * 1024 * 1024  # 2 MB upload limit
app.secret_key = os.getenv("SECRET_KEY", "fallback-secret-key")

ADMIN_USERNAME = os.getenv("USERNAME")
ADMIN_PASSWORD = os.getenv("PASSWORD")


def login_required(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        if not session.get("logged_in"):
            return redirect(url_for("login"))
        return f(*args, **kwargs)
    return decorated


def build_document(student_name: str, internship_place: str) -> Document:
    doc = Document()

    for section in doc.sections:
        section.top_margin    = Inches(1.0)
        section.bottom_margin = Inches(1.0)
        section.left_margin   = Inches(1.2)
        section.right_margin  = Inches(1.2)

    date_para = doc.add_paragraph()
    date_para.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    run = date_para.add_run(date.today().strftime("%B %d, %Y"))
    run.font.size = Pt(11)
    run.font.name = "Calibri"

    doc.add_paragraph()

    _add_normal(doc, "The Internship Coordinator")
    _add_normal(doc, internship_place)

    doc.add_paragraph()

    subj_para = doc.add_paragraph()
    subj_run = subj_para.add_run(f"Subject: Internship Application – {student_name}")
    subj_run.bold = True
    subj_run.font.size = Pt(11)
    subj_run.font.name = "Calibri"

    doc.add_paragraph()

    _add_normal(doc, "Dear Hiring Manager,")
    doc.add_paragraph()

    body = [
        (
            f"I am writing to respectfully apply for an internship position at "
            f"{internship_place}. My name is {student_name}, and I am currently "
            f"pursuing my academic studies with a strong desire to complement my "
            f"theoretical knowledge with real-world, hands-on experience."
        ),
        (
            f"I have a keen interest in the work carried out at {internship_place} "
            f"and believe that an internship with your organization would provide an "
            f"invaluable opportunity for my professional growth. I am a motivated, "
            f"detail-oriented individual who is eager to learn, contribute, and take "
            f"on challenges in a collaborative environment."
        ),
        (
            f"I am confident that my dedication and enthusiasm make me a strong "
            f"candidate for this opportunity at {internship_place}. I would welcome "
            f"the chance to discuss how I can add value to your team and am available "
            f"at your earliest convenience for an interview."
        ),
        (
            "Thank you sincerely for taking the time to consider my application. "
            "I look forward to the possibility of working with your esteemed organization."
        ),
    ]

    for paragraph_text in body:
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(8)
        run = p.add_run(paragraph_text)
        run.font.size = Pt(11)
        run.font.name = "Calibri"
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    doc.add_paragraph()

    _add_normal(doc, "Yours sincerely,")
    doc.add_paragraph()
    doc.add_paragraph()

    sig_para = doc.add_paragraph()
    sig_run = sig_para.add_run(student_name)
    sig_run.bold = True
    sig_run.font.size = Pt(11)
    sig_run.font.name = "Calibri"

    return doc


def _add_normal(doc, text):
    p = doc.add_paragraph()
    run = p.add_run(text)
    run.font.size = Pt(11)
    run.font.name = "Calibri"


def doc_to_bytes(student_name: str, internship_place: str) -> bytes:
    doc = build_document(student_name, internship_place)
    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf.read()


@app.route("/login", methods=["GET", "POST"])
def login():
    if session.get("logged_in"):
        return redirect(url_for("index"))
    error = None
    if request.method == "POST":
        username = request.form.get("username", "").strip()
        password = request.form.get("password", "").strip()
        if username == ADMIN_USERNAME and password == ADMIN_PASSWORD:
            session["logged_in"] = True
            return redirect(url_for("index"))
        error = "Invalid username or password. Please try again."
    return render_template("login.html", error=error)


@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))


@app.route("/")
@login_required
def index():
    return render_template("index.html")


@app.route("/generate", methods=["POST"])
@login_required
def generate_single():
    data = request.get_json(silent=True) or {}
    student_name     = (data.get("student_name") or "").strip()
    internship_place = (data.get("internship_place") or "").strip()

    if not student_name or not internship_place:
        return jsonify({"error": "Both fields are required."}), 400

    docx_bytes = doc_to_bytes(student_name, internship_place)
    safe_name  = student_name.replace(" ", "_")
    safe_place = internship_place.replace(" ", "_")
    filename   = f"{safe_name}_{safe_place}.docx"

    return send_file(
        io.BytesIO(docx_bytes),
        mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        as_attachment=True,
        download_name=filename,
    )


@app.route("/bulk", methods=["POST"])
@login_required
def generate_bulk():
    file = request.files.get("csv_file")
    if not file or not file.filename.endswith(".csv"):
        return jsonify({"error": "Please upload a valid .csv file."}), 400

    stream  = io.StringIO(file.stream.read().decode("utf-8"))
    reader  = csv.DictReader(stream)
    headers = set(reader.fieldnames or [])

    if not {"student_name", "internship_place"}.issubset(headers):
        return jsonify({
            "error": "CSV must have columns: student_name, internship_place"
        }), 400

    zip_buf = io.BytesIO()
    count   = 0

    with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for row in reader:
            name  = (row.get("student_name") or "").strip()
            place = (row.get("internship_place") or "").strip()
            if not name or not place:
                continue
            docx_bytes = doc_to_bytes(name, place)
            filename   = f"{name.replace(' ', '_')}_{place.replace(' ', '_')}.docx"
            zf.writestr(filename, docx_bytes)
            count += 1

    if count == 0:
        return jsonify({"error": "No valid rows found in the CSV file."}), 400

    zip_buf.seek(0)
    return send_file(
        zip_buf,
        mimetype="application/zip",
        as_attachment=True,
        download_name="internship_emails.zip",
    )


if __name__ == "__main__":
    app.run(debug=True, port=5050)
