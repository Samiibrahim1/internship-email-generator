#!/usr/bin/env python3
"""
Internship Email Generator
Generates personalized internship email drafts as Word (.docx) files.
Usage:
  Manual:  python3 generate.py
  Bulk:    python3 generate.py --csv students.csv
"""

import csv
import os
import sys
import argparse
from datetime import date
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH


OUTPUT_DIR = os.path.join(os.path.dirname(__file__), "output")


def build_document(student_name: str, internship_place: str) -> Document:
    doc = Document()

    # --- Page margins ---
    for section in doc.sections:
        section.top_margin    = Inches(1.0)
        section.bottom_margin = Inches(1.0)
        section.left_margin   = Inches(1.2)
        section.right_margin  = Inches(1.2)

    # --- Date (right-aligned) ---
    date_para = doc.add_paragraph()
    date_para.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    run = date_para.add_run(date.today().strftime("%B %d, %Y"))
    run.font.size = Pt(11)
    run.font.name = "Calibri"

    doc.add_paragraph()  # spacer

    # --- Recipient block ---
    _add_normal(doc, "The Internship Coordinator")
    _add_normal(doc, internship_place)

    doc.add_paragraph()  # spacer

    # --- Subject ---
    subj_para = doc.add_paragraph()
    subj_run = subj_para.add_run(f"Subject: Internship Application – {student_name}")
    subj_run.bold = True
    subj_run.font.size = Pt(11)
    subj_run.font.name = "Calibri"

    doc.add_paragraph()  # spacer

    # --- Salutation ---
    _add_normal(doc, "Dear Hiring Manager,")
    doc.add_paragraph()

    # --- Body paragraphs ---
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

    doc.add_paragraph()  # spacer

    # --- Closing ---
    _add_normal(doc, "Yours sincerely,")
    doc.add_paragraph()
    doc.add_paragraph()

    # Signature name (bold)
    sig_para = doc.add_paragraph()
    sig_run = sig_para.add_run(student_name)
    sig_run.bold = True
    sig_run.font.size = Pt(11)
    sig_run.font.name = "Calibri"

    return doc


def _add_normal(doc: Document, text: str) -> None:
    p = doc.add_paragraph()
    run = p.add_run(text)
    run.font.size = Pt(11)
    run.font.name = "Calibri"


def save_document(doc: Document, student_name: str, internship_place: str) -> str:
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    safe_name  = student_name.replace(" ", "_")
    safe_place = internship_place.replace(" ", "_")
    filename   = f"{safe_name}_{safe_place}.docx"
    filepath   = os.path.join(OUTPUT_DIR, filename)
    doc.save(filepath)
    return filepath


def generate_one(student_name: str, internship_place: str) -> None:
    doc      = build_document(student_name, internship_place)
    filepath = save_document(doc, student_name, internship_place)
    print(f"  [OK] Saved → {filepath}")


def run_manual() -> None:
    print("\n=== Internship Email Generator (Manual Mode) ===")
    print("Type 'done' as the student name to exit.\n")

    while True:
        student_name = input("Student name       : ").strip()
        if student_name.lower() == "done":
            break
        if not student_name:
            print("  ! Name cannot be empty. Try again.\n")
            continue

        internship_place = input("Internship place   : ").strip()
        if not internship_place:
            print("  ! Place cannot be empty. Try again.\n")
            continue

        generate_one(student_name, internship_place)
        print()


def run_bulk(csv_path: str) -> None:
    if not os.path.isfile(csv_path):
        print(f"Error: CSV file not found → {csv_path}")
        sys.exit(1)

    print(f"\n=== Internship Email Generator (Bulk Mode) ===")
    print(f"Reading: {csv_path}\n")

    with open(csv_path, newline="", encoding="utf-8") as f:
        reader = csv.DictReader(f)

        required = {"student_name", "internship_place"}
        if not required.issubset(set(reader.fieldnames or [])):
            print(f"Error: CSV must have columns: {required}")
            print(f"Found columns: {reader.fieldnames}")
            sys.exit(1)

        count = 0
        for row in reader:
            student_name     = row["student_name"].strip()
            internship_place = row["internship_place"].strip()

            if not student_name or not internship_place:
                print(f"  [SKIP] Empty value in row {count + 1}")
                continue

            generate_one(student_name, internship_place)
            count += 1

    print(f"\nDone. {count} document(s) saved to: {OUTPUT_DIR}/")


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Generate internship email drafts as Word documents."
    )
    parser.add_argument(
        "--csv",
        metavar="FILE",
        help="Path to a CSV file with columns: student_name, internship_place",
    )
    args = parser.parse_args()

    if args.csv:
        run_bulk(args.csv)
    else:
        run_manual()


if __name__ == "__main__":
    main()
