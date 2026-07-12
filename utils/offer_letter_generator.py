from __future__ import annotations

import re
from pathlib import Path
from typing import Any, Dict

import pandas as pd
from docx import Document


_DATE_PATTERN = re.compile(r"^\d{2}[./-]\d{2}[./-]\d{4}$")


# --------------------------------------------------------
# Utility Functions
# --------------------------------------------------------

def safe_str(value: Any) -> str:
    if value is None:
        return ""

    try:
        if pd.isna(value):
            return ""
    except:
        pass

    return str(value).strip()


def ordinal(day: int) -> str:
    if 11 <= day <= 13:
        return f"{day}th"

    return {
        1: "st",
        2: "nd",
        3: "rd"
    }.get(day % 10, "th").join([str(day), ""])


def format_date(value: Any) -> str:

    if value is None:
        return ""

    try:
        if pd.isna(value):
            return ""
    except:
        pass

    try:
        dt = pd.to_datetime(value, dayfirst=True)
        return dt.strftime("%d.%m.%Y")
    except:
        return safe_str(value)


def format_long_date(value: Any):

    if value is None:
        return ""

    try:
        if pd.isna(value):
            return ""
    except:
        pass

    try:
        dt = pd.to_datetime(value, dayfirst=True)

        day = dt.day

        if 11 <= day <= 13:
            suffix = "th"
        else:
            suffix = {
                1: "st",
                2: "nd",
                3: "rd"
            }.get(day % 10, "th")

        return f"{day}{suffix} {dt.strftime('%B %Y')}"

    except:
        return safe_str(value)


def format_position(position: Any) -> str:
    """
    Ensures the position ends with 'Intern' exactly once.
    """

    position = safe_str(position)

    if not position:
        return ""

    # Remove extra spaces
    position = re.sub(r"\s+", " ", position).strip()

    # Already ends with Intern
    if position.lower().endswith(" intern"):
        return position

    return f"{position} Intern"


# --------------------------------------------------------
# Placeholder Dictionary
# --------------------------------------------------------

def extract_candidate_data(row):

    return {

        "{{Date of Letter}}":
            format_date(row.get("Date of Letter")),

        "{{Full Name}}":
            safe_str(row.get("Full Name")),

        "{{Email}}":
            safe_str(row.get("Email")),

        "{{Phone}}":
            safe_str(row.get("Phone")),

        "{{Position}}":
            format_position(row.get("Position")),

        "{{Duration}}":
            safe_str(row.get("Duration")),

        "{{Start Date}}":
            format_date(row.get("Start Date")),

        "{{End Date}}":
            format_date(row.get("End Date")),

        "{{Start Date Long}}":
            format_long_date(row.get("Start Date")),

        "{{College}}":
            safe_str(row.get("College")),

        "{{Degree}}":
            safe_str(row.get("Degree")),

        "{{Candidate Address}}":
            safe_str(row.get("Candidate Address")),
    }


def replace_in_paragraph(paragraph, replacements):
    """
    Replace placeholders even if Word splits them across runs.
    Keeps the formatting of the first run.
    """

    if not paragraph.runs:
        return

    full_text = "".join(run.text for run in paragraph.runs)

    original_text = full_text

    for placeholder, value in replacements.items():
        full_text = full_text.replace(placeholder, str(value))

    if full_text == original_text:
        return

    # Keep formatting from first run
    first_run = paragraph.runs[0]
    first_run.text = full_text

    # Clear remaining runs
    for run in paragraph.runs[1:]:
        run.text = ""

# --------------------------------------------------------
# Tables
# --------------------------------------------------------

def process_tables(tables, replacements):

    for table in tables:

        for row in table.rows:

            for cell in row.cells:

                for paragraph in cell.paragraphs:
                    replace_in_paragraph(paragraph, replacements)

                if cell.tables:
                    process_tables(cell.tables, replacements)


# --------------------------------------------------------
# Headers & Footers
# --------------------------------------------------------

def process_headers_footers(doc, replacements):

    for section in doc.sections:

        header = section.header

        footer = section.footer

        for paragraph in header.paragraphs:
            replace_in_paragraph(paragraph, replacements)

        process_tables(header.tables, replacements)

        for paragraph in footer.paragraphs:
            replace_in_paragraph(paragraph, replacements)

        process_tables(footer.tables, replacements)


# --------------------------------------------------------
# Main Generator
# --------------------------------------------------------

def generate_offer_letter(
        template_path: Path,
        row: Dict[str, Any],
        output_path: Path
):

    doc = Document(template_path)

    replacements = extract_candidate_data(row)

    for paragraph in doc.paragraphs:
        replace_in_paragraph(paragraph, replacements)

    process_tables(doc.tables, replacements)

    process_headers_footers(doc, replacements)

    output_path.parent.mkdir(parents=True, exist_ok=True)

    doc.save(output_path)

    return output_path