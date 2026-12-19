#!/usr/bin/env python3
"""
Certificate Generator
=====================
Reads student data from an Excel file and produces one landscape A4 PDF
certificate per student.

Each certificate contains:
  * the Institute name, curved in an arc, at the top (logo in the top-right corner)
  * assets/watermark.jpg as a soft background
  * two signatures at the bottom
  * a unique certificate ID

Usage
-----
    python generate_certificates.py
    python generate_certificates.py --excel my_students.xlsx --output my_pdfs
    python generate_certificates.py --combined        # also create one merged PDF

See README.md for the full step-by-step guide.
"""

import argparse
import math
import re
import sys
from datetime import date, datetime
from pathlib import Path

from openpyxl import load_workbook
from PIL import Image
from reportlab.lib.colors import Color, HexColor, white
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.utils import ImageReader
from reportlab.pdfbase.pdfmetrics import stringWidth
from reportlab.pdfgen import canvas

# --------------------------------------------------------------------------
# 1. DEFAULT SETTINGS
#    These are used only when a value is missing from the "Settings" sheet
#    of the Excel file. The Excel file always wins.
# --------------------------------------------------------------------------
BASE_DIR = Path(__file__).resolve().parent

DEFAULT_SETTINGS = {
    "Institute Name": "Your Institute Name",
    "Tagline": "",
    "Certificate Title": "CERTIFICATE OF COMPLETION",
    "Certificate ID Prefix": "CERT",
    "Signature 1 Name": "Authorized Signatory 1",
    "Signature 1 Title": "Director",
    "Signature 1 Image": "assets/signature1.png",
    "Signature 2 Name": "Authorized Signatory 2",
    "Signature 2 Title": "Head of Training",
    "Signature 2 Image": "assets/signature2.png",
}

LOGO_PATH = BASE_DIR / "assets" / "logo.jpg"
WATERMARK_PATH = BASE_DIR / "assets" / "watermark.jpg"

# Watermark look:
#   BACKGROUND_FADE = how much white is laid over the image (0 = full strength,
#   1 = invisible). 0.85 gives a soft watermark that keeps text readable.
#   BACKGROUND_MODE = "fit_width" (whole image visible, centred, no distortion)
#                     "cover"     (image fills the whole page, edges cropped)
BACKGROUND_FADE = 0.90
BACKGROUND_MODE = "cover"

# Make the white box around logo.jpg transparent so it blends into the page.
LOGO_REMOVE_WHITE = True

# Colours
NAVY = HexColor("#0B3C73")
GOLD = HexColor("#B8892B")
TEXT_DARK = HexColor("#1F2933")
TEXT_MUTED = HexColor("#5B6770")

PAGE_W, PAGE_H = landscape(A4)  # 841.9 x 595.3 points

REQUIRED_COLUMNS = ["Student Name", "Course Name", "From Date", "To Date"]
OPTIONAL_COLUMNS = []


# --------------------------------------------------------------------------
# 2. READING THE EXCEL FILE
# --------------------------------------------------------------------------
def read_settings(workbook) -> dict:
    """Read the key/value pairs from the 'Settings' sheet (if present)."""
    settings = dict(DEFAULT_SETTINGS)
    if "Settings" not in workbook.sheetnames:
        print("Note: no 'Settings' sheet found - using default settings.")
        return settings

    for row in workbook["Settings"].iter_rows(min_row=2, values_only=True):
        if not row or row[0] is None:
            continue
        key = str(row[0]).strip()
        value = "" if len(row) < 2 or row[1] is None else str(row[1]).strip()
        if key in settings and value != "":
            settings[key] = value
        elif key in settings and key == "Tagline":
            settings[key] = value  # allow an intentionally empty tagline
    return settings


def read_students(workbook) -> list:
    """Return a list of dicts, one per student row in the 'Students' sheet."""
    if "Students" not in workbook.sheetnames:
        sys.exit("ERROR: The Excel file must contain a sheet named 'Students'.")

    sheet = workbook["Students"]
    rows = list(sheet.iter_rows(values_only=True))
    if not rows:
        sys.exit("ERROR: The 'Students' sheet is empty.")

    # Match headers case-insensitively, ignoring extra spaces.
    headers = [str(h).strip().lower() if h is not None else "" for h in rows[0]]
    index = {}
    for col in REQUIRED_COLUMNS + OPTIONAL_COLUMNS:
        if col.lower() in headers:
            index[col] = headers.index(col.lower())

    missing = [c for c in REQUIRED_COLUMNS if c not in index]
    if missing:
        sys.exit(
            "ERROR: Missing required column(s) in 'Students' sheet: "
            + ", ".join(missing)
            + "\n       Row 1 must contain these exact headers."
        )

    students = []
    for excel_row_no, row in enumerate(rows[1:], start=2):
        def cell(col):
            i = index.get(col)
            if i is None or i >= len(row) or row[i] is None:
                return ""
            return row[i]

        name = str(cell("Student Name")).strip()
        if not name:
            continue  # skip blank rows

        course = str(cell("Course Name")).strip()
        if not course:
            print(f"  Warning: row {excel_row_no} ({name}) has no Course Name - skipped.")
            continue

        if not str(cell("From Date")).strip() or not str(cell("To Date")).strip():
            print(f"  Warning: row {excel_row_no} ({name}) needs both From Date and To Date - skipped.")
            continue

        students.append(
            {
                "row": excel_row_no,
                "name": name,
                "course": course,
                "from_date": format_date(cell("From Date")),
                "to_date": format_date(cell("To Date")),
            }
        )
    return students


def format_date(value) -> str:
    """Turn an Excel date (or text date) into e.g. '19 December 2026'."""
    if isinstance(value, (datetime, date)):
        return f"{value.day} {value.strftime('%B %Y')}"
    text = str(value).strip()
    for fmt in ("%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y", "%d.%m.%Y", "%d %B %Y", "%d %b %Y"):
        try:
            parsed = datetime.strptime(text, fmt)
            return f"{parsed.day} {parsed.strftime('%B %Y')}"
        except ValueError:
            continue
    return text  # unknown format: print exactly what was typed


# --------------------------------------------------------------------------
# 3. IMAGE HELPERS
# --------------------------------------------------------------------------
def load_logo():
    """Load the logo; optionally turn its white background transparent."""
    if not LOGO_PATH.exists():
        print(f"Warning: logo not found at {LOGO_PATH} - certificates will have no logo.")
        return None
    img = Image.open(LOGO_PATH).convert("RGBA")
    if LOGO_REMOVE_WHITE:
        pixels = img.load()
        for y in range(img.height):
            for x in range(img.width):
                r, g, b, _ = pixels[x, y]
                alpha = max(0, min(255, (255 - min(r, g, b)) * 8))
                pixels[x, y] = (r, g, b, alpha)
    return ImageReader(img), img.width / img.height


def load_image(path_text: str):
    """Load an optional image (e.g. a signature). Returns None if missing."""
    path = Path(path_text)
    if not path.is_absolute():
        path = BASE_DIR / path
    if not path.exists():
        print(f"Warning: image not found: {path}")
        return None
    img = Image.open(path).convert("RGBA")
    return ImageReader(img), img.width / img.height


def load_watermark():
    if not WATERMARK_PATH.exists():
        print(f"Warning: watermark not found at {WATERMARK_PATH} - using plain background.")
        return None
    img = Image.open(WATERMARK_PATH).convert("RGB")
    return ImageReader(img), img.width / img.height


# --------------------------------------------------------------------------
# 4. DRAWING A CERTIFICATE
# --------------------------------------------------------------------------
def fit_font_size(text, font, max_size, max_width, min_size=10):
    """Shrink the font until the text fits inside max_width."""
    size = max_size
    while size > min_size and stringWidth(text, font, size) > max_width:
        size -= 1
    return size


def draw_centered(c, text, y, font, size, color=TEXT_DARK, max_width=None):
    if max_width:
        size = fit_font_size(text, font, size, max_width)
    c.setFont(font, size)
    c.setFillColor(color)
    c.drawCentredString(PAGE_W / 2, y, text)
    return size


def draw_arc_text(c, text, center_x, apex_y, font, size, color, max_width, sagitta=60):
    """Draw text curved like a rainbow. apex_y is the baseline at the middle of the arc."""
    size = fit_font_size(text, font, size, max_width)
    width = stringWidth(text, font, size)
    # radius of a circle whose arc over `width` rises by `sagitta`
    radius = (width ** 2) / (8 * sagitta) + sagitta / 2
    cy = apex_y - radius                      # circle centre (below the text)
    c.setFont(font, size)
    c.setFillColor(color)
    travelled = 0.0
    for ch in text:
        w = stringWidth(ch, font, size)
        # angle (clockwise from straight up) of this letter's centre
        angle = ((travelled + w / 2) - width / 2) / radius
        x = center_x + radius * math.sin(angle)
        y = cy + radius * math.cos(angle)
        c.saveState()
        c.translate(x, y)
        c.rotate(-math.degrees(angle))
        c.drawCentredString(0, 0, ch)
        c.restoreState()
        travelled += w


def draw_background(c, watermark):
    # Plain white page first.
    c.setFillColor(white)
    c.rect(0, 0, PAGE_W, PAGE_H, stroke=0, fill=1)

    if watermark:
        reader, ratio = watermark
        if BACKGROUND_MODE == "cover":
            if PAGE_W / PAGE_H > ratio:
                w, h = PAGE_W, PAGE_W / ratio
            else:
                w, h = PAGE_H * ratio, PAGE_H
        else:  # fit_width
            w, h = PAGE_W, PAGE_W / ratio
        c.drawImage(reader, (PAGE_W - w) / 2, (PAGE_H - h) / 2, w, h)

        # Fade it with a translucent white sheet so it behaves like a watermark.
        c.saveState()
        c.setFillColor(Color(1, 1, 1, alpha=BACKGROUND_FADE))
        c.rect(0, 0, PAGE_W, PAGE_H, stroke=0, fill=1)
        c.restoreState()

    # Double border: thick navy outside, thin gold inside.
    c.setStrokeColor(NAVY)
    c.setLineWidth(5)
    c.rect(18, 18, PAGE_W - 36, PAGE_H - 36, stroke=1, fill=0)
    c.setStrokeColor(GOLD)
    c.setLineWidth(1.5)
    c.rect(28, 28, PAGE_W - 56, PAGE_H - 56, stroke=1, fill=0)


def draw_signature(c, center_x, base_y, name, title, image):
    """Signature image, a line under it, then name and title."""
    line_w = 190
    if image:
        reader, ratio = image
        max_h, max_w = 48, 150
        h = max_h
        w = h * ratio
        if w > max_w:
            w, h = max_w, max_w / ratio
        c.drawImage(reader, center_x - w / 2, base_y + 4, w, h, mask="auto")

    c.setStrokeColor(TEXT_DARK)
    c.setLineWidth(0.9)
    c.line(center_x - line_w / 2, base_y, center_x + line_w / 2, base_y)

    c.setFillColor(TEXT_DARK)
    size = fit_font_size(name, "Helvetica-Bold", 12, line_w + 30)
    c.setFont("Helvetica-Bold", size)
    c.drawCentredString(center_x, base_y - 15, name)
    c.setFont("Helvetica", 10)
    c.setFillColor(TEXT_MUTED)
    c.drawCentredString(center_x, base_y - 28, title)


def draw_certificate(c, student, cert_id, settings, logo, watermark, sig1, sig2):
    draw_background(c, watermark)

    # ---- Header: curved INSTITUTE NAME at the top, logo in the top-right corner ----
    top = PAGE_H - 44
    if logo:
        reader, ratio = logo
        logo_h = 62
        logo_w = logo_h * ratio
        c.drawImage(reader, PAGE_W - 50 - logo_w, PAGE_H - 50 - logo_h, logo_w, logo_h, mask="auto")

    max_text_w = PAGE_W - 140
    draw_arc_text(
        c, settings["Institute Name"].upper(), PAGE_W / 2, top - 58,
        "Helvetica-Bold", 24, NAVY, PAGE_W - 250,
    )
    if settings["Tagline"]:
        draw_centered(c, settings["Tagline"], top - 109, "Helvetica-Oblique", 11, TEXT_MUTED, max_text_w)

    # gold divider
    c.setStrokeColor(GOLD)
    c.setLineWidth(1.2)
    c.line(PAGE_W / 2 - 120, top - 121, PAGE_W / 2 + 120, top - 121)

    # ---- Title ----
    draw_centered(c, settings["Certificate Title"].upper(), top - 156,
                  "Times-Bold", 32, GOLD, max_text_w)

    draw_centered(c, "This is to certify that", top - 186, "Times-Italic", 14, TEXT_MUTED)

    # ---- Student name ----
    name_size = draw_centered(c, student["name"], top - 226, "Times-BoldItalic", 38, NAVY, PAGE_W - 220)
    name_w = stringWidth(student["name"], "Times-BoldItalic", name_size)
    line_half = max(name_w / 2 + 30, 170)
    c.setStrokeColor(GOLD)
    c.setLineWidth(1)
    c.line(PAGE_W / 2 - line_half, top - 234, PAGE_W / 2 + line_half, top - 234)

    # ---- Course ----
    draw_centered(c, "has successfully completed the course", top - 260, "Times-Italic", 16, TEXT_MUTED)
    draw_centered(c, student["course"], top - 288, "Helvetica-Bold", 20, TEXT_DARK, PAGE_W - 180)


    held_on = f"Held on {student['from_date']} to {student['to_date']}"
    draw_centered(c, held_on, top - 354, "Helvetica", 13, TEXT_DARK, PAGE_W - 180)

    # ---- Two signatures at the bottom ----
    sig_y = 100
    draw_signature(c, PAGE_W * 0.25, sig_y, settings["Signature 1 Name"], settings["Signature 1 Title"], sig1)
    draw_signature(c, PAGE_W * 0.75, sig_y, settings["Signature 2 Name"], settings["Signature 2 Title"], sig2)

    # ---- Certificate ID (bottom centre) ----
    c.setFont("Helvetica", 9)
    c.setFillColor(TEXT_MUTED)
    c.drawCentredString(PAGE_W / 2, 46, f"Certificate ID: {cert_id}")


# --------------------------------------------------------------------------
# 5. MAIN
# --------------------------------------------------------------------------
def safe_filename(text: str) -> str:
    return re.sub(r"[^A-Za-z0-9_-]+", "_", text).strip("_")


def main():
    parser = argparse.ArgumentParser(description="Generate certificates from an Excel file.")
    parser.add_argument("--excel", default=str(BASE_DIR / "students.xlsx"),
                        help="Path to the Excel file (default: students.xlsx)")
    parser.add_argument("--output", default=str(BASE_DIR / "output"),
                        help="Folder for the PDFs (default: output)")
    parser.add_argument("--combined", action="store_true",
                        help="Also create one PDF containing every certificate")
    args = parser.parse_args()

    excel_path = Path(args.excel)
    if not excel_path.exists():
        sys.exit(f"ERROR: Excel file not found: {excel_path}")

    out_dir = Path(args.output)
    out_dir.mkdir(parents=True, exist_ok=True)

    workbook = load_workbook(excel_path, data_only=True)
    settings = read_settings(workbook)
    students = read_students(workbook)
    if not students:
        sys.exit("No student rows found - nothing to generate.")

    logo = load_logo()
    watermark = load_watermark()
    sig1 = load_image(settings["Signature 1 Image"])
    sig2 = load_image(settings["Signature 2 Image"])

    year = datetime.now().year
    prefix = settings["Certificate ID Prefix"]
    print(f"Generating {len(students)} certificate(s) for '{settings['Institute Name']}'...")

    combined = None
    if args.combined:
        combined = canvas.Canvas(str(out_dir / "All_Certificates.pdf"), pagesize=landscape(A4))
        combined.setTitle(f"{settings['Institute Name']} - All Certificates")

    for number, student in enumerate(students, start=1):
        cert_id = f"{prefix}-{year}-{number:04d}"
        filename = f"{cert_id}_{safe_filename(student['name'])}.pdf"

        c = canvas.Canvas(str(out_dir / filename), pagesize=landscape(A4))
        c.setTitle(f"Certificate - {student['name']}")
        c.setAuthor(settings["Institute Name"])
        draw_certificate(c, student, cert_id, settings, logo, watermark, sig1, sig2)
        c.showPage()
        c.save()

        if combined:
            draw_certificate(combined, student, cert_id, settings, logo, watermark, sig1, sig2)
            combined.showPage()

        print(f"  [{number:>3}] {filename}")

    if combined:
        combined.save()
        print("  Combined file: All_Certificates.pdf")

    print(f"\nDone! Certificates saved in: {out_dir.resolve()}")


if __name__ == "__main__":
    main()
