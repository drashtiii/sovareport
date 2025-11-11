from fpdf import FPDF
from PyPDF2 import PdfReader, PdfWriter
import os
import pandas as pd
import argparse
from tempfile import NamedTemporaryFile
from openpyxl import load_workbook

import sys
sys.path.append(os.path.abspath(os.path.join(os.path.dirname(__file__), '..')))
from utils.helper import safe_value, read_metadata

# --- Paths ---
TEMPLATE_PDF = os.path.join("assets", "page1.pdf")  # <--- use PDF instead of image
EXCEL_FILE = "data/1.xlsx"
SHEET_NAME = "Metadata_all"
SHEETS_USED = [SHEET_NAME]


# --- Core PDF Drawing Function ---
def draw_page1(pdf: FPDF, sheets_data: dict, report_id: str):
    """
    Draws Page 1 content using data from 'Metadata_all' sheet.
    """
    meta = sheets_data.get(SHEET_NAME, {})
    name = safe_value(meta.get("Full Name", "-")).strip().title()
    gender = safe_value(meta.get("Gender (Select any one)", "-"))

    pdf.add_font("Poppins", "", "assets/fonts/Poppins-Regular.ttf", uni=True)
    pdf.add_font("Poppins", "B", "assets/fonts/Poppins-Bold.ttf", uni=True)
    pdf.add_font("Poppins", "I", "assets/fonts/Poppins-Italic.ttf", uni=True)
    pdf.add_font("Poppins", "BI", "assets/fonts/Poppins-SemiBold.ttf", uni=True)

    pdf.add_page()

    start_x, start_y = 40, 261.5
    row_height = 8.8
    label_w, colon_w, value_w = 30, 6, 100

    # --- Name ---
    pdf.set_xy(start_x, start_y)
    pdf.set_font("Poppins", size=14.2)
    pdf.cell(value_w, row_height, name)

    # --- Report ID ---
    pdf.set_xy(start_x, start_y + row_height)
    pdf.set_font("Poppins", size=14.2)
    pdf.cell(value_w, row_height, report_id)

    # --- Gender ---
    pdf.set_xy(start_x, start_y + 2 * row_height)
    pdf.set_font("Poppins", size=14.2)
    pdf.cell(value_w, row_height, gender)


# --- Function to merge background PDF with generated text PDF ---
def merge_with_template(template_path, overlay_pdf_path, output_path):
    reader = PdfReader(template_path)
    overlay = PdfReader(overlay_pdf_path)
    writer = PdfWriter()

    base_page = reader.pages[0]
    overlay_page = overlay.pages[0]
    base_page.merge_page(overlay_page)
    writer.add_page(base_page)

    with open(output_path, "wb") as f:
        writer.write(f)


def generate_page1(excel_file, report_id, report_date):
    from utils.helper import read_metadata
    from PyPDF2 import PdfReader, PdfWriter
    import os

    SHEET_NAME = "Metadata_all"
    TEMPLATE_PDF = os.path.join("assets", "page1.pdf")
    OUTPUT_DIR = "output"
    os.makedirs(OUTPUT_DIR, exist_ok=True)

    # Load data
    sheets_data = {SHEET_NAME: read_metadata(excel_file, SHEET_NAME)}

    # Generate overlay
    pdf = FPDF(format="A4")
    pdf.set_auto_page_break(False)
    draw_page1(pdf, sheets_data, report_id)
    overlay_path = os.path.join(OUTPUT_DIR, f"{report_id}_overlay.pdf")
    final_path = os.path.join(OUTPUT_DIR, f"{report_id}_Page1.pdf")
    pdf.output(overlay_path)

    # Merge with background template
    reader = PdfReader(TEMPLATE_PDF)
    overlay = PdfReader(overlay_path)
    writer = PdfWriter()
    base_page = reader.pages[0]
    overlay_page = overlay.pages[0]
    base_page.merge_page(overlay_page)
    writer.add_page(base_page)
    with open(final_path, "wb") as f:
        writer.write(f)

    os.remove(overlay_path)
    print(f"✅ Page 1 created successfully with PDF background: {final_path}")
    return final_path


# --- Script Entry Point ---
if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Generate Page 1 of SOVA Report from Excel")
    parser.add_argument("--report_id", "--id", required=True, help="Report ID (e.g., SOVA001)")
    parser.add_argument("--excel", default=EXCEL_FILE, help="Excel file path (default: data/1.xlsx)")
    args = parser.parse_args()

    sheets_data = {SHEET_NAME: read_metadata(EXCEL_FILE, SHEET_NAME)}

    pdf = FPDF(format="A4")
    pdf.set_auto_page_break(False)
    draw_page1(pdf, sheets_data, args.report_id)

    os.makedirs("output", exist_ok=True)
    temp_overlay = os.path.join("output", f"{args.report_id}_overlay.pdf")
    pdf.output(temp_overlay)

    final_output = os.path.join("output", f"{args.report_id}_Page1.pdf")
    merge_with_template(TEMPLATE_PDF, temp_overlay, final_output)

     # --- Auto-delete overlay file ---
    for p in [temp_overlay]:
        if os.path.exists(p):
            os.remove(p)


    print(f"✅ Page 1 created successfully with PDF background: {final_output}")
