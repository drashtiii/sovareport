from fpdf import FPDF
import os
import pandas as pd
import argparse
from tempfile import NamedTemporaryFile
from openpyxl import load_workbook

import sys, os
sys.path.append(os.path.abspath(os.path.join(os.path.dirname(__file__), '..')))
from utils.helper import safe_value, read_metadata

# --- Paths ---
PAGE1_IMG = os.path.join("assets", "sovareportpage1.png")
EXCEL_FILE = "data/1.xlsx"
SHEET_NAME = "Metadata_all"  # Sheet name for Page 1
SHEETS_USED = [SHEET_NAME]


# --- Core PDF Drawing Function ---
def draw_page1(pdf: FPDF, sheets_data: dict, report_id: str):
    """
    Draws Page 1 content using data from 'Matadata_all' sheet.
    """
    meta = sheets_data.get(SHEET_NAME, {})
    name = safe_value(meta.get("Full Name", "-")).strip().title()
    gender = safe_value(meta.get("Gender (Select any one)", "-"))

    pdf.add_font("Poppins", "", "assets/fonts/Poppins-Regular.ttf", uni=True)
    pdf.add_font("Poppins", "B", "assets/fonts/Poppins-Bold.ttf", uni=True)
    pdf.add_font("Poppins", "I", "assets/fonts/Poppins-Italic.ttf", uni=True)
    pdf.add_font("Poppins", "BI", "assets/fonts/Poppins-SemiBold.ttf", uni=True)

    pdf.add_page()
    pdf.image(PAGE1_IMG, x=0, y=0, w=210)

    start_x, start_y = 10, 260
    row_height = 8
    label_w, colon_w, value_w = 30, 6, 100

    # --- Name ---
    pdf.set_xy(start_x, start_y)
    pdf.set_font("Poppins", style="BI", size=13.8)
    pdf.cell(label_w, row_height, "Name")
    pdf.set_font("Poppins", size=14.2)
    pdf.cell(colon_w, row_height, ":", align="C")
    pdf.cell(value_w, row_height, name)

    # --- Report ID ---
    pdf.set_xy(start_x, start_y + row_height)
    pdf.set_font("Poppins", style="BI", size=13.8)
    pdf.cell(label_w, row_height, "Report ID")
    pdf.set_font("Poppins", size=14.2)
    pdf.cell(colon_w, row_height, ":", align="C")
    pdf.cell(value_w, row_height, report_id)

    # --- Gender ---
    pdf.set_xy(start_x, start_y + 2 * row_height)
    pdf.set_font("Poppins", style="BI", size=13.8)
    pdf.cell(label_w, row_height, "Gender")
    pdf.set_font("Poppins", size=14.2)
    pdf.cell(colon_w, row_height, ":", align="C")
    pdf.cell(value_w, row_height, gender)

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
    output_path = os.path.join("output", f"{args.report_id}_Page1.pdf")
    pdf.output(output_path)

    print(f"✅ Page 1 created successfully: {output_path}")
