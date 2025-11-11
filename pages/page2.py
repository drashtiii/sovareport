from fpdf import FPDF
import os
import argparse
from datetime import datetime
from openpyxl.utils.datetime import from_excel  # ✅ for Excel serial date handling

import sys, os
sys.path.append(os.path.abspath(os.path.join(os.path.dirname(__file__), '..')))
from utils.helper import safe_value, read_metadata, count_colors_from_excel

# --- Paths ---
PAGE2_IMG = os.path.join("assets", "sovareportpage2.png")
EXCEL_FILE = "data/1.xlsx"
SHEET_NAME = "Metadata_all"
SHEET_PROBIOTIC = "Probiotic_Colours"

# --- Draw Page 2 ---
def draw_page2(pdf: FPDF, sheets_data: dict, report_id: str, report_date: str, red_count: int, orange_count: int):
    meta = sheets_data.get(SHEET_NAME, {})

    # Extract data
    name = safe_value(meta.get("Name", "-"))
    gender = safe_value(meta.get("Gender (Select any one)", "-"))
    age = safe_value(meta.get("Age (years)", "-"))
    email = safe_value(meta.get("Email", "-"))
    first_name = name.split()[0] if name != "-" else "-"
    score = safe_value(meta.get("Severity score - Impact on life in general", "-"))

    # Add fonts
    pdf.add_font("Poppins", "", "assets/fonts/Poppins-Regular.ttf")
    pdf.add_font("Poppins", "B", "assets/fonts/Poppins-Bold.ttf")
    pdf.add_font("Poppins", "I", "assets/fonts/Poppins-Italic.ttf")
    pdf.add_font("Poppins", "BI", "assets/fonts/Poppins-SemiBold.ttf")

   

    # --- Page Setup ---
    pdf.add_page()
    pdf.image(PAGE2_IMG, x=0, y=0, w=210)
    pdf.set_text_color(0, 0, 0)

    # --- Header Fields ---
    pdf.set_font("Poppins", size=11)
    pdf.set_xy(52, 47); pdf.cell(0, 10, f"{name}")
    pdf.set_xy(52, 53); pdf.cell(0, 10, f"{gender}")
    pdf.set_xy(52, 59); pdf.cell(0, 10, f"{age}")
    pdf.set_xy(132, 47); pdf.cell(0, 10, f"{email}")
    pdf.set_xy(132, 53); pdf.cell(0, 10, f"{report_id}")
    pdf.set_xy(132, 59); pdf.cell(0, 10, f"{report_date}")

    # --- Greeting Section ---
    pdf.set_xy(36, 81.4)
    pdf.set_font("Poppins", style="BI", size=16)
    pdf.set_text_color(12, 192, 223)
    pdf.cell(0, 10, f" {first_name}!", ln=True)

    # --- Score Section (sum of Red + Orange) ---
    total_score = red_count + orange_count
    pdf.set_xy(23, 170.6)
    pdf.set_font("Poppins", style="BI", size=46)
    pdf.set_text_color(255, 49, 49)
    pdf.cell(0, 10, f"{total_score:02d}", ln=False)


# --- Script Entry Point ---
if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Generate Page 2 of SOVA Report")
    parser.add_argument("--report_id", "--id", required=True, help="Report ID (e.g., SOVA001)")
    parser.add_argument("--report_date", "--d", default=datetime.today().strftime("%d %B %Y"),
                        help="Report Date (default: today)")
    parser.add_argument("--excel", default=EXCEL_FILE, help="Excel file path (default: data/1.xlsx)")
    args = parser.parse_args()

    # Load metadata
    sheets_data = {SHEET_NAME: read_metadata(args.excel, SHEET_NAME)}

    # Get counts from Probiotics sheet
    red_count, orange_count = count_colors_from_excel(args.excel, SHEET_PROBIOTIC)

    # Generate PDF
    pdf = FPDF(format="A4")
    pdf.set_auto_page_break(False)
    draw_page2(pdf, sheets_data, args.report_id, args.report_date, red_count, orange_count)

    os.makedirs("output", exist_ok=True)
    output_path = os.path.join("output", f"{args.report_id}_Page2.pdf")
    pdf.output(output_path)

    print(f"✅ Page 2 created successfully: {output_path}")
