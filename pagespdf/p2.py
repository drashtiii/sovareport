from fpdf import FPDF
from PyPDF2 import PdfReader, PdfWriter
import os
import argparse
from datetime import datetime
from openpyxl.utils.datetime import from_excel 

import sys
sys.path.append(os.path.abspath(os.path.join(os.path.dirname(__file__), '..')))
from utils.helper import safe_value, read_metadata, count_colors_from_excel

# --- Paths ---
TEMPLATE_PDF = os.path.join("assets", "page2.pdf") 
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
    pdf.set_text_color(0, 0, 0)

    # --- Header Fields ---
    pdf.set_font("Poppins", size=11)
    pdf.set_xy(52, 44); pdf.cell(0, 10, f"{name}")
    pdf.set_xy(52, 50); pdf.cell(0, 10, f"{gender}")
    pdf.set_xy(52, 56); pdf.cell(0, 10, f"{age}")
    pdf.set_xy(132, 44); pdf.cell(0, 10, f"{email}")
    pdf.set_xy(132, 50); pdf.cell(0, 10, f"{report_id}")
    pdf.set_xy(132, 56); pdf.cell(0, 10, f"{report_date}")

    # --- Greeting Section ---
    pdf.set_xy(37, 78.4)
    pdf.set_font("Poppins", style="BI", size=16)
    pdf.set_text_color(12, 192, 223)
    pdf.cell(0, 10, f" {first_name}!", ln=True)

    # --- Score Section (sum of Red + Orange) ---
    total_score = red_count + orange_count
    pdf.set_xy(23, 167.8)
    pdf.set_font("Poppins", style="BI", size=46)
    pdf.set_text_color(255, 49, 49)
    pdf.cell(0, 10, f"{total_score:02d}", ln=False)


# --- Merge overlay + template ---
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

def generate_page2(excel_file, report_id, report_date):
    from utils.helper import read_metadata, count_colors_from_excel
    from PyPDF2 import PdfReader, PdfWriter
    import os

    SHEET_NAME = "Metadata_all"
    TEMPLATE_PDF = os.path.join("assets", "page2.pdf")
    SHEET_PROBIOTIC = "Probiotic_Colours"
    OUTPUT_DIR = "output"
    os.makedirs(OUTPUT_DIR, exist_ok=True)

    sheets_data = {SHEET_NAME: read_metadata(excel_file, SHEET_NAME)}
    red_count, orange_count = count_colors_from_excel(excel_file, SHEET_PROBIOTIC)

    pdf = FPDF(format="A4")
    pdf.set_auto_page_break(False)
    draw_page2(pdf, sheets_data, report_id, report_date, red_count, orange_count)
    overlay_path = os.path.join(OUTPUT_DIR, f"{report_id}_overlay.pdf")
    final_path = os.path.join(OUTPUT_DIR, f"{report_id}_Page2.pdf")
    pdf.output(overlay_path)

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
    print(f"✅ Page 2 created successfully with PDF background: {final_path}")
    return final_path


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

    # Generate overlay PDF
    pdf = FPDF(format="A4")
    pdf.set_auto_page_break(False)
    draw_page2(pdf, sheets_data, args.report_id, args.report_date, red_count, orange_count)

    os.makedirs("output", exist_ok=True)
    overlay_path = os.path.join("output", f"{args.report_id}_overlay.pdf")
    final_output = os.path.join("output", f"{args.report_id}_Page2.pdf")

    pdf.output(overlay_path)

    # Merge overlay with background template
    merge_with_template(TEMPLATE_PDF, overlay_path, final_output)

    # --- Auto-delete overlay file ---
    for p in [overlay_path]:
        if os.path.exists(p):
            os.remove(p)

    print(f"✅ Page 2 created successfully with PDF background: {final_output}")
