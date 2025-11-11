from fpdf import FPDF, HTMLMixin
from PyPDF2 import PdfReader, PdfWriter
import os
import argparse
from datetime import datetime
import sys
import pandas as pd

sys.path.append(os.path.abspath(os.path.join(os.path.dirname(__file__), '..')))
from utils.helper import safe_value, read_metadata, count_colors_from_excel

# --- Paths ---
TEMPLATE_PDF = os.path.join("assets", "page3.pdf")  
EXCEL_FILE = "data/1.xlsx"
SHEET_NAME = "Probiotic_Colours"

# --- PDF Class supporting HTML ---
class PDF(FPDF, HTMLMixin):
    pass

# --- Draw Page 3 ---
def draw_page3(pdf: PDF, red_count: int, orange_count: int, report_id: str, report_date: str):
    # --- Fonts ---
    pdf.add_font("Poppins", "", "assets/fonts/Poppins-Regular.ttf", uni=True)
    pdf.add_font("Poppins", "B", "assets/fonts/Poppins-Bold.ttf", uni=True)
    pdf.add_font("Poppins", "I", "assets/fonts/Poppins-Italic.ttf", uni=True)
    pdf.add_font("Poppins", "BI", "assets/fonts/Poppins-SemiBold.ttf", uni=True)

    # --- Page Setup ---
    pdf.add_page()
    pdf.set_text_color(0, 0, 0)

    # --- Header Fields ---
    pdf.set_font("Poppins", size=11.8)
    pdf.set_xy(44, 31)
    pdf.cell(0, 10, f"{report_id}")

    pdf.set_xy(118, 31)
    pdf.cell(0, 10, f"{report_date}")

    # --- Dynamic HTML line below score ---
    pdf.set_xy(20.3, 66.7)
    html = f"""
    <p align="left">
    <font color="#273239" size="16">
        We have identified 
        <b><font color="#FF3131" size="16">{red_count:02d}</font></b> missing and 
        <b><font color="#FF914D" size="16">{orange_count:02d}</font></b> severely deficient 
        probiotics in your body.
    </font>
    </p>
    """
    pdf.set_font("Poppins", size=12)
    pdf.write_html(html)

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

def generate_page3(excel_file, report_id, report_date):
    from utils.helper import count_colors_from_excel
    from PyPDF2 import PdfReader, PdfWriter
    import os

    SHEET_NAME = "Probiotic_Colours"
    TEMPLATE_PDF = os.path.join("assets", "page3.pdf")
    OUTPUT_DIR = "output"
    os.makedirs(OUTPUT_DIR, exist_ok=True)

    red_count, orange_count = count_colors_from_excel(excel_file, SHEET_NAME)

    pdf = FPDF(format="A4")
    pdf.set_auto_page_break(False)
    draw_page3(pdf, red_count, orange_count, report_id, report_date)
    overlay_path = os.path.join(OUTPUT_DIR, f"{report_id}_overlay.pdf")
    final_path = os.path.join(OUTPUT_DIR, f"{report_id}_Page3.pdf")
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
    print(f"✅ Page 3 created successfully with PDF background: {final_path}")
    return final_path


# --- Script Entry Point ---
if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Generate Page 3 of SOVA Report")
    parser.add_argument("--report_id", "--id", required=True, help="Report ID (e.g., SOVA001)")
    parser.add_argument("--report_date", "--d", default=datetime.today().strftime("%d %B %Y"),
                        help="Report Date (default: today)")
    parser.add_argument("--excel", default=EXCEL_FILE, help="Excel file path (default: data/1.xlsx)")
    args = parser.parse_args()

    # Get counts from Excel
    red_count, orange_count = count_colors_from_excel(args.excel, SHEET_NAME)

    # Generate overlay PDF
    pdf = PDF(format="A4")
    pdf.set_auto_page_break(False)
    draw_page3(pdf, red_count, orange_count, args.report_id, args.report_date)

    os.makedirs("output", exist_ok=True)
    overlay_path = os.path.join("output", f"{args.report_id}_overlay.pdf")
    final_output = os.path.join("output", f"{args.report_id}_Page3.pdf")

    pdf.output(overlay_path)

    # Merge overlay with background template
    merge_with_template(TEMPLATE_PDF, overlay_path, final_output)

    # --- Auto-delete overlay file ---
    for p in [overlay_path]:
        if os.path.exists(p):
            os.remove(p)

    print(f"✅ Page 3 created successfully with PDF background: {final_output}")
    print(f"🔴 Red Count: {red_count}")
    print(f"🟠 Orange Count: {orange_count}")
