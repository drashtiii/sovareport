from fpdf import FPDF, HTMLMixin
import os
import argparse
from datetime import datetime
import sys
import pandas as pd

sys.path.append(os.path.abspath(os.path.join(os.path.dirname(__file__), '..')))
from utils.helper import safe_value, read_metadata, count_colors_from_excel

# --- Paths ---
PAGE2_IMG = os.path.join("assets", "sovareportpage3.png")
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
    pdf.image(PAGE2_IMG, x=0, y=0, w=210)
    pdf.set_text_color(0, 0, 0)

    # --- Header Fields ---
    pdf.set_font("Poppins", size=11.8)
    pdf.set_xy(44, 33.5)
    pdf.cell(0, 10, f"{report_id}")

    pdf.set_xy(118, 33.5)
    pdf.cell(0, 10, f"{report_date}")

    # --- Score Section (existing red/orange boxes) ---
    # pdf.set_xy(73.4, 71)
    # pdf.set_font("Poppins", style="B", size=17)
    # pdf.set_text_color(255, 49, 49)  # red
    # pdf.cell(0, 10, f"{red_count:02d}", ln=False)

    # pdf.set_xy(120, 71)
    # pdf.set_font("Poppins", style="B", size=17)
    # pdf.set_text_color(255, 145, 77)  # orange
    # pdf.cell(0, 10, f"{orange_count:02d}", ln=False)

    # --- Dynamic HTML line below score ---
    pdf.set_xy(20.3, 69)  # adjust Y position as needed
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


# --- Script Entry Point ---
if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Generate Page 3 of SOVA Report")
    parser.add_argument("--report_id", "--id", required=True, help="Report ID (e.g., SOVA001)")
    parser.add_argument("--report_date", "--d", default=datetime.today().strftime("%d %B %Y"), help="Report Date (default: today)")
    parser.add_argument("--excel", default=EXCEL_FILE, help="Excel file path (default: data/1.xlsx)")
    args = parser.parse_args()

    # Get counts from Excel
    red_count, orange_count = count_colors_from_excel(args.excel, SHEET_NAME)

    # Generate PDF
    pdf = PDF(format="A4")
    pdf.set_auto_page_break(False)
    draw_page3(pdf, red_count, orange_count, args.report_id, args.report_date)

    os.makedirs("output", exist_ok=True)
    output_path = os.path.join("output", f"{args.report_id}_Page3.pdf")
    pdf.output(output_path)

    print(f"✅ Page 3 created successfully: {output_path}")
    print(f"🔴 Red Count: {red_count}")
    print(f"🟠 Orange Count: {orange_count}")
