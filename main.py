from fpdf import FPDF
from PyPDF2 import PdfMerger
import os
from datetime import datetime
import argparse
import sys

# Allow imports from parent dir
sys.path.append(os.path.abspath(os.path.join(os.path.dirname(__file__), '..')))

# --- Import your existing modules ---
from pages.page1 import draw_page1, SHEET_NAME as PAGE1_SHEET
from pages.page2 import draw_page2 as draw_page2_func, SHEET_NAME as PAGE2_SHEET
from pages.page3 import (
    count_colors_from_excel,
    draw_page3 as draw_page3_func,
    SHEET_NAME as PAGE3_SHEET,
)
from pages.page4_v2 import generate_page4
from utils.helper import read_metadata, safe_value, count_colors_from_excel

# --- Paths ---
EXCEL_FILE = "data/1.xlsx"
OUTPUT_DIR = "output"
EXTRA_PDF = os.path.join("assets", "sovareportlastpages.pdf")
os.makedirs(OUTPUT_DIR, exist_ok=True)


def generate_full_report(report_id: str, excel_file: str = EXCEL_FILE):
    """
    Generate all 4 pages of the SOVA Report and merge them into a single PDF.
    """
    report_date = datetime.today().strftime("%d %B %Y")

    print("\n🚀 Starting full report generation...\n")

    # --- PAGE 1 ---
    print("📄 Generating Page 1...")
    sheets_data = {PAGE1_SHEET: read_metadata(excel_file, PAGE1_SHEET)}
    pdf1 = FPDF(format="A4")
    pdf1.set_auto_page_break(False)
    draw_page1(pdf1, sheets_data, report_id)
    page1_path = os.path.join(OUTPUT_DIR, f"{report_id}_Page1.pdf")
    pdf1.output(page1_path)

    # --- PAGE 2 ---
    print("📄 Generating Page 2...")
    sheets_data = {PAGE2_SHEET: read_metadata(excel_file, PAGE2_SHEET)}
    
    # Get color counts (shared helper)
    red_count, orange_count = count_colors_from_excel(excel_file, "Probiotic_Colours")
    
    pdf2 = FPDF(format="A4")
    pdf2.set_auto_page_break(False)
    draw_page2_func(pdf2, sheets_data, report_id, report_date, red_count, orange_count)
    page2_path = os.path.join(OUTPUT_DIR, f"{report_id}_Page2.pdf")
    pdf2.output(page2_path)

    # --- PAGE 3 ---
    print("📄 Generating Page 3...")
    red_count, orange_count = count_colors_from_excel(excel_file, PAGE3_SHEET)
    pdf3 = FPDF(format="A4")
    pdf3.set_auto_page_break(False)
    draw_page3_func(pdf3, red_count, orange_count, report_id, report_date)
    page3_path = os.path.join(OUTPUT_DIR, f"{report_id}_Page3.pdf")
    pdf3.output(page3_path)

    # --- PAGE 4 ---
    print("📄 Generating Page 4...")
    generate_page4(excel_file, report_id, report_date)
    page4_path = os.path.join(OUTPUT_DIR, f"{report_id}_Page4_v2.pdf")

    # --- MERGE ALL ---
    print("\n🔗 Merging all pages into one PDF...")
    
    merger = PdfMerger()
    pages_to_merge = [page1_path, page2_path, page3_path, page4_path]
    
    # Include your extra PDF at the end if available
    if os.path.exists(EXTRA_PDF):
        pages_to_merge.append(EXTRA_PDF)
    
    for path in pages_to_merge:
        if os.path.exists(path):
            merger.append(path)
        else:    
                print(f"⚠️ Skipping missing file: {path}")

    final_path = os.path.join(OUTPUT_DIR, f"{report_id}_Final_Report.pdf")
    merger.write(final_path)
    merger.close()

    # --- CLEAN UP (optional) ---
    for p in [page1_path, page2_path, page3_path, page4_path]:
        if os.path.exists(p):
            os.remove(p)

    print(f"\n✅ Successfully created final report:\n{final_path}\n")
    print("🎉 All pages merged successfully!\n")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Generate full SOVA PDF report")
    parser.add_argument("--report_id", "--id", required=True, help="Report ID (e.g., MRC12345)")
    parser.add_argument("--report_date", "--d", default=datetime.today().strftime("%d %B %Y"), help="Report Date (default: today)")
    parser.add_argument("--excel", default=EXCEL_FILE, help="Path to Excel file (default: data/1.xlsx)")
    args = parser.parse_args()

    generate_full_report(args.report_id, args.excel)
