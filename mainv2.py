from PyPDF2 import PdfMerger
import os
from datetime import datetime
import argparse
import sys

sys.path.append(os.path.abspath(os.path.join(os.path.dirname(__file__), '..')))

from pagespdf.p1 import generate_page1
from pagespdf.p2 import generate_page2
from pagespdf.p3 import generate_page3
from pagespdf.p4 import generate_page4
from utils.transpose import transpose_probiotic_data

OUTPUT_DIR = "output"
EXTRA_PDF = os.path.join("assets", "sovareportlastpages.pdf")
os.makedirs(OUTPUT_DIR, exist_ok=True)

def generate_full_report(report_id, excel_file):
    report_date = datetime.today().strftime("%d %B %Y")
    print("\n🚀 Starting full report generation...\n")

    print("📄 Generating Page 1..."); page1_path = generate_page1(excel_file, report_id, report_date)
    print("📄 Generating Page 2..."); page2_path = generate_page2(excel_file, report_id, report_date)
    print("📄 Generating Page 3..."); page3_path = generate_page3(excel_file, report_id, report_date)
    print("📄 Generating Page 4..."); page4_path = generate_page4(excel_file, report_id, report_date)

    merger = PdfMerger()
    for path in [page1_path, page2_path, page3_path, page4_path, EXTRA_PDF]:
        if os.path.exists(path):
            merger.append(path)
        else:
            print(f"⚠️ Missing file: {path}")

    final_path = os.path.join(OUTPUT_DIR, f"{report_id}_Final_Report.pdf")
    merger.write(final_path)
    merger.close()

    for p in [page1_path, page2_path, page3_path, page4_path]:
        if os.path.exists(p): os.remove(p)

    print(f"\n✅ Final report created:\n{final_path}\n🎉 All pages merged successfully!\n")

    # --- NEW STEP: Transpose Excel Data ---
    print("🔄 Transposing Probiotic Data...")
    try:
        # output transposed Excel file next to original
        output_excel = os.path.join(OUTPUT_DIR, f"{report_id}_strain_data.xlsx")
        transpose_probiotic_data(excel_file, output_excel)
        print(f"✅ Transposed Excel saved as: {output_excel}")
    except Exception as e:
        print(f"❌ Error while transposing data: {e}")

    return final_path


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--id", required=True, help="Report ID (e.g., SH305541)")
    parser.add_argument("--excel", required=True, help="Excel file path")
    args = parser.parse_args()
    generate_full_report(args.id, args.excel)
