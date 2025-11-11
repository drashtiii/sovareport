import pandas as pd
import zipfile
import tempfile


# --- Safe text value ---
def safe_value(v):
    """Ensure clean, readable text (replace None/NaN/blank with '-')"""
    if pd.isna(v) or v is None or str(v).strip() == "":
        return "-"
    return str(v).strip()

# --- Universal Excel Reader with Repair ---
def read_metadata(filepath, sheet_name):
    """Safely read Excel sheet; auto-repair corrupt workbook.xml if needed."""
    try:
        df = pd.read_excel(filepath, sheet_name=sheet_name, header=None, usecols="A:B")
    except Exception as e:
        print("⚠️ Corrupted Excel detected — attempting deep repair...")
        print(f"   Details: {e}")

        # Attempt deep repair using zipfile patching
        with zipfile.ZipFile(filepath, 'r') as zin:
            with tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx") as tmp:
                with zipfile.ZipFile(tmp.name, 'w') as zout:
                    for item in zin.infolist():
                        data = zin.read(item.filename)
                        if item.filename == "xl/workbook.xml":
                            text = data.decode('utf-8', errors='ignore')
                            text = text.replace('xWindow=""', 'xWindow="0"')
                            text = text.replace('yWindow=""', 'yWindow="0"')
                            text = text.replace('windowWidth=""', 'windowWidth="0"')
                            text = text.replace('windowHeight=""', 'windowHeight="0"')
                            data = text.encode('utf-8')
                        zout.writestr(item, data)
                repaired_path = tmp.name
        print(f"   ✅ Deep repair successful: {repaired_path}")
        df = pd.read_excel(repaired_path, sheet_name=sheet_name, header=None, usecols="A:B")

    df.columns = ["Question", "Answer"]
    df = df.dropna(subset=["Question"]).reset_index(drop=True)
    return {str(q).strip(): str(a).strip() for q, a in zip(df["Question"], df["Answer"])}

import pandas as pd

def count_colors_from_excel(excel_path: str, sheet_name: str):
    """
    Reads an Excel sheet and counts the number of rows
    where the 'colour' or 'color' column equals 'red' and 'orange'.

    Returns:
        tuple: (red_count, orange_count)
    """
    # Load Excel sheet
    df = pd.read_excel(excel_path, sheet_name=sheet_name)

    # Normalize column names
    df.columns = [str(c).strip().lower() for c in df.columns]

    # Try to find the color column under various common spellings
    possible_names = ["colour", "colours", "color", "colors"]
    color_col = None
    for name in possible_names:
        if name in df.columns:
            color_col = name
            break

    if color_col is None:
        raise ValueError("❌ The sheet must contain a 'colour' or 'color' column.")

    # Normalize values
    df[color_col] = df[color_col].astype(str).str.lower().str.strip()

    # Count color occurrences
    red_count = (df[color_col] == "red").sum()
    orange_count = (df[color_col] == "orange").sum()

    return red_count, orange_count


from PyPDF2 import PdfReader, PdfWriter

def overlay_pdf(background_pdf, content_pdf, output_pdf):
    from PyPDF2 import PdfReader, PdfWriter
    bg = PdfReader(background_pdf)
    fg = PdfReader(content_pdf)
    writer = PdfWriter()

    page = bg.pages[0]
    page.merge_page(fg.pages[0])  # puts content (fg) ON TOP of background (bg)
    writer.add_page(page)

    with open(output_pdf, "wb") as f:
        writer.write(f)
