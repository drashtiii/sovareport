from fpdf import FPDF
from PyPDF2 import PdfReader, PdfWriter
import pandas as pd
from datetime import datetime
import os, sys

# --- File paths ---
TEMPLATE_PDF = os.path.join("assets", "page4.pdf")  
ICON_PATHS = {
    "red": "assets/icons/red.png",
    "orange": "assets/icons/orange.png",
    "yellow": "assets/icons/yellow.png",
    "green": "assets/icons/green.png",
}
EXCEL_FILE = "data/1.xlsx"
SHEET_PROBIOTICS_SCORING = "Probiotic_Colours"

# --- Color map for section headers ---
GROUP_COLORS = {
    "Lactic Acid Bacteria": (52, 200, 129),
    "Bifidobacterium": (69, 186, 253),
    "Probiotic Yeasts": (221, 189, 52),
    "Bacilli": (250, 124, 201),
    "Others": (153, 153, 153),
}

# --- Color priority for sorting ---
COLOR_PRIORITY = {"red": 1, "orange": 2, "yellow": 3, "green": 4}

# --- Custom group order ---
GROUP_ORDER = [
    "Lactic Acid Bacteria",
    "Bifidobacterium",
    "Probiotic Yeasts",
    "Bacilli",
    "Others"
]

GROUP_ICON_PATHS = {
    "Lactic Acid Bacteria": "assets/icons/lac.png",
    "Bifidobacterium": "assets/icons/bifi.png",
    "Probiotic Yeasts": "assets/icons/pro.png",
    "Bacilli": "assets/icons/bac.png"
}


def auto_assign_group(probiotic_name):
    """Automatically assign group based on probiotic name"""
    name = probiotic_name.lower()
    if name.startswith(("lacto", "strepto")):
        return "Lactic Acid Bacteria"
    elif name.startswith("bifido"):
        return "Bifidobacterium"
    elif name.startswith("saccharo"):
        return "Probiotic Yeasts"
    elif name.startswith("bacillus"):
        return "Bacilli"
    else:
        return "Others"


# --- PDF Class ---
class PDF(FPDF):
    """Custom PDF class for layout rendering"""

    def draw_header(self, x, y):
        """Draw table header with diagonal divider"""
        self.set_draw_color(23, 23, 23)
        self.set_fill_color(210, 210, 210)
        self.set_line_width(0.6)
        self.rect(x, y, TABLE_WIDTH, ROW_HEIGHT, "DF")

        # Diagonal line
        self.line(x + TABLE_WIDTH / 2 - 2, y + ROW_HEIGHT, x + TABLE_WIDTH / 2, y)

        # Header text
        self.set_font("Poppins", style="BI", size=7)
        self.set_text_color(23, 23, 23)
        self.text(x + 4, y + 5, "PROBIOTICS")
        self.text(x + COL1_WIDTH - 15, y + 5, "RECOMMENDATION")

        return y + ROW_HEIGHT

    def draw_section_title(self, x, y, title, color_rgb, opacity=0.1, icon_path=None):
        """Draw colored section title row"""
        r, g, b = color_rgb
        with self.local_context(fill_opacity=opacity, stroke_opacity=opacity):
            self.set_fill_color(r, g, b)
            self.set_draw_color(r, g, b)
            self.rect(x, y, TABLE_WIDTH, ROW_HEIGHT, "FD")

        self.set_draw_color(0, 0, 0)
        self.set_line_width(0.2)
        self.rect(x, y, TABLE_WIDTH, ROW_HEIGHT, "D")

        self.set_text_color(r, g, b)
        self.set_font("Poppins", style="BI", size=11.6)
        text_y = y + (ROW_HEIGHT / 2) + 2
        self.text(x + 2, text_y, title.upper())

        if icon_path and os.path.exists(icon_path):
            icon_size = 6
            text_width = self.get_string_width(title.upper())
            icon_x = x + 2 + text_width + 3
            icon_y = y + (ROW_HEIGHT - icon_size) / 2
            self.image(icon_path, x=icon_x, y=icon_y, w=icon_size, h=icon_size)

        return y + ROW_HEIGHT

    def draw_data_row(self, x, y, name, color_key):
        """Draw a single probiotic row with name + icon"""
        self.set_draw_color(0, 0, 0)
        self.set_fill_color(255, 255, 255)
        self.rect(x, y, TABLE_WIDTH, ROW_HEIGHT, "D")

        # Vertical divider
        self.line(x + COL1_WIDTH, y, x + COL1_WIDTH, y + ROW_HEIGHT)

        # Probiotic text
        self.set_font("PoppinsMI", style="", size=7)
        self.set_text_color(0, 0, 0)
        self.set_xy(x + 0.8, y + 2)
        self.cell(COL1_WIDTH - 4, 3.5, name, ln=0, align="L")

        # Color circle icon
        icon_path = ICON_PATHS.get(color_key.lower())
        if icon_path and os.path.exists(icon_path):
            self.image(icon_path, x=x + COL1_WIDTH + (COL2_WIDTH / 2) - 4, y=y + 1, w=9, h=6)

        return y + ROW_HEIGHT


# --- Layout constants ---
START_Y = 50
END_Y = 220
LEFT_X = 20
RIGHT_X = 115
TABLE_WIDTH = 69
ROW_HEIGHT = 8
COL1_WIDTH = 57
COL2_WIDTH = TABLE_WIDTH - COL1_WIDTH


# --- Function to merge overlay and background ---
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


# --- MAIN FUNCTION ---
# --- MAIN FUNCTION ---
def generate_page4(excel_file, report_id, report_date):
    # Load Excel
    df = pd.read_excel(excel_file, sheet_name=SHEET_PROBIOTICS_SCORING)
    df = df.fillna("")
    df.columns = df.columns.str.strip().str.lower().str.replace(r'\s+', ' ', regex=True)

    def find_column(df, possible_names):
        for name in possible_names:
            if name in df.columns:
                return name
        return None

    probiotic_col = find_column(df, ["probiotics", "list of probiotics", "probiotic", "bacteria", "name"])
    color_col = find_column(df, ["colour", "colours", "color", "colors"])

    if not probiotic_col or not color_col:
        raise ValueError("❌ Excel sheet missing required columns for Probiotics or Colour.")

    # Normalize and group
    df = df.rename(columns={probiotic_col: "probiotics", color_col: "colour"})
    df["Group"] = df["probiotics"].apply(auto_assign_group)
    df["colour"] = df["colour"].astype(str).str.lower().str.strip().replace("", "unknown")

    df["Group"] = pd.Categorical(df["Group"], categories=GROUP_ORDER, ordered=True)
    df["color_order"] = df["colour"].map(COLOR_PRIORITY).fillna(999).astype(int)
    df = df.sort_values(by=["Group", "color_order", "probiotics"]).reset_index(drop=True)

    # --- Create Overlay PDF ---
    pdf = PDF(format="A4")
    pdf.set_auto_page_break(False)
    pdf.add_page()

    # Fonts
    pdf.add_font("Poppins", "", "assets/fonts/Poppins-Regular.ttf", uni=True)
    pdf.add_font("Poppins", "B", "assets/fonts/Poppins-Bold.ttf", uni=True)
    pdf.add_font("Poppins", "I", "assets/fonts/Poppins-Italic.ttf", uni=True)
    pdf.add_font("Poppins", "BI", "assets/fonts/Poppins-SemiBold.ttf", uni=True)
    pdf.add_font("PoppinsMI", "", "assets/fonts/Poppins-MediumItalic.ttf", uni=True)

    # --- Header Info ---
    pdf.set_font("Poppins", size=11.8)
    pdf.set_text_color(0, 0, 0)
    pdf.text(46, 22.2, str(report_id))
    pdf.text(120, 22.2, str(report_date))

    # --- Layout Logic ---
    x, y = LEFT_X, START_Y
    pdf.draw_header(x, y)
    y += ROW_HEIGHT

    for group_name in GROUP_ORDER:
        group_df = df[df["Group"] == group_name]
        if group_df.empty:
            continue

        # Handle column and page breaks
        if y + ROW_HEIGHT > END_Y:
            if x == LEFT_X:
                x = RIGHT_X
                y = START_Y
                pdf.draw_header(x, y)
                y += ROW_HEIGHT
            else:
                pdf.add_page()
                x = LEFT_X
                y = START_Y
                pdf.draw_header(x, y)
                y += ROW_HEIGHT

        group_color = GROUP_COLORS.get(group_name, (153, 153, 153))
        group_icon = GROUP_ICON_PATHS.get(group_name)
        y = pdf.draw_section_title(x, y, group_name, group_color, opacity=0.2, icon_path=group_icon)

        for _, row in group_df.iterrows():
            if y + ROW_HEIGHT > END_Y:
                if x == LEFT_X:
                    x = RIGHT_X
                    y = START_Y
                    pdf.draw_header(x, y)
                    y += ROW_HEIGHT
                else:
                    pdf.add_page()
                    x = LEFT_X
                    y = START_Y
                    pdf.draw_header(x, y)
                    y += ROW_HEIGHT
                y = pdf.draw_section_title(x, y, group_name, group_color, opacity=0.2, icon_path=group_icon)

            color_key = row.get("colour", "green")
            if color_key not in COLOR_PRIORITY:
                color_key = "green"
            y = pdf.draw_data_row(x, y, row["probiotics"], color_key)

    # --- Merge with background template ---
    os.makedirs("output", exist_ok=True)
    overlay_path = os.path.join("output", f"{report_id}_overlay.pdf")
    final_output = os.path.join("output", f"{report_id}_Page4.pdf")

    pdf.output(overlay_path)
    merge_with_template(TEMPLATE_PDF, overlay_path, final_output)

    # --- Delete temporary overlay file ---
    if os.path.exists(overlay_path):
        os.remove(overlay_path)

    print(f"✅ Page 4 generated successfully with PDF background: {final_output}")
    return final_output  # ✅ Important: return the path



# --- CLI entry point ---
if __name__ == "__main__":
    import argparse

    parser = argparse.ArgumentParser(description="Generate Page 4 of SOVA Report")
    parser.add_argument("--excel", required=True, help="Path to Excel file (e.g., data/1.xlsx)")
    parser.add_argument("--report_id", "--id", required=True, help="Report ID (e.g., MRC12345)")
    parser.add_argument("--report_date", default=datetime.today().strftime("%d %B %Y"),
                        help="Report Date (default: today)")
    args = parser.parse_args()

    generate_page4(args.excel, args.report_id, args.report_date)
