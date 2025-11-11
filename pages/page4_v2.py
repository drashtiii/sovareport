from fpdf import FPDF
import pandas as pd
from datetime import datetime
import os, sys

# --- File paths ---
PAGE_IMG = os.path.join("assets", "sovareportpage4.png")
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
    "Others": (153, 153, 153)                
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
    def header(self):
        """Optional header setup (background image if needed)"""
        self.image(PAGE_IMG, x=0, y=0, w=210)

    def draw_header(self, x, y):
        """Draw table header with diagonal divider"""
        self.set_draw_color(23, 23, 23)
        self.set_fill_color(210, 210, 210)
        self.set_line_width(0.6)
        self.rect(x, y, TABLE_WIDTH, ROW_HEIGHT, "DF")

        # Diagonal line
        self.set_line_width(0.6)
        self.line(x + TABLE_WIDTH / 2 - 2, y + ROW_HEIGHT, x + TABLE_WIDTH / 2, y)

        # Header text
        self.set_font("Poppins", style="BI", size=7)
        self.set_text_color(23, 23, 23)
        self.text(x + 4, y + 5, "PROBIOTICS")
        self.text(x + COL1_WIDTH - 15, y + 5, "RECOMMENDATION")


        return y + ROW_HEIGHT

    def draw_section_title(self, x, y, title, color_rgb, opacity=0.1, icon_path=None):
        """Draw colored section title row with transparency using fpdf2 local_context"""
        r, g, b = color_rgb
    
        # --- Transparent colored background ---
        with self.local_context(fill_opacity=opacity, stroke_opacity=opacity):
            self.set_fill_color(r, g, b)
            self.set_draw_color(r, g, b)
            self.rect(x, y, TABLE_WIDTH, ROW_HEIGHT, "FD")

            # --- Add bold black border ---
        self.set_draw_color(0, 0, 0)  
        self.set_line_width(0.2)      
        self.rect(x, y, TABLE_WIDTH, ROW_HEIGHT, "D")
        
    
        # --- Title text (fully opaque) ---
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

        # Probiotic text (single line, no wrap)
        self.set_font("PoppinsMI", style ="", size=7)
        self.set_text_color(0, 0, 0)
        self.set_xy(x + 0.8, y + 2)
        text_width = COL1_WIDTH - 4
        self.cell(text_width, 3.5, name, ln=0, align="L")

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


# --- MAIN FUNCTION ---
def generate_page4(excel_file, report_id, report_date):
    # Load Excel
    df = pd.read_excel(excel_file, sheet_name=SHEET_PROBIOTICS_SCORING)
    df = df.fillna("")
    # normalize column headers: strip, lowercase, collapse multiple spaces
    df.columns = df.columns.str.strip().str.lower().str.replace(r'\s+', ' ', regex=True)

    # --- Flexible column detection ---
    def find_column(df, possible_names):
        for name in possible_names:
            if name in df.columns:
                return name
        return None

    probiotic_col = find_column(df, ["probiotics", "list of probiotics", "probiotic", "bacteria", "name"])
    color_col = find_column(df, ["colour", "colours", "color", "colors"])

    # Debug helper: uncomment if you need to inspect columns
    # print("DEBUG: df.columns ->", df.columns.tolist())
    # print("DEBUG: probiotic_col", probiotic_col, "color_col", color_col)

    if not probiotic_col:
        raise ValueError("❌ The sheet must contain a 'probiotics' or similar column (e.g. 'List of Probiotics').")
    if not color_col:
        raise ValueError("❌ The sheet must contain a 'colour' or similar column (e.g. 'Colours').")

    # Rename to canonical names for the rest of the code
    df = df.rename(columns={probiotic_col: "probiotics", color_col: "colour"})

    # Assign groups
    df["Group"] = df["probiotics"].apply(auto_assign_group)

    # Normalize colours values and handle blanks
    df["colour"] = df["colour"].astype(str).str.lower().str.strip()
    df.loc[df["colour"] == "", "colour"] = "unknown"

    # Sort by custom group order + color severity (with fallback priority)
    df["Group"] = pd.Categorical(df["Group"], categories=GROUP_ORDER, ordered=True)
    # Map color to numeric priority; fallback to large number so unknowns go last
    df["color_order"] = df["colour"].map(COLOR_PRIORITY).fillna(999).astype(int)
    df = (
        df.sort_values(
            by=["Group", "color_order", "probiotics"],
            ascending=[True, True, True],
            key=lambda col: col.str.lower() if col.dtype == "object" else col
        )
        .reset_index(drop=True)
    )

    # Initialize PDF
    pdf = PDF(format="A4")
    pdf.set_auto_page_break(False)
    pdf.add_page()

    pdf.add_font("Poppins", "", "assets/fonts/Poppins-Regular.ttf", uni=True)
    pdf.add_font("Poppins", "B", "assets/fonts/Poppins-Bold.ttf", uni=True)
    pdf.add_font("Poppins", "I", "assets/fonts/Poppins-Italic.ttf", uni=True)
    pdf.add_font("Poppins", "BI", "assets/fonts/Poppins-SemiBold.ttf", uni=True)
    pdf.add_font("PoppinsMI", "", "assets/fonts/Poppins-MediumItalic.ttf", uni=True)

    # Header info
    pdf.set_font("Poppins", size=11.8)
    pdf.set_text_color(0, 0, 0)
    pdf.text(46, 25, str(report_id))
    pdf.text(120, 25, str(report_date))

    # Layout logic (two-column flow)
    x = LEFT_X
    y = START_Y
    pdf.draw_header(x, y)
    y += ROW_HEIGHT

    for group_name in GROUP_ORDER:
        group_df = df[df["Group"] == group_name]
        if group_df.empty:
            continue

        # handle page/column breaks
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

            # If colour is unknown, pass a default visual key (e.g. "green") or handle accordingly
            color_key = row.get("colour", "unknown")
            if color_key not in COLOR_PRIORITY:
                # you can choose a fallback icon or skip the icon
                color_key = "green"
            y = pdf.draw_data_row(x, y, row["probiotics"], color_key)

    # Save
    os.makedirs("output", exist_ok=True)
    output_path = os.path.join("output", f"{report_id}_Page4_v2.pdf")
    pdf.output(output_path)
    print(f"✅ Page 4 generated successfully: {output_path}")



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
