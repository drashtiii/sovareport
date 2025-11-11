import pandas as pd
from openpyxl import load_workbook

def transpose_probiotic_data(input_file, output_file):
    sheet_name = "Probiotic_Requirements"

    try:
        # Load Excel and check if the sheet exists
        xls = pd.ExcelFile(input_file)
        if sheet_name not in xls.sheet_names:
            print(f'❌ Sheet "{sheet_name}" not found in {input_file}')
            return

        # Read the sheet as raw data (no header)
        df = pd.read_excel(input_file, sheet_name=sheet_name, header=None)

        # Function to convert ✓ → True, else False
        def convert_value(v):
            if isinstance(v, str) and v.strip() == "✓":
                return True
            return v  # keep as-is for names or headers

        # Apply conversion to all cells
        converted = df.applymap(convert_value)

        # Keep first column as-is (probiotic names), 
        # and avoid converting the word 'Requirement'
        for col in converted.columns[1:]:
            converted[col] = converted[col].apply(
                lambda x: x if x == "Requirement" else (True if x is True else False)
            )

        # Transpose the data
        transposed = converted.T

        # Write the transposed data to a new Excel file
        with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
            transposed.to_excel(writer, sheet_name="strain-data", header=False, index=False)

        print(f"✅ strain-data saved to: {output_file}")

    except Exception as e:
        print(f"❌ Error processing file: {e}")
