import pandas as pd

# === STAGE 1: Print headers of all sheets ===
mapped_file_path = "C:/Users/FlorianDemir/Desktop/Desktop- August/Mapping/output/mapped_results_window_2025-01-01_12_20260105_170557.xlsx"
mapped_excel = pd.ExcelFile(mapped_file_path)

print("==== SHEET HEADERS ====\n")
for sheet_name in mapped_excel.sheet_names:
    df = mapped_excel.parse(sheet_name, nrows=1)
    print(f"Sheet name: {sheet_name}")
    for col in df.columns:
        print(col)
    print("\n")
