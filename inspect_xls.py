import pandas as pd

file_path = 'c:/Users/88691/Desktop/0301/Fianl_Yield.xlsx'
try:
    xl = pd.ExcelFile(file_path)
    with open('info.txt', 'w', encoding='utf-8') as f:
        f.write(f"Sheets: {xl.sheet_names}\n\n")
        for s in xl.sheet_names:
            f.write(f"--- Sheet: {s} ---\n")
            df = xl.parse(s)
            f.write(f"Columns: {df.columns.tolist()}\n")
            f.write(f"Data Head:\n{df.head(2)}\n\n")
    print("info.txt created.")
except Exception as e:
    print(f"Error: {e}")
