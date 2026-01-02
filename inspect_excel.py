import openpyxl
import pandas as pd

def inspect_file():
    path = "Revenue Rifai dec 2025.xlsx"
    try:
        wb = openpyxl.load_workbook(path, data_only=True)
        print(f"Sheets: {wb.sheetnames}")
        ws = wb.active
        
        ws = wb.active
        
        print("\n--- Scanning Row 1 & 2 for Headers (Cols 1-100) ---")
        for r in [1, 2, 3]:
            row_vals = []
            for c in range(1, 101): 
                val = ws.cell(row=r, column=c).value
                row_vals.append(str(val) if val else "")
            print(f"Row {r}: {row_vals}")

        print("\n--- Scanning Row 4 & 5 (Cols 60-100) ---")
        for r in [4, 5]:
            row_vals = []
            for c in range(60, 101):
                val = ws.cell(row=r, column=c).value
                row_vals.append(str(val) if val else "")
            print(f"Row {r}: {row_vals}")

    except Exception as e:
        print(f"Error: {e}")

if __name__ == "__main__":
    inspect_file()
