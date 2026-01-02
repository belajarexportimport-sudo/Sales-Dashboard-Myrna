import openpyxl
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter
import random

def create_dummy_excel():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sales Data"

    # Define headers
    months = ["Jan 2025", "Feb 2025", "Mar 2025", "Apr 2025", "May 2025", "Jun 2025", 
              "Jul 2025", "Aug 2025", "Sep 2025", "Oct 2025", "Nov 2025", "Dec 2025"]
    metrics = ["Revenue", "GP", "Pcs", "Weight"]
    
    # Row 1: Main Headers
    ws["A1"] = "Principle"
    ws["B1"] = "Customer Name"
    ws.merge_cells("A1:A2")
    ws.merge_cells("B1:B2")

    # Style Main Headers
    for cell in ["A1", "B1"]:
        ws[cell].alignment = Alignment(horizontal="center", vertical="center")
        ws[cell].font = Font(bold=True)

    col_idx = 3
    for month in months:
        start_col = col_idx
        end_col = col_idx + 3
        
        # Merge 4 cells for the Month
        cell = ws.cell(row=1, column=start_col)
        cell.value = month
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.font = Font(bold=True)
        ws.merge_cells(start_row=1, start_column=start_col, end_row=1, end_column=end_col)

        # Row 2: Metrics
        for i, metric in enumerate(metrics):
            cell = ws.cell(row=2, column=start_col + i)
            cell.value = metric
            cell.font = Font(bold=True)
            cell.alignment = Alignment(horizontal="center")
        
        col_idx += 4

    # Dummy Data
    principles = ["UPS", "SF", "FedEx", "DHL", "LionAir"]
    customers = ["PT. Maju Jaya", "CV. Abadi", "PT. Indo Makmur", "Global Tech", "Alpha Corp"]

    for row_num in range(3, 10): # Generate 7 rows of data
        ws.cell(row=row_num, column=1, value=random.choice(principles))
        ws.cell(row=row_num, column=2, value=random.choice(customers))
        
        col_idx = 3
        for _ in months:
            # Rev
            ws.cell(row=row_num, column=col_idx, value=random.randint(10000000, 50000000)) 
            # GP
            ws.cell(row=row_num, column=col_idx+1, value=random.randint(1000000, 5000000))
            # Pcs
            ws.cell(row=row_num, column=col_idx+2, value=random.randint(10, 500))
            # Weight
            ws.cell(row=row_num, column=col_idx+3, value=random.randint(50, 1000))
            col_idx += 4

    wb.save("dummy_sales_data.xlsx")
    print("Created dummy_sales_data.xlsx")

if __name__ == "__main__":
    create_dummy_excel()
