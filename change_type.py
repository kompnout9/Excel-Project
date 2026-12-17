import os
import numpy as np
import pandas as pd
import win32com.client as win32


file_path = os.path.abspath("Project.xlsx")
sheet_name = "Data"  
df = pd.read_excel(file_path, sheet_name=sheet_name, header=None)
target_col_indices = [9, 10]
start_row_idx = 1
excel = win32.Dispatch("Excel.Application")
excel.Visible = False  
excel.DisplayAlerts = False  
try:
  wb = excel.Workbooks.Open(file_path)
  ws = wb.Sheets(sheet_name)

  for col_idx in target_col_indices:
    col_series = df.iloc[start_row_idx:, col_idx]
    extracted = col_series.astype(str).str.extract(r"(\d+)")[0]
    numeric_values = pd.to_numeric(extracted, errors="coerce").to_numpy()
    excel_col = col_idx + 1
    col_data = [
        (None,) if np.isnan(val) else (int(val),) for val in numeric_values
    ]

    if col_data:
      end_excel_row = start_row_idx + len(col_data)
      cell_range = ws.Range(
          ws.Cells(start_row_idx + 1, excel_col),
          ws.Cells(end_excel_row, excel_col),
      )
      cell_range.Value = col_data
      cell_range.NumberFormat = "0"

  
  wb.Save()
  wb.Close()
finally:
  excel.Quit()

print("No error")