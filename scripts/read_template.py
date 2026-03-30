import openpyxl
import sys

wb = openpyxl.load_workbook(sys.argv[1], data_only=True)
ws = wb.active
headers = [ws.cell(1, col).value for col in range(1, ws.max_column + 1)]
print(f"Headers: {headers}")
print(f"Rows: {ws.max_row}")
print(f"Columns: {ws.max_column}")
