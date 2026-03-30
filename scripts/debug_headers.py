import openpyxl
import json
import sys

wb = openpyxl.load_workbook(sys.argv[1])
ws = wb.active
headers = [ws.cell(1, col).value for col in range(1, ws.max_column + 1)]
print(json.dumps(headers, ensure_ascii=False))
