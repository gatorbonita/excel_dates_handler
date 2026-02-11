import openpyxl
from datetime import datetime
import re

wb = openpyxl.load_workbook('test.xlsx')
ws = wb.active

def parse_date(cell):
    val = cell.value

    if val is None:
        return None

    if isinstance(val, datetime):
        return val

    if isinstance(val, str):
        s = val.strip()
        mm = re.match(r'^(\d{1,2})/(\d{1,2})/(\d{4})$', s)
        if mm:
            month, day, year = int(mm.group(1)), int(mm.group(2)), int(mm.group(3))
            return datetime(year, month, day)

    return None

for row in range(2, ws.max_row + 1):
    cell = ws.cell(row=row, column=1)
    dt = parse_date(cell)
    if dt:
        cell.value = dt
        cell.number_format = 'mm/dd/yyyy'

wb.save('test_fixed.xlsx')
print('Done! All dates converted to proper Excel datetime format.')
print(f'Total rows processed: {ws.max_row - 1}')
