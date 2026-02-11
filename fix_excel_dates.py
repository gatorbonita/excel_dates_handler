import openpyxl
from datetime import datetime
import re
import sys

def fix_excel_dates(input_file, output_file=None):
    if output_file is None:
        output_file = input_file.replace('.xlsx', '_fixed.xlsx')

    wb = openpyxl.load_workbook(input_file)
    ws = wb.active

    for row in range(2, ws.max_row + 1):
        cell = ws.cell(row=row, column=1)
        val = cell.value

        if val is None:
            continue

        if isinstance(val, datetime):
            if val.month <= 12 and val.day > val.month:
                cell.value = datetime(val.year, val.day, val.month)
            cell.number_format = 'mm/dd/yyyy'

        elif isinstance(val, str):
            mm = re.match(r'^(\d{1,2})/(\d{1,2})/(\d{4})$', val.strip())
            if mm:
                m, d, y = int(mm.group(1)), int(mm.group(2)), int(mm.group(3))
                cell.value = datetime(y, m, d)
                cell.number_format = 'mm/dd/yyyy'

    wb.save(output_file)
    print(f'Fixed: {output_file}')

if __name__ == '__main__':
    if len(sys.argv) > 1:
        fix_excel_dates(sys.argv[1])
    else:
        print('Usage: python fix_excel_dates.py <input_file.xlsx>')
