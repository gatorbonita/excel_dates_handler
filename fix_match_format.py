import openpyxl
from datetime import datetime
import sys

def fix_dates_match_format(input_file, output_file=None, col_letter='A'):
    if output_file is None:
        output_file = input_file.replace('.xlsx', '_fixed.xlsx')

    wb = openpyxl.load_workbook(input_file)
    ws = wb.active

    col_idx = openpyxl.utils.column_index_from_string(col_letter)

    fixed = 0
    for row in range(2, ws.max_row + 1):
        cell = ws.cell(row=row, column=col_idx)
        val = cell.value

        if val is None:
            continue

        if isinstance(val, datetime):
            fmt = cell.number_format or ''
            if 'dd/mm' in fmt.lower() or 'd/m' in fmt.lower():
                m, d = val.month, val.day
                cell.value = datetime(val.year, d, m)
                fixed += 1
            
            cell.number_format = 'mm/dd/yyyy'

        elif isinstance(val, str):
            parts = val.strip().split('/')
            if len(parts) == 3:
                try:
                    n1, n2, y = int(parts[0]), int(parts[1]), int(parts[2])
                    if y < 100:
                        y = 2000 + y if y < 50 else 1900 + y
                    if n1 <= 12 and n2 <= 12:
                        cell.value = datetime(y, n1, n2)
                    elif n1 <= 12:
                        cell.value = datetime(y, n1, n2)
                    else:
                        cell.value = datetime(y, n2, n1)
                    cell.number_format = 'mm/dd/yyyy'
                    fixed += 1
                except Exception as e:
                    print(f'Row {row} error: {e}')

    import time
    output_file = f"fixed_{int(time.time())}.xlsx"
    wb.save(output_file)
    print(f'Fixed {fixed} dates: {output_file}')

if __name__ == '__main__':
    if len(sys.argv) > 1:
        input_file = sys.argv[1]
        col = sys.argv[2] if len(sys.argv) > 2 else 'A'
        fix_dates_match_format(input_file, col_letter=col)
    else:
        print('Usage: python fix_match_format.py <input_file.xlsx> [column]')
