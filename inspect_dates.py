import openpyxl
from datetime import datetime

def inspect_dates(input_file, col_letter='A'):
    wb = openpyxl.load_workbook(input_file, data_only=False)
    ws = wb.active
    
    col_idx = openpyxl.utils.column_index_from_string(col_letter)
    
    print(f"{'Row':<5} {'Raw Value':<30} {'Type':<10} {'Cell Display'}")
    print("-" * 80)
    
    for row in range(2, min(ws.max_row + 1, 20)):
        cell = ws.cell(row=row, column=col_idx)
        val = cell.value
        
        if val is None:
            continue
            
        if isinstance(val, datetime):
            print(f"{row:<5} {val!s:<30} datetime  m={val.month}, d={val.day}, y={val.year}")
        else:
            print(f"{row:<5} {str(val):<30} {type(val).__name__}")

if __name__ == '__main__':
    import sys
    if len(sys.argv) > 1:
        input_file = sys.argv[1]
        col = sys.argv[2] if len(sys.argv) > 2 else 'A'
        inspect_dates(input_file, col)
    else:
        print('Usage: python inspect_dates.py <input_file.xlsx> [column]')
