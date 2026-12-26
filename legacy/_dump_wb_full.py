# -*- coding: utf-8 -*-
import sys, io
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')
import openpyxl

wb = openpyxl.load_workbook(r'D:\blil\BLIL_Budget_2027-2031_Consolidated.xlsx', data_only=True)
print('SHEETS:')
for ws in wb.worksheets:
    print(f'  - {ws.title!r} dims={ws.dimensions} max_row={ws.max_row} max_col={ws.max_column}')
print()
for ws in wb.worksheets:
    print('=' * 25, ws.title, '=' * 25)
    for row in ws.iter_rows():
        vals = [('' if c.value is None else str(c.value)) for c in row]
        if any(v.strip() for v in vals):
            print(' | '.join(vals))
    print()