# -*- coding: utf-8 -*-
import sys, io
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')
import openpyxl

for path in ['liability_details.xlsx', 'Case_Status_November_2026_Consolidated.xlsx']:
    print('#' * 20, path, '#' * 20)
    try:
        wb = openpyxl.load_workbook(path, data_only=True)
        for ws in wb.worksheets:
            print('=' * 10, 'SHEET:', ws.title, f'dims={ws.dimensions}', '=' * 10)
            for row in ws.iter_rows():
                vals = [('' if c.value is None else str(c.value)) for c in row]
                if any(v.strip() for v in vals):
                    print(' | '.join(vals))
    except Exception as e:
        print('ERROR:', e)
    print()
