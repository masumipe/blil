import openpyxl, sys

wb = openpyxl.load_workbook(r'D:\blil\etoct26.xlsx', data_only=True)

def dump(name, maxrow=None, maxcol=None):
    ws = wb[name]
    mr = min(maxrow or ws.max_row, ws.max_row)
    mc = min(maxcol or ws.max_column, ws.max_column)
    print("=" * 100)
    print("SHEET:", name, mr, mc)
    for i, row in enumerate(ws.iter_rows(min_row=1, max_row=mr, max_col=mc, values_only=True), 1):
        vals = []
        for c in row:
            if c is None:
                vals.append("")
            elif isinstance(c, float):
                vals.append(f"{c:.4g}")
            else:
                vals.append(str(c)[:38])
        line = " | ".join(vals).rstrip(" |")
        if line.strip():
            print(f"{i:>4}: {line}")

if __name__ == "__main__":
    which = sys.argv[1:] or ["Contents"]
    for w in which:
        dump(w)
