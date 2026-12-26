"""
Build monthwise forecasted cashflow (Jan-2027 .. Dec-2032) for every account in
BLIL_CashFlow.xlsb ! AC_Wise_CF, based on historical per-account cash inflow
("Recovery in Current Month") from the 21 monthly data sheets
(D:/BLIL-Offline-Dashboard/loan with php login/data/9955  Data Sheet Loan *.xls).

Output: a new sheet "Forecast 2027-2032" appended to BLIL_CashFlow.xlsb
(written via Excel COM / xlwings because .xlsb is read-only in pure Python).

Forecast assumptions (written as notes in the output sheet):
  1. Historical window: Jan-2025 .. Sep-2026 (21 monthly data sheets).
  2. Cash inflow for an account-month = "Recovery in Current Month" column.
  3. AC_Wise_CF account <-> monthly data account matched by borrower NAME
     (normalized). Accounts with matching cashflow history get a run-rate;
     accounts with none -> forecast = 0 for all months (flagged "No").
  4. Monthly run-rate = average of the account's monthly recoveries across all
     months it appeared (zero months included).
  5. Horizon: Jan-2027 .. Dec-2032 (72 months), held flat at run-rate while live.
  6. Live = balance > 0 and present in the latest Sep-2026 file. Contractual
     expiry is NOT a hard stop (recovery on classified/overdue accounts
     continues past nominal expiry); expiry date shown for reference.
"""
import glob, os, re, datetime
import xlrd
from pyxlsb import open_workbook as open_xlsb
from collections import defaultdict
import xlwings as xw

DATA_DIR = r'D:/BLIL-Offline-Dashboard/loan with php login/data'
CASHFLOW = r'D:\blil\BLIL_CashFlow.xlsb'
FORECAST_SHEET = 'Forecast 2027-2032'

def col_letter(n):
    s = ''
    while n > 0:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s

def norm(s):
    if s is None:
        return ''
    s = str(s).strip().upper()
    s = re.sub(r'[^A-Z0-9]', ' ', s)
    s = re.sub(r'\s+', ' ', s).strip()
    for tok in ['LTD','LIMITED','PVT','PRIVATE','LLC','PLC','CORP','CORPORATION',
                'CO','COMPANY','M/S','MS','THE','AND','LIMITED']:
        s = re.sub(r'\b' + tok + r'\b', ' ', s)
    return re.sub(r'\s+', ' ', s).strip()

def xldate_to_date(serial):
    try:
        return datetime.datetime(1899, 12, 30) + datetime.timedelta(days=float(serial))
    except Exception:
        return None

# ---------------------------------------------------------------- 1) AC_Wise_CF
accts = []
with open_xlsb(CASHFLOW) as wb:
    with wb.get_sheet('AC_Wise_CF') as ws:
        for row in list(ws.rows())[1:]:
            vals = [getattr(c, 'v', None) for c in row]
            if not vals or vals[0] is None or str(vals[0]).strip() == '':
                continue
            accts.append({'name': str(vals[0]).strip(), 'id': vals[1],
                          'source': vals[2], 'n': norm(vals[0])})
print('AC_Wise_CF accounts:', len(accts))

# ------------------------------------------------- 2) Monthly data -> borrower history
MONTH_FILES = sorted(glob.glob(os.path.join(DATA_DIR, '*.xls')))
MONTH_FILES = [f for f in MONTH_FILES if 'Data Sheet Loan' in os.path.basename(f)]
print('monthly files:', len(MONTH_FILES))

borrower_month = defaultdict(lambda: defaultdict(float))  # normtitle -> mkey -> rec
borrower_latest = {}   # normtitle -> dict(balance, cl, expiry_date)
all_months = set()

for f in MONTH_FILES:
    base = os.path.basename(f)
    parts = base.replace('.xls', '').split(' ')
    mkey = f'{parts[-2]}-{parts[-1]}'
    all_months.add(mkey)
    is_latest = (mkey == 'Sep-26')
    wb = xlrd.open_workbook(f)
    ws = wb.sheet_by_name('Sheet1')
    hdr = [ws.cell(0, c).value for c in range(ws.ncols)]
    ci = {h: i for i, h in enumerate(hdr)}
    rec_col = ws.ncols - 1   # "Recovery in Current Month"
    bal_col = ci.get('Current Balance')
    cl_col = ci.get('CL')
    exp_col = ci.get('Expiry DT')
    for r in range(1, ws.nrows):
        acct = ws.cell(r, ci['Account']).value
        if acct is None or str(acct).strip() == '':
            continue
        title = str(ws.cell(r, ci['Account Title']).value or '').strip()
        n = norm(title)
        if not n:
            continue
        rec = ws.cell(r, rec_col).value
        rec = float(rec) if rec is not None else 0.0
        borrower_month[n][mkey] += rec
        if is_latest:
            bal = ws.cell(r, bal_col).value if bal_col is not None else 0
            bal = float(bal) if bal is not None else 0
            cl = str(ws.cell(r, cl_col).value or '').strip() if cl_col is not None else ''
            exp = xldate_to_date(ws.cell(r, exp_col).value) if exp_col is not None else None
            cur = borrower_latest.get(n)
            if cur is None:
                borrower_latest[n] = {'balance': bal, 'cl': cl, 'expiry': exp}
            else:
                cur['balance'] += bal
                if cl in ('SS', 'DF', 'BL'):
                    cur['cl'] = cl
                if exp and (cur['expiry'] is None or exp > cur['expiry']):
                    cur['expiry'] = exp

all_months = sorted(all_months)
print('months:', all_months)

borrower_runrate = {}
for n, mrec in borrower_month.items():
    recs = [mrec.get(m, 0.0) for m in all_months]
    borrower_runrate[n] = sum(recs) / len(recs)

# ------------------------------------------------- 3) Match + build forecast rows
horizon = [datetime.date(2000 + y, m, 1) for y in range(27, 33) for m in range(1, 13)]
hdr_labels = [f'{d.year}-{d.month:02d}' for d in horizon]  # '2027-01' .. '2032-12'

matched = 0
out_rows = []
for a in accts:
    n = a['n']
    if n in borrower_runrate:
        matched += 1
        runrate = borrower_runrate[n]
        lat = borrower_latest.get(n, {'balance': 0, 'cl': '', 'expiry': None})
        balance = lat['balance']; cl = lat['cl']; expiry = lat['expiry']
        live = (balance > 0)
    else:
        runrate = 0.0; balance = 0.0; cl = ''; expiry = None; live = False
    fc = [round(runrate, 2) if live else 0.0 for _ in horizon]
    out_rows.append([a['name'], a['id'], a['source'],
                     'Yes' if n in borrower_runrate else 'No',
                     round(runrate, 2), balance, cl,
                     expiry if expiry else None,
                     *fc])

print('matched with cashflow history:', matched, 'of', len(accts))
print('no history (forecast=0):', len(accts) - matched)

# ------------------------------------------------- 4) Write forecast sheet into .xlsb via Excel COM
app = xw.App(visible=False)
app.display_alerts = False
try:
    wb = app.books.open(CASHFLOW)
    names = [sh.name for sh in wb.sheets]
    if FORECAST_SHEET in names:
        wb.sheets[FORECAST_SHEET].delete()
    sh = wb.sheets.add(FORECAST_SHEET)

    header = (['Account Name', 'ID', 'Source Sheet', 'Cashflow History Found?',
               'Avg Monthly Recovery (run-rate, BDT)', 'Latest Balance (BDT)',
               'CL Status', 'Expiry Date'] + hdr_labels + ['Total Forecast (BDT)'])
    sh.range('A1').value = [header]          # 2D single row
    grand = [0.0] * len(horizon)
    data = []
    for row in out_rows:
        fc = row[8:8 + len(horizon)]
        total = sum(fc)
        for i, v in enumerate(fc):
            grand[i] += v
        data.append(row[:8] + [round(total, 2)] + fc)
    if data:
        sh.range('A2').value = data           # 2D block

    lastcol = 8 + len(horizon) + 1            # 1-based Total Forecast col
    fc_first, fc_last = 9, lastcol - 1        # forecast cols
    tot_col = lastcol
    nrows = len(data) + 1                     # last data row

    def fmt(r1, c1, r2, c2, fmtstr):
        sh.range(f'{col_letter(c1)}{r1}:{col_letter(c2)}{r2}').number_format = fmtstr

    fmt(1, 5, 1, 6, '#,##0.00')                       # header: run-rate, balance
    fmt(1, fc_first, 1, fc_last, '#,##0')             # header: forecast labels
    fmt(1, tot_col, 1, tot_col, '#,##0')              # header: total
    if data:
        fmt(2, 5, nrows, 6, '#,##0.00')               # run-rate, balance data
        fmt(2, fc_first, nrows, fc_last, '#,##0')     # forecast values
        fmt(2, tot_col, nrows, tot_col, '#,##0')      # total data
        fmt(2, 8, nrows, 8, 'dd-mmm-yyyy')            # Expiry Date (real date)

    # notes
    nr = len(data) + 3
    sh.range(f'A{nr}').value = 'FORECAST ASSUMPTIONS:'
    notes = [
        '1. Historical window: Jan-2025 .. Sep-2026 (21 monthly "Data Sheet Loan" files).',
        '2. Cash inflow = "Recovery in Current Month" per account per month.',
        '3. Matched by borrower name (normalized). Accounts with matching cashflow',
        '   history get a run-rate; accounts with none -> forecast = 0 (flagged "No").',
        '4. Monthly run-rate = average of monthly recoveries across the account\'s history.',
        '5. Horizon: Jan-2027 .. Dec-2032 (72 months), held flat at run-rate while live.',
        '6. Live = balance > 0 and present in the latest Sep-2026 file. Contractual expiry',
        '   is NOT a hard stop (recovery on classified/overdue accounts continues);',
        '   expiry date is shown for reference only.',
    ]
    for i, nt in enumerate(notes):
        sh.range(f'A{nr + 1 + i}').value = nt

    wb.save()
    print('saved forecast sheet:', FORECAST_SHEET, 'rows:', len(data))
    print('grand total monthly forecast (first/last month):', round(grand[0], 2), round(grand[-1], 2))
    wb.close()
finally:
    app.quit()
