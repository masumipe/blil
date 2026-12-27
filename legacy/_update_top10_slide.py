# Update Top Ten Defaulter slide (slide index 9) in Budget.pptx with furnished updates.
import shutil
from pptx import Presentation
from pptx.util import Inches, Pt

SRC = "Budget.pptx"
BAK = "Budget.pptx.bak-pre-top10-updates-dec26"
shutil.copyfile(SRC, BAK)

prs = Presentation(SRC)
slide = prs.slides[9]

table = None
footnote = None
for sh in slide.shapes:
    if getattr(sh, "has_table", False) and sh.has_table:
        table = sh.table
    elif sh.has_text_frame and sh.text_frame.text.startswith("Source:"):
        footnote = sh

# --- Cumulative Interest Suspense as of 30.09.2026 (from Classification Report, BDT Million) ---
# 1 Crore = 10 Million; values converted from Crore to Million
cis_million = {
    "Fahami Group": "66.3",
    "Aman Group": "51.1",
    "Fazlul Huq": "116.3",
    "Shahin Sultana China": "91.3",
    "R.R. Developers Co Ltd": "60.1",
    "Mahbub Spinning Ltd": "71.4",
    "Helvatia Fast Food": "31.6",
    "Aftab Automobiles": "62.5",
    "Padma Group": "125.4",
}

# Outstanding in BDT Million (converted from Crore × 10)
outstanding_million = {
    "Fahami Group": "559.3",
    "Aman Group": "481.9",
    "Fazlul Huq": "292.9",
    "Shahin Sultana China": "222.3",
    "R.R. Developers Co Ltd": "206.2",
    "Mahbub Spinning Ltd": "184.3",
    "Helvatia Fast Food": "164.7",
    "Aftab Automobiles": "155.6",
    "Padma Group": "326.2",
}

# --- column widths (total 12.28in): new column "Suspense Kept in BDT Million" after Outstanding ---
widths = [2.40, 1.40, 1.40, 0.85, 3.38, 3.00]
# Add a 6th column if table currently has 5
while len(table.columns) < 6:
    table.columns.add()
for col, w in zip(table.columns, widths):
    col.width = Inches(w)

# --- data: name, outstanding, suspense kept, %npl, case status, action plan ---
rows = [
    ("Fahami Group", outstanding_million["Fahami Group"], cis_million["Fahami Group"], "8.09%",
     "Several Money Loan Court decrees passed; waiting for execution case.",
     "Negotiation is being kept to make a room for the client to collect the maximum possible proceeds giving the balance waiver. To show sincerity to the negotiation, client is being requested to keep depositing whatever amount he can pay. In the last month client deposited BDT 6,000,000."),
    ("Aman Group", outstanding_million["Aman Group"], cis_million["Aman Group"], "6.97%",
     "NI Act for 260,000,000, Money Loan Court, Willful Defaulter, CIB Defaulter — 250,000,000 to be paid.",
     "480,000,000 shall be paid in 8 years in EMI after waiver of interest and charges."),
    ("Fazlul Huq", outstanding_million["Fazlul Huq"], cis_million["Fazlul Huq"], "4.24%",
     "NI Act, Money Loan Court, Willful Defaulter.",
     "155,000,000 shall be paid within 12 months."),
    ("Shahin Sultana China", outstanding_million["Shahin Sultana China"], cis_million["Shahin Sultana China"], "3.22%",
     "NI Act, Money Loan Court, Willful Defaulter.",
     "15,000,000 shall be paid in 2027 and in 2028 185,000,000 shall be paid."),
    ("R.R. Developers Co Ltd", outstanding_million["R.R. Developers Co Ltd"], cis_million["R.R. Developers Co Ltd"], "2.98%",
     "NI Act Case 06.09.26; charge 10.01.27; trials 07.10.26 (x2)",
     "Tk 74,000,000 shall be paid by June 2027."),
    ("Mahbub Spinning Ltd", outstanding_million["Mahbub Spinning Ltd"], cis_million["Mahbub Spinning Ltd"], "2.67%",
     "Already in prison.",
     "—"),
    ("Helvatia Fast Food", outstanding_million["Helvatia Fast Food"], cis_million["Helvatia Fast Food"], "2.38%",
     "Money Loan Court, Penal Code cases, NI Act (above 20 cases).",
     "—"),
    ("Aftab Automobiles", outstanding_million["Aftab Automobiles"], cis_million["Aftab Automobiles"], "2.25%",
     "—",
     "—"),
    ("Padma Group", outstanding_million["Padma Group"], cis_million["Padma Group"], "4.72%",
     "—",
     "BDT 370,000,000 to be paid by June 2027 under sale of mortgaged asset to our depositor, giving a waiver of the balance amount."),
]

def set_cell(cell, text, size, bold=False):
    tf = cell.text_frame
    tf.word_wrap = True
    # clear existing paragraphs except first
    for p in list(tf.paragraphs[1:]):
        p._p.getparent().remove(p._p)
    p = tf.paragraphs[0]
    for r in list(p.runs):
        r._r.getparent().remove(r._r)
    run = p.add_run()
    run.text = text
    run.font.size = Pt(size)
    run.font.bold = bold

# header row (6 columns now)
hdr = ["Name of the Borrower", "Total Outstanding in BDT Million", "Suspense Kept in BDT Million",
       "% in NPL", "Case Status", "Action Plan"]
for ci, h in enumerate(hdr):
    set_cell(table.cell(0, ci), h, 10, bold=True)

for ri, row in enumerate(rows, start=1):
    for ci, val in enumerate(row):
        set_cell(table.cell(ri, ci), val, 8)

# --- footnote ---
if footnote is not None:
    tf = footnote.text_frame
    for p in list(tf.paragraphs[1:]):
        p._p.getparent().remove(p._p)
    p = tf.paragraphs[0]
    for r in list(p.runs):
        r._r.getparent().remove(r._r)
    run = p.add_run()
    run.text = ("Source: Top 10 Defaulter Updates.xlsx; Case Status and Action Plan updated as per latest "
                "recovery plan updates (December 2026).")
    if p.runs and footnote.text_frame.paragraphs[0].runs:
        run.font.size = Pt(9)

prs.save(SRC)
print("saved", SRC)

# verify
prs2 = Presentation(SRC)
t2 = None
for sh in prs2.slides[9].shapes:
    if getattr(sh, "has_table", False) and sh.has_table:
        t2 = sh.table
print(f"Table columns: {len(t2.columns)}, rows: {len(t2.rows)}")
for r_i, row in enumerate(t2.rows):
    print(r_i, [c.text[:50] for c in row.cells])
