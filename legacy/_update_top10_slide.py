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

# --- column widths (total 12.28in): give more room to the two text columns ---
widths = [2.45, 1.30, 0.90, 3.75, 3.88]
for col, w in zip(table.columns, widths):
    col.width = Inches(w)

# --- data: name, outstanding, %npl, case status, action plan ---
rows = [
    ("Fahami Group", "55.93", "8.09%",
     "Several Money Loan Court decrees passed; waiting for execution case.",
     "Negotiation is being kept to make a room for the client to collect the maximum possible proceeds giving the balance waiver. To show sincerity to the negotiation, client is being requested to keep depositing whatever amount he can pay. In the last month client deposited BDT 6,000,000."),
    ("Aman Group", "48.19", "6.97%",
     "NI Act for 260,000,000, Money Loan Court, Willful Defaulter, CIB Defaulter — 250,000,000 to be paid.",
     "480,000,000 shall be paid in 8 years in EMI after waiver of interest and charges."),
    ("Fazlul Huq", "29.29", "4.24%",
     "NI Act, Money Loan Court, Willful Defaulter.",
     "155,000,000 shall be paid within 12 months."),
    ("Shahin Sultana China", "22.23", "3.22%",
     "NI Act, Money Loan Court, Willful Defaulter.",
     "15,000,000 shall be paid in 2027 and in 2028 185,000,000 shall be paid."),
    ("R.R. Developers Co Ltd", "20.62", "2.98%",
     "NI Act Case 06.09.26; charge 10.01.27; trials 07.10.26 (x2)",
     "Tk 74,000,000 shall be paid by June 2027."),
    ("Mahbub Spinning Ltd", "18.43", "2.67%",
     "Already in prison.",
     "—"),
    ("Helvatia Fast Food", "16.47", "2.38%",
     "Money Loan Court, Penal Code cases, NI Act (above 20 cases).",
     "—"),
    ("Aftab Automobiles", "15.56", "2.25%",
     "—",
     "—"),
    ("Padma Group", "32.62", "4.72%",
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

# header row
hdr = ["Name of the Borrower", "Total Outstanding in BDT Crore", "% in NPL", "Case Status", "Action Plan"]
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
for r_i, row in enumerate(t2.rows):
    print(r_i, [c.text[:45] for c in row.cells])