# -*- coding: utf-8 -*-
"""Insert an account-wise recovery subsection into BLIL_Five_Year_Recovery_Action_Plan.docx after Section 6.4."""
from docx import Document
from docx.shared import Pt

PATH = "D:/blil/BLIL_Five_Year_Recovery_Action_Plan.docx"
doc = Document(PATH)

# Find the paragraph that starts Section 7 (insert before it)
target_idx = None
for i, p in enumerate(doc.paragraphs):
    if p.text.strip().startswith("7. Section 2 · Regular"):
        target_idx = i
        break

if target_idx is None:
    raise SystemExit("Could not find Section 7 heading paragraph to anchor insertion.")

new_heading = "6.5 Account-wise recovery — live dashboard match (Nov-26)"
new_body = (
    "Account-wise recovery is now matched from the live loan dashboard "
    "(http://192.168.0.2:8081/loan/dashboard.php) to the standalone ledger. The dashboard "
    "Recovery — Account Wise report covers 139 accounts with Tk 155,997,270 of cash recovery "
    "Jul–Nov-26. Each account is joined on Account No (UL ID) / Old Account to loan_Ac.xls "
    "(Account, Old Account, Account Title, Balance, Principal, Interest, Charge, CL, Grade), "
    "to cl_rpt_30.09.26.xlsx CL-Mortgage (outstanding 31-Jan-26, CL status, collateral value), "
    "and to Top 10 Defaulter Updates.xlsx (outstanding/recovery Dec-25 in Crore, classification, "
    "case history, case status Dec-25 / Mar-26). Of the 139 dashboard accounts, 114 match to at "
    "least one of the ledger / CL / Top-10 sources; the balance are small personal / employee "
    "accounts not carried in the classified ledger. Three accounts (UL IDs 30100000882, "
    "30100000883, 30100000884) show a title mismatch between the live dashboard and loan_Ac.xls; "
    "the join is on account number so the ledger title is shown and the discrepancy is flagged for "
    "BRRC baseline refresh.\n"
    "The FY2027–FY2031 account-wise prediction distributes each named group's pipeline amount to its "
    "accounts pro-rata to outstanding balance and phases it per the borrower's stated action plan "
    "(Padma 370 by Jun-27; R.R. 74 by Jun-27; Fazlul 155 within 12 months; Shahin 15 in 2027 + 185 in "
    "2028; Fahami 150 over 2028–2030; Aman 480 as an 8-year EMI 2028–2031). Yearly account-level "
    "recovery ties exactly to the budget control totals 600 / 500 / 400 / 400 / 150 (Tk 2,050m over "
    "five years). Full account-level detail is in Account_Wise_Recovery_Updated.xlsx (sheets "
    "Account_Recovery, Recovery_2027_2031, Reconciliation)."
)

# Build new paragraphs and insert before the Section 7 paragraph
anchor = doc.paragraphs[target_idx]

# heading paragraph
h = doc.add_paragraph()
h.text = new_heading
h.style = doc.styles["Heading 3"] if "Heading 3" in doc.styles else h.style
for run in h.runs:
    run.font.size = Pt(12)
    run.bold = True

# body paragraph
b = doc.add_paragraph()
b.text = new_body

# Move them before the anchor using XML
anchor_el = anchor._p
h_el = h._p
b_el = b._p
anchor_el.addprevious(b_el)
anchor_el.addprevious(h_el)

doc.save(PATH)
print(f"Inserted '{new_heading}' before paragraph index {target_idx} in {PATH}")
print("Total paragraphs now:", len(doc.paragraphs))
