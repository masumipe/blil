# -*- coding: utf-8 -*-
"""Paths and constants for the BLIL budget deck pipeline."""
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
DECK = ROOT / "Budget.pptx"
PLAN = ROOT / "BLIL_Five_Year_Recovery_Action_Plan.docx"
WORKBOOK_MAIN = ROOT / "BLIL_Budget_2027-2031.xlsx"
WORKBOOK = ROOT / "BLIL_Budget_2027-2031_Consolidated.xlsx"
DRIVERS = ROOT / "blil_drivers.json"
BACKUP_DIR = ROOT / "backups"
ANALYSIS = ROOT / "BUDGET_VS_ECONOMY_ANALYSIS.md"
LEGACY_DIR = ROOT / "legacy"

# The 11 sections of the deck (authoritative order; workbook phase sheets 1-11).
SECTIONS = {
    1: "NPL Recovery Action Plan",
    2: "Regular Recovery Action Plan",
    3: "Case Status and Legal Action Plan",
    4: "Deposit Budget",
    5: "Bank Loan Budget",
    6: "Loan Disbursement Budget",
    7: "Asset Liability Management",
    8: "Profit Loss Analysis",
    9: "Balance Sheet Analysis",
    10: "Assumptions",
    11: "Conclusion",
}

# Slide -> (section, canonical header line). Slides 7-11 already carry their
# SECTION 1 header; 22-35 carry SECTION 7-11. These ten slides (S12-S21) are
# the gap the pipeline closes.
CANONICAL_HEADERS = {
    12: (2, "SECTION 2 \u00b7 Regular Recovery Action Plan"),
    13: (3, "SECTION 3 \u00b7 Case Status and Legal Action Plan"),
    14: (4, "SECTION 4 \u00b7 Deposit Budget \u2014 Corporate Deposit (4a)"),
    15: (4, "SECTION 4 \u00b7 Deposit Budget \u2014 Individual Deposit (4b)"),
    16: (4, "SECTION 4 \u00b7 Deposit Budget \u2014 Bank Deposit / Liabilities (4c)"),
    17: (5, "SECTION 5 \u00b7 Bank Loan Budget"),
    18: (6, "SECTION 6 \u00b7 Loan Disbursement Budget \u2014 Corporate Loan (6a)"),
    19: (6, "SECTION 6 \u00b7 Loan Disbursement Budget \u2014 SME Loan (6b)"),
    20: (6, "SECTION 6 \u00b7 Loan Disbursement Budget \u2014 Retail Loan (6c)"),
    21: (6, "SECTION 6 \u00b7 Loan Disbursement Budget \u2014 Refinance Scheme (6d)"),
}

# Borrower-count wording fixes. The Top-10 source lists 9 borrower groups,
# so body text claiming "ten/10 named borrowers" is corrected to nine.
# (The list name "Top Ten Defaulter" is kept as the source file's proper name.)
WORDING_FIXES = [
    ("ten named borrowers", "nine named borrowers"),
    ("10 named borrowers", "9 named borrowers"),
    ("among the top ten", "among the nine"),
    ("Ten named accounts", "Nine named accounts"),
    ("all ten borrowers", "all nine borrowers"),
    ("Ten named borrowers", "Nine named borrowers"),
]

# Legacy one-off scripts superseded by this pipeline (moved to legacy/).
LEGACY_SCRIPTS = [
    "_add_market_slides.py", "_build_budget.py", "_build_pptx.py",
    "_check_defects.py", "_dump_etoct.py", "_dump_full.py", "_dump_liab.py",
    "_dump_s22_36.py", "_dump_s6_21.py", "_dump_wb_full.py",
    "_market_context.py", "_model.py", "_reorder.py", "_section_map.py",
    "_update_top10_slide.py", "build_forecast.py", "dump_all_slides.py",
]