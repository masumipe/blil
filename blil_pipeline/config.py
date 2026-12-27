# -*- coding: utf-8 -*-
"""Paths and constants for the BLIL budget pack pipeline."""
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
DECK = ROOT / "Budget.pptx"
PLAN = ROOT / "BLIL_Five_Year_Recovery_Action_Plan.docx"
WORKBOOK_MAIN = ROOT / "BLIL_Budget_2027-2031.xlsx"
WORKBOOK = ROOT / "BLIL_Budget_2027-2031_Consolidated.xlsx"
DRIVERS = ROOT / "blil_drivers.json"
BACKUP_DIR = ROOT / "backups"
ANALYSIS = ROOT / "BUDGET_VS_ECONOMY_ANALYSIS.md"
README = ROOT / "README.MD"

# Retired borrower-count wording blocked by the deck defect scan.
STALE_WORDING = (
    "ten named borrowers",
    "10 named borrowers",
    "among the top ten",
    "Ten named accounts",
    "all ten borrowers",
    "Ten named borrowers",
)
