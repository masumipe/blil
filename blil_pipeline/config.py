# -*- coding: utf-8 -*-
"""Paths and constants for the BLIL budget pack pipeline."""
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
GEN_OUT = ROOT / "Generated_Outputs"
DECK = GEN_OUT / "Budget.pptx"
PLAN = GEN_OUT / "BLIL_Five_Year_Recovery_Action_Plan.docx"
WORKBOOK_MAIN = GEN_OUT / "BLIL_Budget_2027-2031.xlsx"
DRIVERS = ROOT / "blil_drivers.json"
BACKUP_DIR = ROOT / "backups"
ANALYSIS = GEN_OUT / "BUDGET_VS_ECONOMY_ANALYSIS.md"
README = GEN_OUT / "README.MD"
# Standalone analysis report output folder (MCP-sourced economy / bank / NBFC report)
REPORT_DIR = GEN_OUT

# Retired borrower-count wording blocked by the deck defect scan.
STALE_WORDING = (
    "ten named borrowers",
    "10 named borrowers",
    "among the top ten",
    "Ten named accounts",
    "all ten borrowers",
    "Ten named borrowers",
)
