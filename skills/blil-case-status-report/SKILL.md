---
name: blil-case-status-report
description: "Generate a professional PDF case status report from the BLIL case register."
platforms: [windows]
version: 1.0.0
category: blil
metadata:
  hermes:
    tags: [blil, case-status, npl-recovery, pdf, reporting]
---

# BLIL Case Status Report

Generate a professional, template-styled PDF case status & legal action report from the latest BLIL case register (`.xlsb`), for repetitive reuse as part of the NPL Recovery Action Plan (Section 3: Case Status and Legal Action Plan).

## When to Use

- The user asks to "generate case status report" or refresh the case status PDF for a new register period.
- A current snapshot of case statuses, law firms, upcoming hearings, and case amounts is needed for the NPL recovery pack.

## Inputs

- `D:/blil/Input_Files/Case Status as December 2026 Details xlsb (Latest) 29.12.2026 (1).xlsb` — sheet `Mamun Only` (register tagged "On December 2026"; case statuses as on 12.11.2026).
- Columns read: S.L, Client Name, A/C Number, Court Name, Case number with date, Case Amount, Law Firm, Next Date, Case Status as on 12.11.2026, Plaintiff, Case Filing Year.

## Procedure

1. Run the generator:
   `cd D:/blil && uv run --with reportlab --with pyxlsb python blil_pipeline/case_status_report.py`
2. The script reads the register sheet, skips blank/continuation rows, cleans status prefixes ("Case Status-"), converts Excel serial dates in Next Date, and builds the PDF.
3. Output is written to `D:/blil/Generated_Outputs/Case_Status_Report_December-2026.pdf`.

## Outputs

- `Generated_Outputs/Case_Status_Report_December-2026.pdf` — landscape A4, ~13 pages:
  - Title block + source metadata (file, sheet, status as-of date, generated timestamp)
  - KPI strip: total cases, cases with status, case amount (BDT), law firms, next hearings due
  - Section 1: Upcoming Hearings — next 12 next-dates
  - Section 2: Full Case Register (all rows, zebra-striped, repeated header, status color-coded)
  - Footer: confidentiality + page numbers

## Definition of Done

- PDF exists in `Generated_Outputs/` and opens without errors.
- Page 1 shows title, source metadata, KPI strip, and status breakdown.
- Register table contains every case row from the source sheet with a status recorded.
- Re-running the command regenerates the same report from a replaced source file.

## Notes

- To reuse for a new period, replace the source `.xlsb` at the same path (or edit `SRC_XLSB`/`SRC_SHEET` in `blil_pipeline/case_status_report.py`) and re-run the command.
- Case amount totals reflect values as recorded in the source register; blank amounts are excluded.
- Next dates include Excel serial dates converted from the register.
