#!/usr/bin/env python3
"""Restore BB-template multi-tier merged headers in cl_rpt_30.09.26.xlsx.

CUR lost all header-region merged cells (0 on every CL sheet); BB original has
the full multi-tier structure. CUR's labels already sit at the correct columns
for CUR's own wider layout (extra System * No. columns, split suspense columns,
Industry Scale). This script re-derives the merge structure from CUR's own label
layout, mirroring BB's merge pattern:

  - group header spans horizontally from its column to the column before the
    next top-level (row-g) label;
  - if the rows below the group header are entirely empty inside the span, the
    whole block merges vertically too (BB's H6:J8 pattern);
  - a lone top-level label (no sub-labels below) merges vertically (BB's
    A6:A8 / AA6:AA8 pattern);
  - sub-tier labels that are alone in their column merge vertically to the last
    header row (BB's N7:N8 / S7:S8 pattern); other sub-labels stay unmerged
    exactly as in BB.

Only merge ranges are added. No labels, values, or data cells are touched.
"""
import shutil
import sys
import openpyxl
from openpyxl.utils import get_column_letter

CUR = "cl_rpt_30.09.26.xlsx"
BACKUP = "cl_rpt_30.09.26.pre_headerfix.bak.xlsx"

# sheet -> (group_row, last_header_row)
HDR = {
    "CL-2": (6, 8),
    "CL-3A": (6, 8),
    "CL-3B": (9, 11),
    "CL-4A": (5, 7),
    "CL-4B": (6, 8),
    "CL-5A": (4, 6),
    "CL-5B": (4, 5),
    "CL-6A": (9, 11),
    "CL-6B": (9, 11),
    "CL-6C": (9, 11),
    "CL-7A": (9, 11),
    "CL-7B": (8, 10),
}


def labels_at(ws, row, maxc):
    return [c for c in range(1, maxc + 1)
            if ws.cell(row, c).value is not None and str(ws.cell(row, c).value).strip()]


def block_empty(ws, r1, r2, c1, c2):
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            v = ws.cell(r, c).value
            if v is not None and str(v).strip():
                return False
    return True


def sheet_merges(ws, g, s2):
    maxc = ws.max_column
    merges = []
    glabs = labels_at(ws, g, maxc)
    # Pass 1: group row
    for i, c in enumerate(glabs):
        nxt = glabs[i + 1] if i + 1 < len(glabs) else maxc + 1
        width = nxt - c
        if width > 1:
            if block_empty(ws, g + 1, s2, c, c + width - 1):
                merges.append((g, c, s2, c + width - 1))   # full block (H6:J8)
            else:
                merges.append((g, c, g, c + width - 1))    # horizontal only
        else:
            merges.append((g, c, s2, c))                    # lone column vertical
    # Pass 2: sub-tier rows, lone labels only
    for r in range(g + 1, s2 + 1):
        slabs = labels_at(ws, r, maxc)
        for i, c in enumerate(slabs):
            nxt = slabs[i + 1] if i + 1 < len(slabs) else maxc + 1
            if nxt - c == 1:
                merges.append((r, c, s2, c))
    return merges


def main():
    shutil.copy2(CUR, BACKUP)
    print(f"backup -> {BACKUP}")
    wb = openpyxl.load_workbook(CUR)
    total = 0
    for sh, (g, s2) in HDR.items():
        ws = wb[sh]
        before = len(ws.merged_cells.ranges)
        merges = sheet_merges(ws, g, s2)
        for r1, c1, r2, c2 in merges:
            if (r1, c1) != (r2, c2):
                ws.merge_cells(start_row=r1, start_column=c1,
                               end_row=r2, end_column=c2)
        total += len(merges)
        print(f"{sh}: +{len(merges)} merges (was {before})")
    wb.save(CUR)
    print(f"total merges added: {total}")
    print("saved", CUR)


if __name__ == "__main__":
    sys.exit(main())