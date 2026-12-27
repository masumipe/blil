# -*- coding: utf-8 -*-
"""Consolidated workbook dump (replaces _dump_wb_full.py / _dump_liab.py)."""
import openpyxl

from . import write_lines


def dump_workbook(path, out=None):
    """Dump every sheet of an xlsx as pipe-separated lines."""
    wb = openpyxl.load_workbook(str(path), data_only=True)
    lines = []
    for ws in wb.worksheets:
        lines.append(f"\n===== SHEET: {ws.title} "
                     f"({ws.max_row}x{ws.max_column}) =====")
        for row in ws.iter_rows():
            vals = ["" if c.value is None else str(c.value) for c in row]
            if any(v.strip() for v in vals):
                lines.append(" | ".join(vals))
    if out:
        write_lines(lines, out)
    return lines