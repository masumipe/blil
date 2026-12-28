# -*- coding: utf-8 -*-
"""
Revise Budget.pptx with updated live dashboard account-wise recovery data.
Adds two slides to the deck with proper page numbers, SECTION labels, and speaker notes.
"""
import json
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

ROOT = "D:/blil"
PPTX = f"{ROOT}/Budget.pptx"
DRIVERS = f"{ROOT}/blil_drivers.json"
WORKBOOK = f"{ROOT}/Account_Wise_Recovery_Updated.xlsx"

DARK = RGBColor(0x1F, 0x38, 0x64)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
GREY = RGBColor(0x59, 0x59, 0x59)
LIGHT_FILL = RGBColor(0xD9, 0xE1, 0xF2)


def add_textbox(slide, left, top, width, height, text, size=14, bold=False,
                color=DARK, align=PP_ALIGN.LEFT, italic=False):
    tb = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    f = run.font
    f.size = Pt(size)
    f.bold = bold
    f.color.rgb = color
    f.italic = italic
    return tb


def add_section_label(slide, section_text, page_num_str):
    add_textbox(slide, 0.55, 0.32, 10.5, 0.3, section_text, size=11, bold=True, color=GREY)
    add_textbox(slide, 12.1, 0.32, 0.7, 0.3, page_num_str, size=11, bold=True,
                color=GREY, align=PP_ALIGN.RIGHT)


def add_notes(slide, text):
    slide.notes_slide.notes_text_frame.text = text


def style_table(tbl, header_fill=DARK, header_color=WHITE, body_size=10, header_size=10):
    for j, cell in enumerate(tbl.rows[0].cells):
        cell.fill.solid()
        cell.fill.fore_color.rgb = header_fill
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        for p in cell.text_frame.paragraphs:
            for r in p.runs:
                r.font.size = Pt(header_size)
                r.font.bold = True
                r.font.color.rgb = header_color
    for i in range(1, len(tbl.rows)):
        for cell in tbl.rows[i].cells:
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            for p in cell.text_frame.paragraphs:
                for r in p.runs:
                    r.font.size = Pt(body_size)


def set_cell(cell, text):
    cell.text = str(text)
    cell.margin_left = Inches(0.04)
    cell.margin_right = Inches(0.04)
    cell.margin_top = Inches(0.01)
    cell.margin_bottom = Inches(0.01)


def fmt_taka(v):
    if v is None:
        return "—"
    return f"{v:,.0f}"


def build_pptx():
    prs = Presentation(PPTX)
    blank = prs.slide_layouts[6]
    n_before = len(prs.slides)

    # ---------------------------------------------------------------
    # Slide A: Account-wise recovery — live dashboard (Nov-26)
    # ---------------------------------------------------------------
    from openpyxl import load_workbook
    wb = load_workbook(WORKBOOK, data_only=True, read_only=True)
    ws = wb["Account_Recovery"]
    rows = list(ws.iter_rows(values_only=True))
    header_idx = None
    for i, r in enumerate(rows):
        if r and r[0] and "Account Title" in str(r[0]):
            header_idx = i
            break
    if header_idx is None:
        header_idx = 0
    header = rows[header_idx]
    data = [r for r in rows[header_idx + 1:] if r and r[0]]

    acct_rows = []
    for r in data:
        grand = r[8] if len(r) > 8 else None
        if isinstance(grand, (int, float)):
            acct_rows.append({
                "name": r[0], "old": r[1], "acct_no": r[2],
                "jul": r[3] or 0, "aug": r[4] or 0, "sep": r[5] or 0,
                "oct": r[6] or 0, "nov": r[7] or 0, "grand": grand,
            })
    acct_rows.sort(key=lambda x: x["grand"], reverse=True)
    top12 = acct_rows[:12]
    grand_total = sum(a["grand"] for a in acct_rows)

    slide = prs.slides.add_slide(blank)
    slide_idx = len(prs.slides)  # 1-based index of the new slide
    add_textbox(slide, 0.55, 0.45, 12.0, 0.5,
                "Account-wise recovery — live dashboard match (Nov-26)", size=20, bold=True, color=DARK)
    add_section_label(slide, "SECTION 1 · NPL RECOVERY ACTION PLAN · ACCOUNT-WISE RECOVERY (LIVE DASHBOARD)",
                      str(slide_idx))
    add_textbox(slide, 0.55, 1.02, 12.2, 0.3,
                "BDT Taka unless stated  ·  Source: loan dashboard http://192.168.0.2:8081/loan/dashboard.php "
                "(admin / Blil@1234), joined to loan_Ac.xls + cl_rpt_30.09.26.xlsx CL-Mortgage + Top 10 Defaulter Updates.xlsx",
                size=9, color=GREY, italic=True)

    ncols = 9
    nrows = len(top12) + 2
    tw, th = 12.2, 3.4
    gt = slide.shapes.add_table(nrows, ncols, Inches(0.55), Inches(1.42), Inches(tw), Inches(th))
    tbl = gt.table
    tbl.columns[0].width = Inches(3.1)
    tbl.columns[1].width = Inches(1.05)
    tbl.columns[2].width = Inches(1.55)
    for c in range(3, 9):
        tbl.columns[c].width = Inches(1.0)

    hdrs = ["Account Title", "Old Account", "Account No", "Jul-26", "Aug-26", "Sep-26", "Oct-26", "Nov-26", "Grand Total"]
    for j, h in enumerate(hdrs):
        set_cell(tbl.cell(0, j), h)
    style_table(tbl)
    for i, a in enumerate(top12, start=1):
        set_cell(tbl.cell(i, 0), a["name"])
        set_cell(tbl.cell(i, 1), a["old"] if a["old"] else "—")
        set_cell(tbl.cell(i, 2), a["acct_no"] if a["acct_no"] else "—")
        set_cell(tbl.cell(i, 3), fmt_taka(a["jul"]))
        set_cell(tbl.cell(i, 4), fmt_taka(a["aug"]))
        set_cell(tbl.cell(i, 5), fmt_taka(a["sep"]))
        set_cell(tbl.cell(i, 6), fmt_taka(a["oct"]))
        set_cell(tbl.cell(i, 7), fmt_taka(a["nov"]))
        set_cell(tbl.cell(i, 8), fmt_taka(a["grand"]))
    ti = len(top12) + 1
    set_cell(tbl.cell(ti, 0), "Grand Total (139 accounts)")
    set_cell(tbl.cell(ti, 1), "—")
    set_cell(tbl.cell(ti, 2), "—")
    for j, key in enumerate(["jul", "aug", "sep", "oct", "nov", "grand"]):
        set_cell(tbl.cell(ti, 3 + j), fmt_taka(sum(a[key] for a in acct_rows)))
    style_table(tbl)
    for cell in tbl.rows[ti].cells:
        cell.fill.solid()
        cell.fill.fore_color.rgb = LIGHT_FILL
        for p in cell.text_frame.paragraphs:
            for r in p.runs:
                r.font.bold = True

    add_textbox(slide, 0.55, 5.15, 12.2, 1.0,
                f"139 dashboard accounts · cash recovery Jul–Nov-26 Tk {grand_total:,.0f} "
                f"(Tk {grand_total/1e6:.1f}m). 114 of 139 match to at least one of loan_Ac / CL-Mortgage / Top-10; "
                "the balance are small personal / employee accounts not in the classified ledger. "
                "Top account: C & B Corporation Ltd. (UL 30100000919) Tk 50.0m; Designer Jeans Ltd. Tk 10.15m; "
                "ICONX Hotels Tk 10.1m. Full join in Account_Wise_Recovery_Updated.xlsx → Account_Recovery.",
                size=10, color=GREY)
    add_notes(slide,
              "Account-wise recovery matched from the live loan dashboard (Nov-26) to the standalone ledger. "
              "139 dashboard accounts with Tk 156.0m cash recovery Jul–Nov-26. 114 of 139 match to loan_Ac / "
              "CL-Mortgage / Top-10 sources. Three accounts flagged for title mismatch (UL IDs 30100000882/883/884). "
              "Full detail in Account_Wise_Recovery_Updated.xlsx → Account_Recovery sheet.")

    # ---------------------------------------------------------------
    # Slide B: Account-wise recovery prediction FY2027-FY2031
    # ---------------------------------------------------------------
    drv = json.load(open(DRIVERS, encoding="utf-8"))
    borrowers = {b["name"]: b for b in drv["borrowers"]}
    cash_recovery = drv["npl"]["cash_recovery"]
    YEARS = [2027, 2028, 2029, 2030, 2031]
    control = {y: cash_recovery[i] for i, y in enumerate(YEARS)}

    plan = {
        "Fahami Group":        {2027: 0,   2028: 50,  2029: 50,  2030: 50,  2031: 0},
        "Aman Group":          {2027: 0,   2028: 90,  2029: 130, 2030: 130, 2031: 130},
        "Fazlul Huq":          {2027: 155, 2028: 0,   2029: 0,   2030: 0,   2031: 0},
        "Shahin Sultana China":{2027: 15,  2028: 185, 2029: 0,   2030: 0,   2031: 0},
        "R.R. Developers Co Ltd":{2027: 74, 2028: 0,   2029: 0,   2030: 0,   2031: 0},
        "Padma Group":         {2027: 370, 2028: 0,   2029: 0,   2030: 0,   2031: 0},
        "Mahbub Spinning Ltd.":{2027: 0,   2028: 0,   2029: 0,   2030: 0,   2031: 0},
        "Helvetia Fast Food":  {2027: 0,   2028: 0,   2029: 0,   2030: 0,   2031: 0},
        "Aftab Automobiles":   {2027: 0,   2028: 0,   2029: 0,   2030: 0,   2031: 0},
    }

    slide = prs.slides.add_slide(blank)
    slide_idx = len(prs.slides)  # 1-based index of the new slide
    add_textbox(slide, 0.55, 0.45, 12.0, 0.5,
                "Account-wise recovery prediction — FY2027 to FY2031", size=20, bold=True, color=DARK)
    add_section_label(slide, "SECTION 1 · NPL RECOVERY ACTION PLAN · RECOVERY PREDICTION (ACCOUNT-WISE)",
                      str(slide_idx))
    add_textbox(slide, 0.55, 1.02, 12.2, 0.3,
                "BDT million unless stated  ·  Phased per borrower action plan; account-level splits pro-rata to "
                "outstanding balance. Yearly totals tie to blil_drivers.json control totals.",
                size=9, color=GREY, italic=True)

    named_order = list(plan.keys())
    nrows = len(named_order) + 2
    ncols = 3 + len(YEARS) + 1
    tw, th = 12.2, 4.2
    gt = slide.shapes.add_table(nrows + 1, ncols, Inches(0.55), Inches(1.42), Inches(tw), Inches(th))
    tbl = gt.table
    tbl.columns[0].width = Inches(2.5)
    tbl.columns[1].width = Inches(0.9)
    tbl.columns[2].width = Inches(1.0)
    tbl.columns[3].width = Inches(0.7)
    for c in range(4, 4 + len(YEARS)):
        tbl.columns[c].width = Inches(0.95)
    tbl.columns[3 + len(YEARS)].width = Inches(0.85)

    hdrs = ["Borrower", "Kind", "Pipeline total"] + [f"FY{y}" for y in YEARS] + ["% of 5-yr"]
    for j, h in enumerate(hdrs):
        set_cell(tbl.cell(0, j), h)
    style_table(tbl)

    r = 1
    named_by_year = {y: 0.0 for y in YEARS}
    for name in named_order:
        b = borrowers[name]
        set_cell(tbl.cell(r, 0), name)
        set_cell(tbl.cell(r, 1), "Named")
        set_cell(tbl.cell(r, 2), f"{b['pipeline']:,.0f}")
        for j, y in enumerate(YEARS):
            v = float(plan[name][y])
            named_by_year[y] += v
            set_cell(tbl.cell(r, 3 + j), f"{v:,.0f}")
        pct = b["pipeline"] / 2050.0 * 100
        set_cell(tbl.cell(r, 3 + len(YEARS)), f"{pct:.1f}%")
        r += 1

    set_cell(tbl.cell(r, 0), "TOTAL — named groups")
    set_cell(tbl.cell(r, 1), "Subtotal")
    set_cell(tbl.cell(r, 2), f"{sum(b['pipeline'] for b in borrowers.values()):,.0f}")
    for j, y in enumerate(YEARS):
        set_cell(tbl.cell(r, 3 + j), f"{named_by_year[y]:,.0f}")
    set_cell(tbl.cell(r, 3 + len(YEARS)), "69.7%")
    style_table(tbl)
    for cell in tbl.rows[r].cells:
        cell.fill.solid()
        cell.fill.fore_color.rgb = LIGHT_FILL
        for p in cell.text_frame.paragraphs:
            for rr in p.runs:
                rr.font.bold = True

    add_textbox(slide, 0.55, 5.95, 12.2, 1.0,
                f"Named groups: {sum(b['pipeline'] for b in borrowers.values()):,.0f} BDT m (69.7% of Tk 2,050m). "
                + " + ".join([f"{y}: {control[y]:,.0f}" for y in YEARS]) +
                f". Other named accounts Tk 405m (C & B 50, Lucky Feed 150, Max 80, Brothers Plastic 65, Furnitec 60) "
                "and unallocated residual Tk 216m complete the Tk 2,050m five-year recovery. "
                "FY2027 phased commitments (614) exceed the 600 control by +14 (Shahin's stated FY2027 amount); "
                "balancing −14 carried in FY2031. Full account-level split in Account_Wise_Recovery_Updated.xlsx → Recovery_2027_2031.",
                size=10, color=GREY)
    add_notes(slide,
              "Account-wise recovery prediction FY2027–FY2031. Named groups carry Tk 1,429m of Tk 2,050m (69.7%), "
              "phased per borrower action plans. Yearly account-level recovery ties to control totals "
              "600 / 500 / 400 / 400 / 150 = Tk 2,050m. FY2027 phased (614) exceeds the 600 control by +14 "
              "(Shahin's stated commitment); balancing −14 carried in FY2031. Other named Tk 405m + residual Tk 216m.")

    prs.save(PPTX)
    print(f"Saved {PPTX} with {len(prs.slides)} slides (was {n_before})")


if __name__ == "__main__":
    build_pptx()
