#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""明道國中考卷共用格式工具（供所有 append_*.py 及 exam_formatter.py 引用）"""

from docx.shared import Pt, Cm, RGBColor

HANG         = Cm(2.0)    # 題號 hanging indent（對齊題目文字起始位置）
OPT_HANG     = Cm(0.75)   # 選項 hanging indent（長選項換行時用）
FOUR_MAX     = 15         # 選項 ≤ 15 字元 → 四個同一排
TWO_MAX      = 38         # 選項 ≤ 38 字元 → 兩個一排
FOUR_COL     = 18         # 四個一排時每欄的字元寬度（等寬對齊）
TWO_COL      = 45         # 兩個一排時左欄寬度


def add_run(para, text, bold=False, size=11, color=None):
    run = para.add_run(text)
    run.bold = bold
    run.font.size = Pt(size)
    run.font.name = 'Times New Roman'
    if color:
        run.font.color.rgb = RGBColor(*color)
    return run


def write_question(doc, num, text, options):
    """
    寫入一題 MCQ。
    括號 (   ) 比題目文字稍大（12pt vs 11pt）。
    選項自動判斷：四個同排 / 兩個同排 / 各一行。
    """
    opts = [f"({l}) {options[l]}" for l in 'ABCD' if l in options]

    # ── 題幹 ───────────────────────────────────────────────────
    qp = doc.add_paragraph()
    qp.paragraph_format.left_indent       = HANG
    qp.paragraph_format.first_line_indent = -HANG

    r_num = qp.add_run(f"{num}. ")
    r_num.font.size = Pt(11)
    r_num.font.name = 'Times New Roman'

    r_brk = qp.add_run("(   )")          # 稍微大的答題括號
    r_brk.font.size = Pt(12)
    r_brk.font.name = 'Times New Roman'

    r_txt = qp.add_run(f"  {text}")
    r_txt.font.size = Pt(11)
    r_txt.font.name = 'Times New Roman'

    # ── 選項 ───────────────────────────────────────────────────
    four_per = len(opts) == 4 and all(len(o) <= FOUR_MAX for o in opts)
    two_per  = all(len(o) <= TWO_MAX for o in opts)

    if four_per:
        op = doc.add_paragraph()
        op.paragraph_format.left_indent = HANG
        line = "".join(f"{o:<{FOUR_COL}}" for o in opts[:3]) + opts[3]
        add_run(op, line, size=11)
    elif two_per:
        for i in range(0, 4, 2):
            op = doc.add_paragraph()
            op.paragraph_format.left_indent = HANG
            add_run(op, f"{opts[i]:<{TWO_COL}}{opts[i+1]}", size=11)
    else:
        for opt in opts:
            op = doc.add_paragraph()
            op.paragraph_format.left_indent       = HANG + OPT_HANG
            op.paragraph_format.first_line_indent = -OPT_HANG
            add_run(op, opt, size=11)
