#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""將 Q30、Q31（題組七，表格題）附加至 exam_output_v3.docx"""

import os
os.chdir(os.path.dirname(os.path.abspath(__file__)))

from docx import Document
from docx.shared import Pt
import fmt

OUTPUT_FILE = "exam_output_v3.docx"

QUESTIONS = [
    {
        "num": 30,
        "text": (
            "Mr. Zhang plans to travel with his 11-year-old son and "
            "13-year-old daughter from the Core Zone to the Core + Ext. Zone "
            "on a Wednesday to visit a museum. If only Mr. Zhang holds a pass, "
            "and he wants to choose the most cost-effective option, which of "
            "the following should he purchase?"
        ),
        "options": {
            "A": "Two 1-Day Passes (Core + Ext. Zone)",
            "B": "Two 3-Day Passes (Core + Ext. Zone)",
            "C": "Three 1-Day Passes (Core + Ext. Zone)",
            "D": "One 1-Day Pass and one Weekend Pass (Core + Ext. Zone)",
        },
    },
    {
        "num": 31,
        "text": (
            'A traveler holds a "5-Day Pass (Core + Ext. Zone)." On the third '
            "day of their trip, they decide to visit an attraction located in "
            'the "All Zones" area. According to the information provided, what '
            "is the most reasonable action for the traveler?"
        ),
        "options": {
            "A": "Proceed directly to the attraction, as the pass covers all zones.",
            "B": "Pay the difference to upgrade the existing 5-Day Pass to an All Zones pass.",
            "C": (
                "Evaluate whether purchasing an additional single-day All Zones "
                "ticket or paying a fare penalty is more cost-effective for this "
                "specific trip."
            ),
            "D": "Travel to the destination on the weekend, as weekend passes do not have zone restrictions.",
        },
    },
]


def add_run(para, text, bold=False, size=11):
    run = para.add_run(text)
    run.bold = bold
    run.font.size = Pt(size)
    run.font.name = "Times New Roman"
    return run


doc = Document(OUTPUT_FILE)

doc.add_paragraph()
rng_p = doc.add_paragraph()
add_run(rng_p, "30–31 題", bold=True, size=11)

for q in QUESTIONS:
    fmt.write_question(doc, q["num"], q["text"], q["options"])

doc.save(OUTPUT_FILE)
print(f"OK 已將 Q30–Q31 附加至 {OUTPUT_FILE}")
