#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""將 B 卷綜合選擇題 Q1–10 附加至 exam_output_v3.docx"""

import os
os.chdir(os.path.dirname(os.path.abspath(__file__)))

from docx import Document
from docx.shared import Pt
import fmt

OUTPUT_FILE = "exam_output_v3.docx"

QUESTIONS = [
    {
        "num": 1,
        "text": "______ the water in those three big ponds clean last summer? I didn't see any fish inside.",
        "options": {"A": "Was", "B": "Were", "C": "Did", "D": "Do"},
    },
    {
        "num": 2,
        "text": "A: What ______ your brothers ______ yesterday afternoon? B: They ______ some old books for the poor children.",
        "options": {
            "A": "did ; did ; collected",
            "B": "did ; do ; collected",
            "C": "was ; doing ; collects",
            "D": "do ; do ; collected",
        },
    },
    {
        "num": 3,
        "text": "______ a lot of trash on the beach last weekend, so the students ______ it up together.",
        "options": {
            "A": "There was ; cleaned",
            "B": "There were ; cleaned",
            "C": "It was ; clean",
            "D": "They had ; cleaned",
        },
    },
    {
        "num": 4,
        "text": "Mr. Smith usually ______ a lot of water after jogging, but he ______ a bottle of cold milk this morning.",
        "options": {
            "A": "drinks ; drank",
            "B": "drank ; drank",
            "C": "drinks ; drinks",
            "D": "drank ; drinks",
        },
    },
    {
        "num": 5,
        "text": "Which of the following sentences is logically and grammatically CORRECT?",
        "options": {
            "A": "Because it rained heavily last night, so the students didn't go to the science camp.",
            "B": "The girl loved the dirty river near her house, but she worked hard to clean it up every weekend.",
            "C": "The weather was very cold yesterday morning, so let's go hiking in the mountains this afternoon.",
            "D": "The boy didn't finish his homework last night, so he didn't play video games after dinner.",
        },
    },
    {
        "num": 6,
        "text": "A: ______ the boys ______ a good time at the science camp last weekend? B: No, they didn't. The camp ______ very boring.",
        "options": {
            "A": "Were ; have ; was",
            "B": "Did ; have ; was",
            "C": "Did ; had ; were",
            "D": "Were ; had ; was",
        },
    },
    {
        "num": 7,
        "text": "A: Your three uncles are very tall and strong. ______ they ______ on the school basketball team last year? B: Yes, they were.",
        "options": {
            "A": "Were ; both",
            "B": "Did ; all",
            "C": "Were ; all",
            "D": "Did ; both",
        },
    },
    {
        "num": 8,
        "text": "Mom usually ______ the keys on the dining table, but she ______ them in her bag this morning.",
        "options": {
            "A": "puts ; put",
            "B": "put ; put",
            "C": "puts ; puts",
            "D": "put ; puts",
        },
    },
    {
        "num": 9,
        "text": "My grandfather usually walks his dog in the park ______ the morning, but he didn't go out ______ yesterday morning because of the heavy rain.",
        "options": {"A": "in ; on", "B": "in ; X", "C": "on ; in", "D": "on ; X"},
    },
    {
        "num": 10,
        "text": "______ any milk in those three big plastic bottles this morning? The baby was very hungry.",
        "options": {
            "A": "Was there",
            "B": "Were there",
            "C": "Did they have",
            "D": "Are there",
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
hdr = doc.add_paragraph()
add_run(hdr, "I. 綜合選擇 (20%)　(每題 2 分)", bold=True, size=12)

for q in QUESTIONS:
    fmt.write_question(doc, q["num"], q["text"], q["options"])

doc.save(OUTPUT_FILE)
print(f"OK B卷 Q1–10 已附加至 {OUTPUT_FILE}")
