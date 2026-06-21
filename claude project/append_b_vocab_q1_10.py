#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""將 B 卷字彙選擇題 Q1–10 附加至 exam_output_v3.docx"""

import os
os.chdir(os.path.dirname(os.path.abspath(__file__)))

from docx import Document
from docx.shared import Pt
import fmt

OUTPUT_FILE = "exam_output_v3.docx"

QUESTIONS = [
    {
        "num": 1,
        "text": "The airplane flew high over the green _______, and the pilot could see blue water all around it.",
        "options": {"A": "island", "B": "law", "C": "truth", "D": "package"},
    },
    {
        "num": 2,
        "text": "The young actor didn't _______ for the important show at all, so he made many bad mistakes on stage last night.",
        "options": {"A": "hunt", "B": "collect", "C": "share", "D": "prepare"},
    },
    {
        "num": 3,
        "text": "The doctor said it was not _______ to save the sick dog, but the little girl still didn't give up hope.",
        "options": {"A": "possible", "B": "lazy", "C": "wise", "D": "helpful"},
    },
    {
        "num": 4,
        "text": "The young runner set three clear _______ for the race, but he didn't win any prizes in the end because he hurt his leg.",
        "options": {"A": "goals", "B": "miles", "C": "lakes", "D": "beaches"},
    },
    {
        "num": 5,
        "text": "Welcome to our healthy restaurant! The food here is great and sugar-______, so you won't get fat.",
        "options": {"A": "bright", "B": "poor", "C": "free", "D": "wise"},
    },
    {
        "num": 6,
        "text": "The terrible fire ______ in the beautiful forest last night. Hundreds of animals lost their homes.",
        "options": {"A": "took place", "B": "got together", "C": "threw away", "D": "worked out"},
    },
    {
        "num": 7,
        "text": "The computers in our science camp can understand the human _______, so you can talk to them directly.",
        "options": {"A": "voice", "B": "science", "C": "language", "D": "nature"},
    },
    {
        "num": 8,
        "text": "The beautiful teapot was made by hand, so you cannot find another one like it in the world. It is truly one of a ______.",
        "options": {"A": "kind", "B": "package", "C": "program", "D": "half"},
    },
    {
        "num": 9,
        "text": "The foolish boy lost all his money because he never listened to his parents. He really learned a hard _______ from this mistake.",
        "options": {"A": "lesson", "B": "camp", "C": "value", "D": "program"},
    },
    {
        "num": 10,
        "text": "To be healthy and strong, my grandparents usually ______ at the park for an hour every morning.",
        "options": {"A": "throw away", "B": "work out", "C": "clean up", "D": "give away"},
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
add_run(hdr, "II. 字彙書選擇 (10%)　(每題 1 分)", bold=True, size=12)

for q in QUESTIONS:
    fmt.write_question(doc, q["num"], q["text"], q["options"])

doc.save(OUTPUT_FILE)
print(f"OK B卷字彙 Q1–10 已附加至 {OUTPUT_FILE}")
