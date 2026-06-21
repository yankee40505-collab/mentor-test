#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""將字彙書選擇題 Q32–41 附加至 exam_output_v3.docx"""

import os
os.chdir(os.path.dirname(os.path.abspath(__file__)))

from docx import Document
from docx.shared import Pt
import fmt

OUTPUT_FILE = "exam_output_v3.docx"

QUESTIONS = [
    {
        "num": 32,
        "text": "Mr. Lin is going to Japan for five days. He needs a big ______ to put all his clothes and shoes inside.",
        "options": {"A": "suitcase", "B": "package", "C": "museum", "D": "program"},
    },
    {
        "num": 33,
        "text": "The old king is very ______. When people have difficult problems, he always gives them good ideas to fix them.",
        "options": {"A": "lazy", "B": "wise", "C": "poor", "D": "plastic"},
    },
    {
        "num": 34,
        "text": "It is not a good idea to ______ away those bags. We can wash them and use them again to save the Earth.",
        "options": {"A": "throw", "B": "save", "C": "keep", "D": "collect"},
    },
    {
        "num": 35,
        "text": "People cannot catch or kill the birds in this forest because the government made a new ______ to protect them.",
        "options": {"A": "law", "B": "snack", "C": "language", "D": "truth"},
    },
    {
        "num": 36,
        "text": "It is not ______ for a dog to fly in the sky like a bird. That only happens in movies or books.",
        "options": {"A": "possible", "B": "bright", "C": "important", "D": "wrong"},
    },
    {
        "num": 37,
        "text": "The water in the ______ is very clear, but it is too small for people to swim or row a boat inside.",
        "options": {"A": "pond", "B": "beach", "C": "island", "D": "airport"},
    },
    {
        "num": 38,
        "text": "A: Are you really going to give me all your money? B: No! I am just ______. I still need the money to buy food.",
        "options": {"A": "kidding", "B": "visiting", "C": "sharing", "D": "hunting"},
    },
    {
        "num": 39,
        "text": "The students worked hard to ______ old clothes and toys, and they gave them to the poor kids in the mountains.",
        "options": {"A": "collect", "B": "climb", "C": "learn", "D": "lead"},
    },
    {
        "num": 40,
        "text": "Please don't tell lies (說謊) to your parents. You should tell them the ______, or they will be very sad.",
        "options": {"A": "truth", "B": "value", "C": "lesson", "D": "story"},
    },
    {
        "num": 41,
        "text": "There were ten pieces of cake on the table, but my hungry brother ate ______ of them. Now there are only five left.",
        "options": {"A": "half", "B": "camp", "C": "science", "D": "art"},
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
print(f"OK Q32–41 已附加至 {OUTPUT_FILE}")
