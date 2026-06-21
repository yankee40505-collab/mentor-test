#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""將綜合選擇題 Q1–Q15 附加至 exam_output_v3.docx"""

import os
os.chdir(os.path.dirname(os.path.abspath(__file__)))

from docx import Document
from docx.shared import Pt
import fmt

OUTPUT_FILE = "exam_output_v3.docx"

QUESTIONS = [
    {
        "num": 1,
        "text": "______ the fresh milk in those three green bottles go bad last night? It smells terrible now.",
        "options": {"A": "Was", "B": "Were", "C": "Did", "D": "Do"},
    },
    {
        "num": 2,
        "text": "A: Who ______ the heavy boxes to the second floor yesterday? B: Peter and Jack ______.",
        "options": {"A": "carry ; did", "B": "carried ; did", "C": "carried ; were", "D": "carry ; carried"},
    },
    {
        "num": 3,
        "text": "______ a lot of rain in Taipei last week, so there ______ many floods (淹水) in the city.",
        "options": {"A": "It was ; were", "B": "There was ; was", "C": "There was ; were", "D": "There were ; were"},
    },
    {
        "num": 4,
        "text": "My dad usually ______ up early to go jogging, but he ______ up late this morning because he was sick.",
        "options": {"A": "wakes ; woke", "B": "woke ; woke", "C": "wakes ; wakes", "D": "woke ; wakes"},
    },
    {
        "num": 5,
        "text": "Which of the following sentences is logically and grammatically CORRECT?",
        "options": {
            "A": "My brother was sick yesterday, so he goes to school this morning.",
            "B": "The kids didn't have any homework last Friday, so they played video games all night.",
            "C": "My mom didn't cooked dinner last night because she was very tired after work.",
            "D": "There was many people in the park yesterday morning.",
        },
    },
    {
        "num": 6,
        "text": "A: ______ you have a good time at the party last night? B: No, I ______ have any friends there, so I went home early.",
        "options": {"A": "Were ; wasn't", "B": "Did ; didn't", "C": "Do ; don't", "D": "Are ; am not"},
    },
    {
        "num": 7,
        "text": "My parents are both English teachers. ______ of them ______ English in a junior high school five years ago.",
        "options": {"A": "All ; teach", "B": "Both ; taught", "C": "All ; taught", "D": "Both ; teach"},
    },
    {
        "num": 8,
        "text": "My sister usually reads comic books in her free time, but she ______ a history book for three hours last night.",
        "options": {"A": "read", "B": "reads", "C": "reading", "D": "is reading"},
    },
    {
        "num": 9,
        "text": "Mr. Wang ______ coffee in the morning, but he drank a glass of milk ______ yesterday morning.",
        "options": {"A": "drinks ; on", "B": "drank ; in", "C": "drinks ; X", "D": "drank ; X"},
    },
    {
        "num": 10,
        "text": "Ten years ago, the small town ______ beautiful, and many people ______ there on weekends.",
        "options": {"A": "was ; go", "B": "is ; went", "C": "was ; went", "D": "is ; go"},
    },
    {
        "num": 11,
        "text": "______ any food in those three big plastic bags yesterday? The kids were very hungry.",
        "options": {"A": "Was there", "B": "Were there", "C": "Did they have", "D": "Are there"},
    },
    {
        "num": 12,
        "text": "Mr. Smith usually ______ a lot of water after jogging, but he ______ a bottle of cold milk this morning.",
        "options": {"A": "drinks ; drank", "B": "drank ; drank", "C": "drinks ; drinks", "D": "drank ; drinks"},
    },
    {
        "num": 13,
        "text": "A: Who ______ the cute dog to the park ten minutes ago? B: My two brothers ______.",
        "options": {"A": "take ; did", "B": "took ; were", "C": "took ; did", "D": "takes ; carried"},
    },
    {
        "num": 14,
        "text": "A: ______ the boys ______ a good time at the science camp last weekend? B: No, they didn't. The camp ______ very boring.",
        "options": {"A": "Were ; have ; was", "B": "Did ; have ; was", "C": "Did ; had ; were", "D": "Were ; had ; was"},
    },
    {
        "num": 15,
        "text": 'Which of the following sentences is logically and grammatically CORRECT?',
        "options": {
            "A": "Because the old man was very poor, so he didn't buy any food.",
            "B": 'Melati and Isabel hated the dirty beach, but they started "Bye Bye Plastic Bags."',
            "C": "Orion Jean didn't stopped his race to kindness, and he helped many people.",
            "D": "There was a lot of trash on the beach, so the kids cleaned it up.",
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
print(f"OK Q1–Q15 已附加至 {OUTPUT_FILE}")
