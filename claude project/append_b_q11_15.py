#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""將 B 卷綜合選擇題 Q11–15 附加至 exam_output_v3.docx"""

import os
os.chdir(os.path.dirname(os.path.abspath(__file__)))

from docx import Document
import fmt

OUTPUT_FILE = "exam_output_v3.docx"

QUESTIONS = [
    {
        "num": 11,
        "text": "A: Who ______ the students to the mountain last weekend? B: Mr. Chen ______. He also ______ them a lot of useful things about nature.",
        "options": {
            "A": "led ; did ; taught",
            "B": "lead ; did ; taught",
            "C": "led ; was ; teached",
            "D": "leaded ; did ; taught",
        },
    },
    {
        "num": 12,
        "text": "Which of the following sentences is logically and grammatically CORRECT?",
        "options": {
            "A": "Because the English class began ten minutes ago, so the students ran into the classroom.",
            "B": "The two young sisters got lots of people together and cleaned up the beaches two years ago.",
            "C": "The old man didn't brought the heavy package inside, so it is still at the door.",
            "D": "The little boy was very hungry, so he eats a lot of snacks ten minutes ago.",
        },
    },
    {
        "num": 13,
        "text": "Which of the following sentences is logically and grammatically CORRECT?",
        "options": {
            "A": "Because the river was very dirty, so the students worked hard to clean it up.",
            "B": "The little girl was only eight years old, but she led her friends to clean up the beach.",
            "C": "We didn't kept the old computer, and we threw it away last night.",
            "D": "There was many beautiful lakes and mountains on the island.",
        },
    },
    {
        "num": 14,
        "text": "______ a lot of cold water in those three big plastic bottles ten minutes ago. Who ______ it all?",
        "options": {
            "A": "There was ; drank",
            "B": "There were ; drank",
            "C": "It was ; drink",
            "D": "There was ; drink",
        },
    },
    {
        "num": 15,
        "text": "______ a lot of healthy food in those three big plastic boxes ten minutes ______, but the hungry kids ______ it all.",
        "options": {
            "A": "There was ; ago ; ate",
            "B": "There were ; before ; ate",
            "C": "There was ; ago ; eat",
            "D": "There were ; ago ; ate",
        },
    },
]

doc = Document(OUTPUT_FILE)

for q in QUESTIONS:
    fmt.write_question(doc, q["num"], q["text"], q["options"])

doc.save(OUTPUT_FILE)
print(f"OK B卷 Q11–15 已附加至 {OUTPUT_FILE}")
