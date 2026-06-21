#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""將綜合選擇題 Q5–Q15（A卷原題）附加至 exam_output_v3.docx"""

import os
os.chdir(os.path.dirname(os.path.abspath(__file__)))

from docx import Document
from docx.shared import Pt
import fmt

OUTPUT_FILE = "exam_output_v3.docx"

QUESTIONS = [
    {
        "num": 5,
        "text": "There are three nurses in the hospital. _____ of them _____ great care of the patients, but the other one just stands there doing nothing. That means _____ of them are helpful.",
        "options": {"A": "Two ; take ; not all", "B": "Both ; takes ; neither", "C": "Some ; takes ; not both", "D": "All ; take ; none"},
    },
    {
        "num": 6,
        "text": "_____ Emily had a terrible stomachache, she didn't _____ going to the hospital and only rested at home to edit the podcast videos.",
        "options": {"A": "Although ; want", "B": "Though ; feel like", "C": "Because ; feel like", "D": "Although ; would like"},
    },
    {
        "num": 7,
        "text": "My grandparents are both over 80 years old. _____ of them _____ in the pink. In fact, they have to go to the hospital to see a doctor every week.",
        "options": {"A": "Neither ; is", "B": "Not both ; are", "C": "None ; is", "D": "Both ; aren't"},
    },
    {
        "num": 8,
        "text": "Which of the following sentences is CORRECT?",
        "options": {
            "A": "Many of the medicine on the desk is for my sore throat.",
            "B": "Although the player had a bad cold, but he still played in the game.",
            "C": "Few of the food at the night market looks clean, so I don't want to eat any.",
            "D": "Though both of the sick boys have a high fever, neither of them wants to take the medicine.",
        },
    },
    {
        "num": 9,
        "text": "Most of the students caught a bad flu after the school trip. _____ of them _____ in the pink right now.",
        "options": {"A": "Few ; are", "B": "A few ; is", "C": "Little ; are", "D": "A little ; is"},
    },
    {
        "num": 10,
        "text": "_____ the weather was terrible, _____ of my parents wanted to stay home. They still went out to the stadium to support the Chinese Taipei baseball team.",
        "options": {"A": "Although ; both", "B": "Because ; none", "C": "Though ; neither", "D": "Although ; none"},
    },
    {
        "num": 11,
        "text": "Everyone thought the medicine was too old to be useful. _____, it worked perfectly and saved the sick man's life.",
        "options": {"A": "Probably", "B": "Hardly", "C": "Actually", "D": "Finally"},
    },
    {
        "num": 12,
        "text": '"What\'s the matter with you? You don\'t look _____ at all." "I have a terrible stomachache and a fever."',
        "options": {"A": "well", "B": "good", "C": "health", "D": "pink"},
    },
    {
        "num": 13,
        "text": "After the serious car accident, the driver had to go under the _____ right away to save his life.",
        "options": {"A": "table", "B": "weather", "C": "knife", "D": "treatment"},
    },
    {
        "num": 14,
        "text": "If you want to _____ up your smartphone, you need to plug it in first. It has no battery left.",
        "options": {"A": "wake", "B": "power", "C": "treat", "D": "turn"},
    },
    {
        "num": 15,
        "text": '"Kevin didn\'t sleep last night because he was taking care of his sick dog." "Oh, that _____ it. No wonder he fell asleep in class today."',
        "options": {"A": "reasons", "B": "treats", "C": "matters", "D": "explains"},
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
print(f"OK Q5–Q15 已附加至 {OUTPUT_FILE}")
