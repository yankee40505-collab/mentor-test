#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
將字彙書選擇題(曉明 Q32–Q41)和文意字彙(明道衛道 Q34–Q43)
附加至 exam_output_v3.docx
"""

import os
os.chdir(os.path.dirname(os.path.abspath(__file__)))

from docx import Document
from docx.shared import Pt, Cm
import fmt

OUTPUT_FILE = "exam_output_v3.docx"

MCQ = [
    {
        "num": 32,
        "text": "My father never takes medicine when he gets a cold. He always uses honey and lemon to _______ it instead.",
        "options": {"A": "treat", "B": "allow", "C": "define", "D": "expect"},
    },
    {
        "num": 33,
        "text": "Tina has a bad _______, so her mother told her not to eat cold ice cream or drink cold water.",
        "options": {"A": "headache", "B": "sore throat", "C": "fever", "D": "stomachache"},
    },
    {
        "num": 34,
        "text": "Kevin worked very hard on his project. He was _______ to finish it before the deadline, so his teacher gave him full marks.",
        "options": {"A": "honest", "B": "excellent", "C": "able", "D": "common"},
    },
    {
        "num": 35,
        "text": 'Ms. Lin said, "Making _______ is a normal part of learning. What matters is that you learn from them."',
        "options": {"A": "excuses", "B": "grades", "C": "mistakes", "D": "points"},
    },
    {
        "num": 36,
        "text": "My little sister never _______ eating vegetables, but she finished all of them tonight because she wanted dessert.",
        "options": {"A": "feels like", "B": "allows", "C": "expects", "D": "fails"},
    },
    {
        "num": 37,
        "text": "The school science fair is just _______, so our team must practice every day this week.",
        "options": {"A": "to the full", "B": "around the corner", "C": "in common", "D": "on hold"},
    },
    {
        "num": 38,
        "text": "Ginger is one of the most _______ home medicines for a cough. Many families keep some at home.",
        "options": {"A": "sharp", "B": "common", "C": "honest", "D": "simple"},
    },
    {
        "num": 39,
        "text": "Don't let your fear of speaking in public _______ you _______. Try your best every time you get the chance.",
        "options": {"A": "count...in", "B": "hold...back", "C": "lead...to", "D": "power...up"},
    },
    {
        "num": 40,
        "text": "Brian got a high _______ on the final math test, so his parents took him out for a big dinner to celebrate.",
        "options": {"A": "excuse", "B": "angle", "C": "grade", "D": "root"},
    },
    {
        "num": 41,
        "text": "_______ the new student speaks very little English, I think we should still count her in for our group project.",
        "options": {"A": "Until", "B": "Although", "C": "Probably", "D": "Actually"},
    },
]

VOCAB = [
    {"num": 34, "hint": "s_________e",
     "sentence": "After eating too much junk food at the night market, Kevin had a bad ____________ and had to go home early."},
    {"num": 35, "hint": "f_____r",
     "sentence": "Linda felt very hot and tired, so her mom checked her temperature. She had a high ____________ and needed to stay home."},
    {"num": 36, "hint": "a_____w",
     "sentence": "The teacher does not ____________ students to use phones in class. They must put their phones away before the test begins."},
    {"num": 37, "hint": "p_______y",
     "sentence": "The sky looks dark and cloudy, and I just heard thunder. It will ____________ rain soon."},
    {"num": 38, "hint": "h_____t",
     "sentence": "Max made a mistake on the test, but he told the teacher the truth. His ____________ answer surprised everyone in the class."},
    {"num": 39, "hint": "t_____t",
     "sentence": "The doctor said that drinking warm honey and lemon is a great way to ____________ a sore throat at home. It is helpful and tastes good."},
    {"num": 40, "hint": "e_______n",
     "sentence": "When the teacher asked Jake to ____________ why he was late, he said his bike had a flat tire and he had to walk to school."},
    {"num": 41, "hint": "m_______e",
     "sentence": "Peter made a big ____________ on the science test. He put the wrong label on the diagram and lost five points."},
    {"num": 42, "hint": "e_____e",
     "sentence": "Lucy always has an ____________ when she doesn't finish her homework. Today she said she was too tired, but the teacher didn't accept it."},
    {"num": 43, "hint": "e_____t",
     "sentence": "Sam didn't ____________ to do well on the math test, but he got a high score. He was very surprised by the result."},
]

HANG = fmt.HANG


def add_run(para, text, bold=False, size=11):
    run = para.add_run(text)
    run.bold = bold
    run.font.size = Pt(size)
    run.font.name = "Times New Roman"
    return run


doc = Document(OUTPUT_FILE)

# ── 字彙書選擇題（曉明）─────────────────────────────────────────
doc.add_paragraph()
hdr1 = doc.add_paragraph()
add_run(hdr1, "II. 字彙書選擇 (10%)　(每題 1 分)　【曉明】", bold=True, size=12)

for q in MCQ:
    fmt.write_question(doc, q["num"], q["text"], q["options"])

# ── 文意字彙（明道、衛道）──────────────────────────────────────
doc.add_paragraph()
hdr2 = doc.add_paragraph()
add_run(hdr2, "VI. 文意字彙 (14%)　(每題 2 分)　【明道、衛道】", bold=True, size=12)

for v in VOCAB:
    vp = doc.add_paragraph()
    vp.paragraph_format.left_indent       = HANG
    vp.paragraph_format.first_line_indent = -HANG
    add_run(vp, f"{v['num']}. （{v['hint']}）　{v['sentence']}", size=11)

doc.save(OUTPUT_FILE)
print(f"OK 字彙書選擇題(Q32–Q41)與文意字彙(Q34–Q43)已附加至 {OUTPUT_FILE}")
