#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""將閱讀測驗題目 Q16–20 附加至 exam_output_v3.docx"""

import os
os.chdir(os.path.dirname(os.path.abspath(__file__)))

from docx import Document
from docx.shared import Pt
import fmt

OUTPUT_FILE = "exam_output_v3.docx"

QUESTIONS = [
    {
        "num": 16,
        "text": 'In the reading, Pandora thought about the box every day, and "the box was always on her mind." What does the phrase "on her mind" mean?',
        "options": {
            "A": "The box sat on top of her head.",
            "B": "She thought about the box all the time.",
            "C": "She forgot about the box many times.",
            "D": "She felt angry about the box.",
        },
    },
    {
        "num": 17,
        "text": "What can we learn from the story of Pandora's Box?",
        "options": {
            "A": "We should always follow the rules and never ask questions.",
            "B": "Even when bad things happen, hope can help us move on.",
            "C": "Gods are always wise and never make mistakes.",
            "D": "Opening a gift box is always dangerous.",
        },
    },
    {
        "num": 18,
        "text": "Which of the following is TRUE about the housewarming customs in the reading?",
        "options": {
            "A": "In Italy, guests throw bread and salt on the floor for good luck.",
            "B": "In Russia, the family must buy a cat before they move into a new house.",
            "C": "In the Philippines, the new homeowners give rice and coins to their friends.",
            "D": "The housewarming customs in Italy and the Philippines both have something to do with food.",
        },
    },
    {
        "num": 19,
        "text": 'In the third paragraph, Italian guests bring bread and salt because they "carry a very big and warm message." What might be the message?',
        "options": {
            "A": '"Please cook a great dinner for us with the food."',
            "B": '"We hope your family has a rich and happy life here."',
            "C": '"Remember to buy more food and salt for the new house."',
            "D": '"Don\'t eat too much bread, or you will easily go hungry."',
        },
    },
    {
        "num": 20,
        "text": "What might be the best title for this reading?",
        "options": {
            "A": "How to Be a Good Guest at a Housewarming Party",
            "B": "Warm Wishes for New Homes Around the World",
            "C": "The Most Expensive Housewarming Gifts in the World",
            "D": "Why Do People Like to Move to a New House?",
        },
    },
]

doc = Document(OUTPUT_FILE)

for q in QUESTIONS:
    fmt.write_question(doc, q["num"], q["text"], q["options"])

doc.save(OUTPUT_FILE)
print(f"OK Q16–20 已附加至 {OUTPUT_FILE}")
