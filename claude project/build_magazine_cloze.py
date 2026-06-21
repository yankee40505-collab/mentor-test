#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""產出雜誌克漏字 (12%) 四篇文章的 docx，Q3/4/5/12 已改為詞性變化＋易混淆字義設計"""

import os
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
import fmt

os.chdir(os.path.dirname(os.path.abspath(__file__)))
OUTPUT_FILE = "exam_output_magazine_cloze.docx"

PASSAGES = [
    {
        "title": "Gray Areas on Google Maps",
        "body": (
            "Google Maps is a great tool that lets us ___ (1) ___ the world from high above. "
            "The images come from machines in space and planes in the air. However, in some "
            "places, something strange happens when you zoom in. Some areas appear ___ (2) ___ and "
            "are hard to see clearly. These gray areas show up for different reasons. Sometimes, "
            "they appear on purpose because some countries want to keep their ___ (3) ___ bases and "
            "important government places secret. That protects them and keeps other people away. "
            "The images can also be old, making it hard to get a clear picture. Or, the weather, "
            "such as big storm clouds, may block the view from high above."
        ),
        "questions": [
            (1, {"A": "reach", "B": "view", "C": "explore", "D": "search"}),
            (2, {"A": "foreign", "B": "blank", "C": "remote", "D": "hazy"}),
            (3, {"A": "private", "B": "local", "C": "modern", "D": "military"}),
        ],
    },
    {
        "title": "Having Foresight",
        "body": (
            "There are many valuable skills people should develop to be successful. A big one is "
            "foresight — the ability to see what is ___ (4) ___ to happen in the future. When you "
            "have foresight, you can correctly judge what changes are coming before they arrive. "
            "Picture this: a big tech company is moving to your area. You don't complain. Instead, "
            "you notice the chance and take action early. That's having foresight. We all have "
            "different degrees of it. Some of us were born with a talent for spotting danger or "
            "chances. Others develop it over time through experience. To improve our foresight, we "
            "should keep up with ___ (5) ___ events and notice the ___ (6) ___ that may shape our lives in "
            "the future."
        ),
        "questions": [
            (4, {"A": "important", "B": "common", "C": "likely", "D": "necessary"}),
            (5, {"A": "social", "B": "major", "C": "global", "D": "current"}),
            (6, {"A": "treatments", "B": "habits", "C": "patterns", "D": "signs"}),
        ],
    },
    {
        "title": "Sleep Tourism: Traveling to Sleep",
        "body": (
            "Sleep tourism is on the rise as more and more people travel to get better sleep. "
            "Instead of seeing new sights, these travelers go to special hotels and wellness "
            "centers. There, getting a good night's sleep ___ (7) ___. The rooms block out all light "
            "and sound to help guests relax. Many hotels also offer spa services and personal "
            "plans to make sure their guests fall asleep quickly and stay asleep all night. Smart "
            "beds even ___ (8) ___ people's sleep quality and share the results with them. With the "
            "help of the latest technology, such as AI and VR, sleep tourists can enjoy a more "
            "peaceful night's rest. Thanks to sleep tourism, travelers feel healthier and better "
            "able to ___ (9) ___ the stress in their daily lives."
        ),
        "questions": [
            (7, {"A": "goes up", "B": "takes the lead", "C": "falls asleep", "D": "comes first"}),
            (8, {"A": "picture", "B": "predict", "C": "measure", "D": "guess"}),
            (9, {"A": "block out", "B": "deal with", "C": "zoom in on", "D": "look out for"}),
        ],
    },
    {
        "title": "Minions & Monsters",
        "body": (
            "It's the 1920s, and the Minions are in Hollywood with big dreams. They have their "
            "sights on making their own monster movie. There is just one problem — they don't "
            "have any monsters. So, the Minions decide to use magic. They bring to life a small "
            "green ___ (10) ___, and it knows where the scariest monsters are hiding. With its help, "
            "the Minions go in search of those monsters. Before long, they find many amazing "
            "things, such as sea ___ (11) ___, a giant pink bunny, and more. However, the monsters "
            "have a mind of their own. They start going around and destroying things everywhere. "
            "It seems ___ (12) ___ to stop them at first, but the Minions must work together to save "
            "the planet."
        ),
        "questions": [
            (10, {"A": "bunny", "B": "sprite", "C": "creature", "D": "elf"}),
            (11, {"A": "beasts", "B": "treasures", "C": "shells", "D": "serpents"}),
            (12, {"A": "simple", "B": "easy", "C": "tough", "D": "impossible"}),
        ],
    },
]


def build():
    doc = Document()
    for sec in doc.sections:
        sec.top_margin    = Cm(2.0)
        sec.bottom_margin = Cm(2.0)
        sec.left_margin   = Cm(2.5)
        sec.right_margin  = Cm(2.5)

    hdr = doc.add_paragraph()
    fmt.add_run(hdr, "IV. 雜誌克漏字選擇 (12%)　(每題 1 分)　【明道】", bold=True, size=12)
    doc.add_paragraph()

    for passage in PASSAGES:
        tp = doc.add_paragraph()
        tp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fmt.add_run(tp, passage["title"], bold=True, size=12)

        bp = doc.add_paragraph()
        bp.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        bp.paragraph_format.first_line_indent = Cm(0.75)
        fmt.add_run(bp, passage["body"], size=11)

        doc.add_paragraph()
        for num, opts in passage["questions"]:
            qp = doc.add_paragraph()
            opts_str = "    ".join(f"({l}) {opts[l]}" for l in "ABCD")
            fmt.add_run(qp, f"(    ) {num}. {opts_str}", size=11)
        doc.add_paragraph()

    doc.save(OUTPUT_FILE)
    print(f"OK 已輸出：{OUTPUT_FILE}")


if __name__ == "__main__":
    build()
