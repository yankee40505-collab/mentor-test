#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""將文意字彙 Q42–51 附加至 exam_output_v3.docx"""

import os
os.chdir(os.path.dirname(os.path.abspath(__file__)))

from docx import Document
from docx.shared import Pt
import fmt

OUTPUT_FILE = "exam_output_v3.docx"

VOCAB = [
    {"num": 42, "sentence": "The bus is leaving soon! We only have one m _ _ _ _ e left, so we must run now."},
    {"num": 43, "sentence": "There are many tall trees and wild animals in this dark f _ _ _ _ t, so don't go inside alone."},
    {"num": 44, "sentence": "My dad is going to Japan this morning. He is waiting for his plane at the a _ _ _ _ _ t now."},
    {"num": 45, "sentence": "It took the boys three hours to reach the top of the m _ _ _ _ _ _ n, but they loved the beautiful view there."},
    {"num": 46, "sentence": "The sun is shining, and the sky is clear and b _ _ _ _ t today. Let's go out and play!"},
    {"num": 47, "sentence": "Orion Jean was a great kid. He collected half a m _ _ _ _ _ n books and gave them to the poor children."},
    {"num": 48, "sentence": "The kids watched an exciting TV p _ _ _ _ _ m about sea animals in the living room last night."},
    {"num": 49, "sentence": "It was really a _ _ _ _ _ g that the two little girls cleaned up the dirty beaches. They did a great job!"},
    {"num": 50, "sentence": "This old watch is not expensive, but it has a special v _ _ _ e to me because it was a gift from my grandpa."},
    {"num": 51, "sentence": "Mom bought a large pizza for us, and she asked me to s _ _ _ e it with my two younger brothers."},
]

HANG = fmt.HANG


def add_run(para, text, bold=False, size=11):
    run = para.add_run(text)
    run.bold = bold
    run.font.size = Pt(size)
    run.font.name = "Times New Roman"
    return run


doc = Document(OUTPUT_FILE)

doc.add_paragraph()
hdr = doc.add_paragraph()
add_run(hdr, "VI. 文意字彙 (14%)　(每題 2 分)", bold=True, size=12)

for v in VOCAB:
    vp = doc.add_paragraph()
    vp.paragraph_format.left_indent       = HANG
    vp.paragraph_format.first_line_indent = -HANG
    add_run(vp, f"{v['num']}. _______________　{v['sentence']}", size=11)

doc.save(OUTPUT_FILE)
print(f"OK 文意字彙 Q42–51 已附加至 {OUTPUT_FILE}")
