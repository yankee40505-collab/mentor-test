#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
明道國中三段考答案卷產生器
修改 EXAM_VERSION 切換 A / B 卷，執行後輸出 answer_key_A.docx 或 answer_key_B.docx
"""

from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
import fmt

# ── 切換卷別 ─────────────────────────────────────────────────
EXAM_VERSION = "A"   # "A" 或 "B"

# ── 各卷資料 ─────────────────────────────────────────────────
DATA = {
    "A": {
        "title":   "0611　國二 A 卷　解答",
        "output":  "answer_key_A.docx",

        # 三校共同
        "sec_I":   list("BBAAABADACCACBD"),      # 1–15
        "sec_II":  list("ABCDABBCBCBACCAC"),      # 16–31
        "sec_III": list("ABCCABBBCB"),            # 32–41 【曉明】
        "sec_IV":  ["stomachache","fever","allow","probably","honest",
                    "treat","explain","mistake","excuse","expect"],  # 42–51

        # 書寫題
        "written_label": "【曉明・衛道】　依提示作答",
        "written": [
            "We heard (that) the old man went under the knife yesterday.",
            "I don't believe that the new medicine is useful for a sore throat, is it?",
            "The teacher didn't know (that) most of the students caught a bad cold.",
            "Few of the players on the school team passed the test, did they?",
            "No, they didn't. They didn't push the boy into making an excuse.",
        ],
        "trans_label": "【明道】　整句式翻譯",
        "translation": [
            "Most of the nurses in the hospital take good care of the patients, don't they?",
            "The weather is terrible today, so neither of my brothers feels / feel like going out.",
            "Although the old man went under the knife last week, he is in the pink now.",
            "Many students use dark chocolate as a snack to power up their brains.",
            "The young girl is able to live life to the full because she never lets gender stereotypes hold her back.",
        ],

        # 明道
        "vocab_choice_md": list("ADBCADBCAD"),
        "mag_mcq_md":      list("FCHDIFGHDI"),
        "mag_cloze_md":    list("CBDCDCDCBCAD"),

        # 衛道
        "mag_mcq_wd":   list("EHCBDJGHFE"),
        "mag_cloze_wd": list("DABCDADCBABC"),
    },

    "B": {
        "title":   "0611　國二 B 卷　解答",
        "output":  "answer_key_B.docx",

        # 三校共同
        "sec_I":   list("AABDBBCAACBCCDB"),      # 1–15
        "sec_II":  list("CCCBCBBCCBCAACBD"),      # 16–31
        "sec_III": list("BCBDACACBC"),            # 32–41 【曉明】
        "sec_IV":  ["headache","treat","explain","sharp","mistake",
                    "excuse","define","fresh","angle","grade"],      # 42–51

        # 書寫題
        "written_label": "【曉明】　依提示作答",
        "written": [
            "The doctor believes (that) the new medicine is useful for a sore throat.",
            "Emily is sorry (that) she forgot her best friend's birthday.",
            "Let's count Cody in, shall we?",
            "Neither of these two boys likes / like dark chocolate, do they?",
            "Please don't laugh at others' gender, will you?",
        ],
        "trans_label": "【明道・衛道】　整句式翻譯",
        "translation": [
            "The test is just around the corner. I don't think (that) you will count me in, will you?",
            "Please keep in mind that laughing at others' gender might lead to serious mistakes.",
            "No one pushed you into making excuses, did they?",
            "Take the famous designer for example. He always sees things from different angles.",
            "Few of the students passed the math test, did they?",
        ],

        # 明道
        "vocab_choice_md": list("CADBABCCDB"),
        "mag_mcq_md":      list("JHICEHGJFB"),
        "mag_cloze_md":    list("ABDBDCACABCD"),

        # 衛道
        "mag_mcq_wd":   list("CFDGJIEFBC"),
        "mag_cloze_wd": list("CADBACBDADBC"),
    },
}


# ── 排版工具 ─────────────────────────────────────────────────

def heading(doc, text, size=12, bold=True, space_before=6):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after  = Pt(2)
    fmt.add_run(p, text, bold=bold, size=size)
    return p


def mcq_row(doc, answers, start_num, per_row=10):
    items = [(start_num + i, a) for i, a in enumerate(answers)]
    for i in range(0, len(items), per_row):
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Cm(0.5)
        p.paragraph_format.space_after = Pt(1)
        chunk = items[i:i + per_row]
        fmt.add_run(p, "　".join(f"{n}. {a}" for n, a in chunk), size=11)


def vocab_row(doc, words, start_num, per_row=5):
    items = [(start_num + i, w) for i, w in enumerate(words)]
    for i in range(0, len(items), per_row):
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Cm(0.5)
        p.paragraph_format.space_after = Pt(1)
        chunk = items[i:i + per_row]
        fmt.add_run(p, "　　".join(f"{n}. {w}" for n, w in chunk), size=11)


def written_list(doc, sentences, start_num):
    for i, text in enumerate(sentences):
        p = doc.add_paragraph()
        p.paragraph_format.left_indent       = Cm(1.5)
        p.paragraph_format.first_line_indent = Cm(-1.5)
        p.paragraph_format.space_after       = Pt(2)
        fmt.add_run(p, f"{start_num + i}.  {text}", size=11)


def divider(doc):
    p = doc.add_paragraph()
    fmt.add_run(p, "─" * 50, size=9)
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after  = Pt(4)


# ── 主建構 ─────────────────────────────────────────────────

def build(d):
    doc = Document()
    for sec in doc.sections:
        sec.top_margin    = Cm(2.0)
        sec.bottom_margin = Cm(2.0)
        sec.left_margin   = Cm(2.5)
        sec.right_margin  = Cm(2.5)

    h = doc.add_paragraph()
    h.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fmt.add_run(h, d["title"], bold=True, size=15)

    # ── 三校共同 ─────────────────────────────────────────────
    divider(doc)
    heading(doc, "三校共同", size=12)

    heading(doc, "一、綜合選擇（文法選擇）　1–15 題", size=11)
    mcq_row(doc, d["sec_I"], start_num=1)

    heading(doc, "二、閱讀測驗　16–31 題", size=11)
    mcq_row(doc, d["sec_II"], start_num=16)

    heading(doc, "三、單字選擇【曉明】　32–41 題", size=11)
    mcq_row(doc, d["sec_III"], start_num=32)

    heading(doc, "四、文意字彙【明道・衛道】　42–51 題", size=11)
    vocab_row(doc, d["sec_IV"], start_num=42)

    # ── 書寫題 ───────────────────────────────────────────────
    divider(doc)
    heading(doc, d["written_label"], size=12)
    written_list(doc, d["written"], start_num=1)

    # ── 明道 ─────────────────────────────────────────────────
    divider(doc)
    heading(doc, d["trans_label"], size=12)
    written_list(doc, d["translation"], start_num=6)

    heading(doc, "【明道】　字彙書選擇　(10%)", size=11)
    mcq_row(doc, d["vocab_choice_md"], start_num=1)

    heading(doc, "【明道】　雜誌選擇題　(10%)", size=11)
    mcq_row(doc, d["mag_mcq_md"], start_num=1)

    heading(doc, "【明道】　雜誌克漏字　(10%)", size=11)
    mcq_row(doc, d["mag_cloze_md"], start_num=1)

    # ── 衛道 ─────────────────────────────────────────────────
    divider(doc)
    heading(doc, "【衛道】　雜誌選擇題　(10%)", size=12)
    mcq_row(doc, d["mag_mcq_wd"], start_num=1)

    heading(doc, "【衛道】　雜誌克漏字　(10%)", size=11)
    mcq_row(doc, d["mag_cloze_wd"], start_num=1)

    doc.save(d["output"])
    print(f"OK 已輸出：{d['output']}")


if __name__ == "__main__":
    build(DATA[EXAM_VERSION])
