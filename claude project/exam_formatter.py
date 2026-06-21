#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
明道國中三段考全卷 Word 排版工具
input.txt 各大題用 ## SECTION_X 標記，執行後產出 exam_output_v3.docx
"""

import re, os, sys
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
import fmt

# ============================================================
CONFIG = {
    "school":    "明道中學",
    "year":      "114",
    "semester":  "第二學期",
    "exam_type": "第三次定期評量",
    "grade":     "國二",
    "subject":   "英文",
}

SECTIONS_META = {
    "I":   ("綜合選擇題（句型練習）", 16, 2),
    "II":  ("字彙書選擇",             10, 1),
    "III": ("雜誌字彙題",             10, 1),
    "IV":  ("雜誌克漏字選擇",         12, 1),
    "V":   ("閱讀測驗",               18, 2),
    "VII": ("整句式翻譯",             16, 4),
}

INPUT_FILE  = "input.txt"
OUTPUT_FILE = "exam_output_v3.docx"
# ============================================================


def split_sections(raw):
    parts = re.split(r'## SECTION_([IVX]+)\s*\n', raw)
    sections = {}
    for i in range(1, len(parts), 2):
        label   = parts[i].strip()
        content = parts[i+1] if i+1 < len(parts) else ""
        sections[label] = content.strip()
    return sections


# ── Section I: sentence transformation ──────────────────────

def parse_section_I(text):
    items = []
    lines = [l.strip() for l in text.splitlines() if l.strip()]
    i = 0
    while i < len(lines):
        m = re.match(r'^(\d+)\.\s+(.+)', lines[i])
        if m:
            sentence = m.group(2)
            instr = ""
            if i + 1 < len(lines) and lines[i+1].startswith('（'):
                instr = lines[i+1]
                i += 2
            else:
                i += 1
            items.append((sentence, instr))
        else:
            i += 1
    return items


def write_section_I(doc, items):
    HANG = Cm(1.5)
    p = doc.add_paragraph()
    fmt.add_run(p, "請依括號內說明改寫句子。", size=11)

    for idx, (sentence, instr) in enumerate(items):
        doc.add_paragraph()
        qp = doc.add_paragraph()
        qp.paragraph_format.left_indent = HANG
        qp.paragraph_format.first_line_indent = -HANG
        fmt.add_run(qp, f"{idx+1}.  {sentence}", size=11)
        if instr:
            ip = doc.add_paragraph()
            ip.paragraph_format.left_indent = Cm(2.0)
            fmt.add_run(ip, instr, size=10)
        al = doc.add_paragraph()
        al.paragraph_format.left_indent = Cm(2.0)
        fmt.add_run(al, "→  " + "_" * 55, size=11)


# ── Section II: vocabulary MCQ ───────────────────────────────

def parse_mcq_line(line):
    m = re.match(r'(?:\(\s*\)\s*)?(\d+)\.\s+(.+)', line.strip())
    if not m:
        return None
    rest = m.group(2)
    opt_parts = re.split(r'\s*\(([ABCD])\)\s*', rest)
    q_text = opt_parts[0].strip()
    opts = {}
    for j in range(1, len(opt_parts) - 1, 2):
        val = opt_parts[j+1].strip() if j+1 < len(opt_parts) else ""
        opts[opt_parts[j]] = val
    if len(opts) == 4:
        return {"num": int(m.group(1)), "text": q_text, "options": opts}
    return None


def parse_section_II(text):
    questions = []
    for line in text.splitlines():
        q = parse_mcq_line(line)
        if q:
            questions.append(q)
    return questions


def write_section_II(doc, questions):
    for q in questions:
        fmt.write_question(doc, q['num'], q['text'], q['options'])


# ── Section III: word bank fill-in ──────────────────────────

def parse_section_III(text):
    groups = []
    current_bank = None
    current_sentences = []
    for line in text.splitlines():
        line = line.strip()
        if not line:
            continue
        if line.upper().startswith('BANK:'):
            if current_bank is not None:
                groups.append((current_bank, current_sentences))
                current_sentences = []
            current_bank = line[5:].strip()
        else:
            m = re.match(r'^(\d+)\.\s+(.+)', line)
            if m and current_bank is not None:
                current_sentences.append((int(m.group(1)), m.group(2)))
    if current_bank is not None and current_sentences:
        groups.append((current_bank, current_sentences))
    return groups


def write_section_III(doc, groups):
    q_num = 1
    for bank_str, sentences in groups:
        bank_stripped = bank_str.strip()
        is_paren    = bool(re.match(r'\([A-J]\)', bank_stripped))
        is_lettered = bool(re.match(r'[A-J]\)', bank_stripped)) and not is_paren

        if is_paren:
            instr = doc.add_paragraph()
            fmt.add_run(instr, "請從字彙區中選出最適合的字彙，將代號填入句中空格。", size=11)
            _p = re.split(r'\s*\(([A-J])\)\s*', bank_stripped)
            items = [(_p[i], _p[i+1].strip()) for i in range(1, len(_p), 2) if i+1 < len(_p)]
            cols = 5
            rows_needed = (len(items) + cols - 1) // cols
            tbl = doc.add_table(rows=rows_needed, cols=cols)
            tbl.style = 'Table Grid'
            for i, (letter, word) in enumerate(items):
                r, c = divmod(i, cols)
                cell = tbl.cell(r, c)
                p = cell.paragraphs[0]
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                run = p.add_run(f"({letter}) {word}")
                run.font.size = Pt(11)
                run.font.name = 'Times New Roman'
            doc.add_paragraph()
            for (_, sent_text) in sentences:
                qp = doc.add_paragraph()
                qp.paragraph_format.left_indent       = Cm(2.0)
                qp.paragraph_format.first_line_indent = Cm(-2.0)
                fmt.add_run(qp, f"{q_num}.  {sent_text}", size=11)
                q_num += 1

        elif is_lettered:
            instr = doc.add_paragraph()
            fmt.add_run(instr, "請將代表字彙的英文字母填入各題前方空格，並將字彙填入句中空格。", size=11)
            _p = re.split(r'\s*([A-J])\)\s*', bank_stripped)
            items = [(_p[i], _p[i+1].strip()) for i in range(1, len(_p), 2) if i+1 < len(_p)]
            cols = 5
            rows_needed = (len(items) + cols - 1) // cols
            tbl = doc.add_table(rows=rows_needed, cols=cols)
            tbl.style = 'Table Grid'
            for i, (letter, word) in enumerate(items):
                r, c = divmod(i, cols)
                cell = tbl.cell(r, c)
                p = cell.paragraphs[0]
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                run = p.add_run(f"({letter}) {word}")
                run.font.size = Pt(11)
                run.font.name = 'Times New Roman'
            doc.add_paragraph()
            for (_, sent_text) in sentences:
                qp = doc.add_paragraph()
                qp.paragraph_format.left_indent       = Cm(2.5)
                qp.paragraph_format.first_line_indent = Cm(-2.5)
                fmt.add_run(qp, f"___  {q_num}.  {sent_text}", size=11)
                q_num += 1

        else:
            instr = doc.add_paragraph()
            fmt.add_run(instr, "請從字彙區中選出最適合的字填入各句空格。（共 10 字，選 5 字）", size=11)
            words = [w.strip() for w in re.split(r'[\s　]+', bank_str) if w.strip()]
            if words:
                cols = 5
                rows_needed = (len(words) + cols - 1) // cols
                tbl = doc.add_table(rows=rows_needed, cols=cols)
                tbl.style = 'Table Grid'
                for i, word in enumerate(words):
                    r, c = divmod(i, cols)
                    cell = tbl.cell(r, c)
                    p = cell.paragraphs[0]
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    run = p.add_run(word)
                    run.font.size = Pt(11)
                    run.font.name = 'Times New Roman'
                doc.add_paragraph()
            for (_, sent_text) in sentences:
                qp = doc.add_paragraph()
                qp.paragraph_format.left_indent       = Cm(2.0)
                qp.paragraph_format.first_line_indent = Cm(-2.0)
                fmt.add_run(qp, f"{q_num}.  {sent_text}", size=11)
                q_num += 1
        doc.add_paragraph()


# ── Section V: cloze reading ─────────────────────────────────

def parse_section_V(text):
    passages = []
    blocks = re.split(r'(【[^】]+】)', text)
    i = 1
    while i < len(blocks):
        title   = re.sub(r'[【】]', '', blocks[i]).strip()
        content = blocks[i+1] if i+1 < len(blocks) else ""

        first_q = re.search(r'\(\s*\)\s*\d+\.', content)
        if first_q:
            body_raw = content[:first_q.start()]
            q_raw    = content[first_q.start():]
        else:
            body_raw = content
            q_raw    = ""

        body_lines = [re.sub(r'_*\s*\((\d+)\)\s*_*', r'___ (\1) ___', l.strip())
                      for l in body_raw.splitlines() if l.strip()]

        questions = []
        q_parts = re.split(r'\(\s*\)\s*(\d+)\.\s*', q_raw)
        for j in range(1, len(q_parts), 2):
            q_body    = q_parts[j+1].strip() if j+1 < len(q_parts) else ""
            opt_parts = re.split(r'\s*\(([ABCD])\)\s*', q_body)
            q_text    = opt_parts[0].strip()
            opts      = {}
            for k in range(1, len(opt_parts) - 1, 2):
                val = opt_parts[k+1].strip() if k+1 < len(opt_parts) else ""
                opts[opt_parts[k]] = val
            if len(opts) >= 4:
                questions.append({
                    "text":    q_text,
                    "options": {l: opts.get(l, "") for l in "ABCD"},
                })
        passages.append({"title": title, "body": body_lines, "questions": questions})
        i += 2
    return passages


CLOZE_TAB_STOPS = (Cm(5.5), Cm(9.0), Cm(12.5))


def write_cloze_question(doc, num, options):
    p = doc.add_paragraph()
    for pos in CLOZE_TAB_STOPS:
        p.paragraph_format.tab_stops.add_tab_stop(pos)
    opts = [f"({l}) {options[l]}" for l in 'ABCD' if l in options]
    text = f"{num}. (    ) " + "\t".join(opts)
    fmt.add_run(p, text, size=11)


def write_section_V(doc, passages):
    q_num = 1
    for passage in passages:
        n_q   = len(passage['questions'])
        rng_p = doc.add_paragraph()
        fmt.add_run(rng_p, f"第 {q_num}–{q_num + n_q - 1} 題", bold=True, size=11)

        if passage['title']:
            tp = doc.add_paragraph()
            tp.alignment = WD_ALIGN_PARAGRAPH.CENTER
            fmt.add_run(tp, f"【{passage['title']}】", bold=True, size=11)

        for i, body_line in enumerate(passage['body']):
            bp = doc.add_paragraph()
            bp.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            text = ("\t" + body_line) if i == 0 else body_line
            fmt.add_run(bp, text, size=11)

        doc.add_paragraph()
        for q in passage['questions']:
            if q['text']:
                fmt.write_question(doc, q_num, q['text'], q['options'])
            else:
                write_cloze_question(doc, q_num, q['options'])
            q_num += 1
        doc.add_paragraph()


# ── Section VII: translation ─────────────────────────────────

def parse_section_VII(text):
    items = []
    for line in text.splitlines():
        m = re.match(r'^(\d+)\.\s+(.+)', line.strip())
        if m:
            items.append((int(m.group(1)), m.group(2)))
    return items


def write_section_VII(doc, items):
    p = doc.add_paragraph()
    fmt.add_run(p, "請將下列中文句子譯成正確且完整的英文。", size=11)
    for num, sentence in items:
        doc.add_paragraph()
        qp = doc.add_paragraph()
        fmt.add_run(qp, f"{num}.  {sentence}", size=11)
        al = doc.add_paragraph()
        al.paragraph_format.left_indent = Cm(0.3)
        fmt.add_run(al, "_" * 70, size=11)


# ── Build ────────────────────────────────────────────────────

def write_section_header(doc, label):
    meta = SECTIONS_META.get(label)
    if not meta:
        return
    title, percent, points = meta
    p = doc.add_paragraph()
    fmt.add_run(p, f"{label}. {title} ({percent}%)　(每題 {points} 分)", bold=True, size=12)


def build_docx(sections_data):
    doc = Document()
    for sec in doc.sections:
        sec.top_margin    = Cm(2.0)
        sec.bottom_margin = Cm(2.0)
        sec.left_margin   = Cm(2.5)
        sec.right_margin  = Cm(2.5)

    h = doc.add_paragraph()
    h.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fmt.add_run(h, CONFIG['school'], bold=True, size=16)

    info = doc.add_paragraph()
    info.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fmt.add_run(info,
        f"民國 {CONFIG['year']} 學年度　{CONFIG['semester']}　"
        f"{CONFIG['grade']} {CONFIG['subject']}　{CONFIG['exam_type']}",
        size=11)
    doc.add_paragraph()

    for label in ["I", "II", "III", "IV", "V", "VII"]:
        if label not in sections_data:
            continue
        write_section_header(doc, label)
        content = sections_data[label]
        if label == "I":
            write_section_I(doc, parse_section_I(content))
        elif label == "II":
            write_section_II(doc, parse_section_II(content))
        elif label == "III":
            write_section_III(doc, parse_section_III(content))
        elif label == "IV":
            write_section_V(doc, parse_section_V(content))
        elif label == "V":
            write_section_V(doc, parse_section_V(content))
        elif label == "VII":
            write_section_VII(doc, parse_section_VII(content))
        doc.add_paragraph()

    doc.save(OUTPUT_FILE)
    print(f"OK 完成！已輸出：{OUTPUT_FILE}")


if __name__ == "__main__":
    if not os.path.exists(INPUT_FILE):
        print(f"ERROR 找不到 {INPUT_FILE}")
        sys.exit(1)

    with open(INPUT_FILE, 'r', encoding='utf-8') as f:
        raw = f.read()

    sections_data = split_sections(raw)
    if not sections_data:
        print("ERROR 未找到大題標記（## SECTION_X）")
        sys.exit(1)

    found = [l for l in ["I", "II", "III", "IV", "V", "VII"] if l in sections_data]
    print(f"OK 解析：大題 {', '.join(found)}")
    build_docx(sections_data)
