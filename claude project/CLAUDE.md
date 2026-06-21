# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## 專案概述

明道國中英文科三段考備題系統。本專案的核心是一組 Claude subagent，每個 agent 對應考卷的一個大題，負責根據翰林版國二英語 Unit 5–6 的內容自動出題。

## 段考結構（國二下三段考）

| 大題 | 題型 | 占分 | Agent |
|------|------|------|-------|
| I | 綜合選擇（文法） | 20% | `mingdao-jc-english-quiz` |
| II | 字彙書選擇 | 10% | `mingdao-vocab-choice` |
| III | 雜誌字彙題 | 10% | `mingdao-magazine-fill` |
| IV | 雜誌克漏字選擇 | 12% | `mingdao-magazine-fill` |
| V | 閱讀測驗 | 18% | `mingdao-jc-reading-quiz` |
| VI | 文意字彙 | 14% | `mingdao-context-vocab` |
| VII | 整句式翻譯 | 16% | `mingdao-translation` |

## Agent 使用方式

直接在對話中描述需求，系統會自動派對應的 agent：

```
幫我出Unit 5-6字彙書選擇題10題       → mingdao-vocab-choice
幫我出雜誌字彙題和克漏字             → mingdao-magazine-fill
幫我出文意字彙7題                     → mingdao-context-vocab
幫我出整句式翻譯4題，以片語為主       → mingdao-translation
貼上文章素材，改寫成閱讀測驗          → mingdao-jc-reading-quiz
```

## 出題規則（所有 agent 共同遵守）

### 時態禁令
- ❌ 現在完成式（have/has + p.p.）= 國三第五冊，絕對超綱
- ❌ 過去完成式（had + p.p.）= 國三，絕對超綱
- ✅ 可用：現在式、過去式、未來式（will）、助動詞（can/should/may/would）

### 字彙範圍
- 教育部國中英語 2000 字 **＋** 翰林版 Unit 5–6 教材中出現的任何字（含 ginger、stereotype、gender 等）
- 判斷方式：字彙出現在 `國二三段出處.md` 即可用於所有題型

### 附加問句規則
- 附加問句由**主要子句**的主詞與動詞決定
- because / although / if / when 等從屬子句不影響附加問句形式
- 含 never / seldom → 主句雖為肯定形式，但附加問句用**肯定**（例：is he?，非 isn't he?）

### 閱讀測驗（Section V）
- 改寫後字數：280–350 字
- Key Vocabulary **最多 3 個**；超出者必須進一步替換用字
- 格式：`Key Vocabulary` 置於文章末尾，`英文詞 中文釋義` 各佔一行

## 考卷範圍來源

`國二三段出處.md` — 翰林版 Unit 5–6 完整語法與字彙整理，是所有 agent 的出題依據。

## 閱讀測驗 Word 排版工具

將 `mingdao-jc-reading-quiz` 的輸出貼入 `input.txt`，修改 `exam_formatter.py` 頂端的 `CONFIG`，執行：

```
python exam_formatter.py
```

產出 `exam_output_v3.docx`，直接用 Word 開啟。
執行前確認 `exam_output_v3.docx` 未在 Word 中開啟（否則會出現 PermissionError）。

`input.txt` 需包含完整的 `## 改寫文章` 與 `## 閱讀測驗` 兩個區塊，支援同時貼入兩篇。

## 試題資料庫

`試題資料庫.md` — 儲存已完成的題目，供組卷與複查使用。
