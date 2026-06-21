# 明道國中閱讀測驗排版工具

## 使用流程

### 第一步：請 Claude 出題
在 Claude Code 對話中貼上文章素材，Claude 會自動派 `mingdao-jc-reading-quiz` agent 產出：
- 改寫後的英文文章（280–350 字，國二程度）
- 2 題閱讀測驗選擇題

### 第二步：貼入 input.txt
把 agent 的輸出（從 `## 改寫文章` 開始到最後一題結束）複製，貼入 `input.txt` 存檔。

- 同一次要排**兩篇**：把兩篇輸出接在一起貼，程式會自動切分。
- 不需要刪掉答案與解析，程式會自動跳過。

### 第三步：修改考卷設定
打開 `exam_formatter.py`，修改頂端的 `CONFIG`：

```python
CONFIG = {
    "school":        "明道中學",
    "year":          "114",         # 民國年
    "semester":      "第二學期",
    "exam_type":     "第一次定期評量",
    "grade":         "國二",
    "subject":       "英文",
    "section_label": "V",           # 閱讀測驗在整份考卷中的大題編號
    "total_percent": 18,            # 閱讀測驗佔總分 %
    "points_per_q":  2,             # 每小題分數
    "start_q_num":   43,            # 本大題第一題的全卷題號
}
```

### 第四步：執行程式
在終端機輸入：

```
python exam_formatter.py
```

產出 `exam_output_v3.docx`，直接用 Word 開啟即可。

---

## 常見問題

**Q：執行時出現 PermissionError**
A：`exam_output.docx` 還在 Word 裡開著，請先關閉再執行。

**Q：出現「解析失敗」**
A：確認 `input.txt` 裡有完整的 `## 改寫文章` 與 `## 閱讀測驗` 兩個區塊。

**Q：想換輸出檔名**
A：修改 `exam_formatter.py` 裡的 `OUTPUT_FILE = "exam_output_v3.docx"`。

---

## 相關檔案

| 檔案 | 用途 |
|------|------|
| `input.txt` | 貼入 agent 輸出的地方 |
| `exam_formatter.py` | 排版程式（含考卷設定） |
| `exam_output_v3.docx` | 產出的 Word 考卷 |
