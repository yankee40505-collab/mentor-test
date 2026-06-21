"""
將 Word (.docx) 轉成 PDF，供 mingdao-answer-key agent 讀取使用。
用法：python word_to_pdf.py <input.docx> [output.pdf]
若不指定 output，PDF 會存在同一目錄，副檔名改為 .pdf。
"""

import sys
import os


def convert(docx_path: str, pdf_path: str | None = None) -> str:
    docx_path = os.path.abspath(docx_path)
    if not os.path.exists(docx_path):
        raise FileNotFoundError(f"找不到檔案：{docx_path}")

    if pdf_path is None:
        pdf_path = os.path.splitext(docx_path)[0] + ".pdf"
    pdf_path = os.path.abspath(pdf_path)

    import win32com.client
    word = win32com.client.Dispatch("Word.Application")
    word.Visible = False
    try:
        doc = word.Documents.Open(docx_path)
        doc.SaveAs(pdf_path, FileFormat=17)  # 17 = wdFormatPDF
        doc.Close()
    finally:
        word.Quit()

    print(f"完成：{pdf_path}")
    return pdf_path


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("用法：python word_to_pdf.py <input.docx> [output.pdf]")
        sys.exit(1)
    result = convert(sys.argv[1], sys.argv[2] if len(sys.argv) > 2 else None)
    print(result)
