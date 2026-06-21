import pdfplumber
import os

pdfs = [
    r"C:\Users\Ray\Downloads\08_114國中英語1下課本_L5_(教).pdf",
    r"C:\Users\Ray\Downloads\09_114國中英語1下課本_L6_(教).pdf",
    r"C:\Users\Ray\Downloads\10_114國中英語1下課本_R3_(教).pdf",
]

output_dir = r"C:\Users\Ray\Downloads"

for path in pdfs:
    name = os.path.splitext(os.path.basename(path))[0]
    out_path = os.path.join(output_dir, name + ".txt")

    print(f"處理中：{name}")
    try:
        with pdfplumber.open(path) as pdf:
            pages_text = []
            for i, page in enumerate(pdf.pages):
                text = page.extract_text()
                if text:
                    pages_text.append(f"--- 第 {i+1} 頁 ---\n{text}")
                else:
                    pages_text.append(f"--- 第 {i+1} 頁（無文字）---")
            full_text = "\n\n".join(pages_text)

        with open(out_path, "w", encoding="utf-8") as f:
            f.write(full_text)

        print(f"完成：{out_path}")

    except Exception as e:
        print(f"錯誤（{name}）：{e}")

print("\n全部完成！")
