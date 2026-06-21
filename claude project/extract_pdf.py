import pdfplumber

with pdfplumber.open(r"c:\Users\Ray\OneDrive\附件\桌面\勉德\明道中學範本.pdf") as pdf:
    for page in pdf.pages:
        text = page.extract_text()
        print(text)