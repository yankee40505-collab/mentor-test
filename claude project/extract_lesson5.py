import pdfplumber

try:
    with pdfplumber.open(r"c:\Users\Ray\OneDrive\附件\桌面\明道國二第五課.pdf") as pdf:
        print(f"Pages: {len(pdf.pages)}")
        for page in pdf.pages:
            text = page.extract_text()
            print(text)
except Exception as e:
    print(f"Error: {e}")