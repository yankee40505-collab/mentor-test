import os, zipfile
os.chdir(os.path.dirname(os.path.abspath(__file__)))
path = "exam_output_v3.docx"
print("size:", os.path.getsize(path))
with open(path, "rb") as f:
    header = f.read(4)
print("magic bytes (hex):", header.hex())
print("is ZIP (PK header):", header[:2] == b'PK')
try:
    with zipfile.ZipFile(path) as z:
        print("ZIP OK, files:", z.namelist()[:5])
except Exception as e:
    print("ZIP error:", e)
