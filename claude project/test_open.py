import os
os.chdir(os.path.dirname(os.path.abspath(__file__)))
from docx import Document
print("cwd:", os.getcwd())
print("exists:", os.path.exists("exam_output_v3.docx"))
doc = Document("exam_output_v3.docx")
print("opened OK, paragraphs:", len(doc.paragraphs))
