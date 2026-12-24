import sys
from pathlib import Path
from docx import Document

sys.stdout.reconfigure(encoding="utf-8")
doc = Document(Path(sys.argv[1]))
lines = []
for p in doc.paragraphs:
    text = " ".join(p.text.split())
    if text:
        lines.append(text)
for table in doc.tables:
    for row in table.rows:
        vals = [" ".join(c.text.split()) for c in row.cells]
        text = " | ".join(vals)
        if text.strip(" |"):
            lines.append(text)
for i, line in enumerate(lines, 1):
    print(f"{i:04d}: {line}")
