from pathlib import Path
from zipfile import ZipFile
from docx import Document
from lxml import etree

path = Path(r"C:\Users\11486\Documents\Codex\2026-06-30\qin\work\source.docx")
doc = Document(path)

print(f"paragraphs={len(doc.paragraphs)} tables={len(doc.tables)} sections={len(doc.sections)}")
print("\n=== BODY PARAGRAPHS ===")
for i, p in enumerate(doc.paragraphs):
    text = p.text.replace("\n", "\\n")
    if text.strip():
        print(f"P{i:03d} [{p.style.name}] {text}")

for ti, table in enumerate(doc.tables):
    print(f"\n=== TABLE {ti} ({len(table.rows)}x{len(table.columns)}) ===")
    for ri, row in enumerate(table.rows):
        vals = [" / ".join(p.text for p in c.paragraphs).strip() for c in row.cells]
        print(f"R{ri:02d}: " + " || ".join(vals))

print("\n=== INLINE SHAPES ===")
print(len(doc.inline_shapes))

with ZipFile(path) as zf:
    media = [n for n in zf.namelist() if n.startswith("word/media/")]
    print("\n=== MEDIA ===")
    for name in media:
        info = zf.getinfo(name)
        print(name, info.file_size)
        if name.endswith((".png", ".jpg", ".jpeg")):
            out = path.parent / Path(name).name
            out.write_bytes(zf.read(name))
            print("extracted", out)

    xml = zf.read("word/document.xml")
    root = etree.fromstring(xml)
    ns = {
        "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
        "v": "urn:schemas-microsoft-com:vml",
    }
    print("\n=== ALL XML PARAGRAPH TEXT (includes textboxes) ===")
    for i, p in enumerate(root.xpath(".//w:p", namespaces=ns)):
        text = "".join(p.xpath(".//w:t/text()", namespaces=ns))
        if text.strip():
            print(f"X{i:03d}: {text}")
