"""Build two minimal DOCX samples with identical Urdu text."""
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile

CONTENT_TYPES = """<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>"""
RELS = """<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>"""


def write_document(path, body):
    with ZipFile(path, "w", compression=ZIP_DEFLATED) as package:
        package.writestr("[Content_Types].xml", CONTENT_TYPES)
        package.writestr("_rels/.rels", RELS)
        package.writestr("word/document.xml", f"""<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
<w:body>{body}</w:body></w:document>""")


def generate(directory):
    for name, para, run in [
        ("before.docx", '<w:pPr><w:bidi w:val="0"/></w:pPr>', ""),
        ("after.docx", "<w:pPr><w:bidi/></w:pPr>", "<w:rPr><w:rtl/></w:rPr>"),
    ]:
        write_document(directory / name, f"<w:p>{para}<w:r>{run}<w:t>سلام دنیا</w:t></w:r></w:p>")


if __name__ == "__main__":
    generate(Path.cwd())
