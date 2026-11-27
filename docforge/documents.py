"""Read, write and convert documents. .docx and .pdf in, plain text out."""

import html
import os

from docx import Document as _Docx
from pypdf import PdfReader


def _ext(path):
    return os.path.splitext(path)[1].lower()


def _exists(path):
    if not os.path.isfile(path):
        raise ValueError(f"no such file: '{path}'")


def _words(text):
    return len(text.split())


def _docx_info(path):
    doc = _Docx(path)
    paras = [p.text for p in doc.paragraphs]
    table_text = [c.text for t in doc.tables for r in t.rows for c in r.cells]
    cp = doc.core_properties
    return {
        "format": "docx",
        "path": path,
        "paragraphs": len(doc.paragraphs),
        "words": _words("\n".join(paras + table_text)),
        "tables": len(doc.tables),
        "pages": None,
        "title": cp.title or None,
        "author": cp.author or None,
    }


def _pdf_info(path):
    reader = PdfReader(path)
    pages = [p.extract_text() or "" for p in reader.pages]
    meta = reader.metadata or {}
    return {
        "format": "pdf",
        "path": path,
        "paragraphs": None,
        "words": _words("\n".join(pages)),
        "tables": None,
        "pages": len(reader.pages),
        "title": getattr(meta, "title", None) or None,
        "author": getattr(meta, "author", None) or None,
    }


def describe(path):
    """JSON info: format, paragraphs, words, tables, pages, title/author."""
    _exists(path)
    ext = _ext(path)
    if ext == ".docx":
        return _docx_info(path)
    if ext == ".pdf":
        return _pdf_info(path)
    raise ValueError(f"unsupported format '{ext}': only .docx and .pdf")


def read_text(path):
    """Full plain text. PDF results also carry a per-page list."""
    _exists(path)
    ext = _ext(path)
    if ext == ".docx":
        doc = _Docx(path)
        paras = [p.text for p in doc.paragraphs]
        return {"format": "docx", "text": "\n".join(paras), "paragraphs": paras}
    if ext == ".pdf":
        reader = PdfReader(path)
        pages = [p.extract_text() or "" for p in reader.pages]
        return {"format": "pdf", "text": "\n".join(pages), "pages": pages}
    raise ValueError(f"unsupported format '{ext}': only .docx and .pdf")


def read_tables(path):
    """Tables as list of rows. PDFs return {"tables": [], "note": ...}
    because table extraction from PDF is unreliable."""
    _exists(path)
    ext = _ext(path)
    if ext == ".docx":
        doc = _Docx(path)
        tables = [[[c.text for c in row.cells] for row in t.rows] for t in doc.tables]
        return {"format": "docx", "tables": tables}
    if ext == ".pdf":
        return {"format": "pdf", "tables": [], "note": "tables not supported for PDF"}
    raise ValueError(f"unsupported format '{ext}': only .docx and .pdf")


def create_docx(structure, output):
    """Build a .docx from a structure dict.

    {"title": str, "author": str, "sections": [
        {"heading": str, "level": 1-6, "paragraphs": [str], "table": [[str]]}]}
    """
    if not isinstance(structure, dict):
        raise ValueError("structure has to be a dict with title/author/sections")
    doc = _Docx()
    if structure.get("title"):
        doc.core_properties.title = structure["title"]
    if structure.get("author"):
        doc.core_properties.author = structure["author"]
    sections = structure.get("sections", [])
    if not isinstance(sections, list):
        raise ValueError("'sections' has to be a list")
    for sec in sections:
        if not isinstance(sec, dict):
            raise ValueError("every section has to be a dict")
        heading = sec.get("heading")
        if heading:
            level = sec.get("level", 1)
            if not isinstance(level, int) or level < 1 or level > 6:
                raise ValueError("'level' has to be a whole number from 1 to 6")
            doc.add_heading(heading, level=level)
        for para in sec.get("paragraphs", []):
            doc.add_paragraph(para)
        table = sec.get("table")
        if table:
            rows = [[str(c) for c in r] for r in table]
            t = doc.add_table(rows=0, cols=len(rows[0]))
            t.style = "Table Grid"
            for row in rows:
                cells = t.add_row().cells
                for i, value in enumerate(row):
                    cells[i].text = value
    doc.save(output)
    return {"output": output, **describe(output)}


def _docx_blocks(path):
    """Yield ("heading", level, text) / ("para", text) / ("table", rows)."""
    doc = _Docx(path)
    for p in doc.paragraphs:
        style = p.style.name if p.style else ""
        if style.startswith("Heading "):
            try:
                level = int(style.split()[-1])
            except ValueError:
                level = 1
            yield ("heading", max(1, min(6, level)), p.text)
        elif p.text:
            yield ("para", p.text)
    for t in doc.tables:
        yield ("table", [[c.text for c in row.cells] for row in t.rows])


def to_pdf(input_path, output):
    """Render a .docx or .txt into a real PDF with reportlab."""
    _exists(input_path)
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

    ext = _ext(input_path)
    if ext == ".docx":
        blocks = list(_docx_blocks(input_path))
    elif ext == ".txt":
        with open(input_path, encoding="utf-8") as f:
            text = f.read()
        blocks = []
        for chunk in text.split("\n\n"):
            chunk = chunk.strip()
            if not chunk:
                continue
            if chunk.startswith("#"):
                level = len(chunk) - len(chunk.lstrip("#"))
                blocks.append(("heading", max(1, min(6, level)), chunk.lstrip("#").strip()))
            else:
                blocks.append(("para", chunk.replace("\n", " ")))
    else:
        raise ValueError(f"to_pdf only takes .docx or .txt, got '{ext}'")

    styles = {"Normal": ParagraphStyle("Normal", fontName="Helvetica",
                                             fontSize=11, leading=14, spaceAfter=6)}
    for level, size in ((1, 18), (2, 15), (3, 13), (4, 12), (5, 11), (6, 10)):
        styles[f"Heading{level}"] = ParagraphStyle(
            f"Heading{level}", fontName="Helvetica-Bold", fontSize=size,
            leading=size + 4, spaceBefore=10, spaceAfter=4)
    story = []
    for block in blocks:
        if block[0] == "heading":
            story.append(Paragraph(html.escape(block[2]), styles[f"Heading{block[1]}"]))
        elif block[0] == "para":
            story.append(Paragraph(html.escape(block[1]), styles["Normal"]))
        else:
            t = Table([[html.escape(c) for c in row] for row in block[1]])
            t.setStyle(TableStyle([
                ("GRID", (0, 0), (-1, -1), 0.5, "grey"),
                ("BACKGROUND", (0, 0), (-1, 0), "#eeeeee"),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ]))
            story.append(t)
        story.append(Spacer(1, 6))
    SimpleDocTemplate(output, pagesize=A4).build(story)
    return {"output": output, **describe(output)}


def markdown_text(input_path):
    """Markdown text for a .docx or .pdf, without writing a file."""
    _exists(input_path)
    ext = _ext(input_path)
    if ext == ".docx":
        lines = []
        for block in _docx_blocks(input_path):
            if block[0] == "heading":
                lines.append("#" * block[1] + " " + block[2])
            elif block[0] == "para":
                lines.append(block[1])
            else:
                rows = block[1]
                if rows:
                    lines.append("| " + " | ".join(rows[0]) + " |")
                    lines.append("| " + " | ".join("---" for _ in rows[0]) + " |")
                    for row in rows[1:]:
                        lines.append("| " + " | ".join(row) + " |")
            lines.append("")
        return "\n".join(lines)
    if ext == ".pdf":
        reader = PdfReader(input_path)
        return "\n\n".join(p.extract_text() or "" for p in reader.pages)
    raise ValueError(f"to_markdown only takes .docx or .pdf, got '{ext}'")


def to_markdown(input_path, output):
    """Convert a .docx or .pdf to Markdown."""
    text = markdown_text(input_path)
    with open(output, "w", encoding="utf-8") as f:
        f.write(text)
    return {"output": output, "words": _words(text)}


def convert(input_path, output):
    """Convert between formats, inferring the job from the extensions.

    .docx/.txt -> .pdf, .docx/.pdf -> .md, .docx -> .txt.
    """
    _exists(input_path)
    in_ext, out_ext = _ext(input_path), _ext(output)
    if out_ext == ".pdf" and in_ext in (".docx", ".txt"):
        return to_pdf(input_path, output)
    if out_ext == ".md" and in_ext in (".docx", ".pdf"):
        return to_markdown(input_path, output)
    if out_ext == ".txt" and in_ext == ".docx":
        text = read_text(input_path)["text"]
        with open(output, "w", encoding="utf-8") as f:
            f.write(text)
        return {"output": output, "words": _words(text)}
    raise ValueError(f"can't convert '{in_ext}' to '{out_ext}'")
