"""Document ops. One op = one entry in OPS plus one small function below.

Every op edits a .docx in place in memory, then the result is saved once.
"""

import os

from docx import Document

from .documents import describe


def _str(op, params, key, default=None):
    v = params.get(key, default)
    if v is None:
        raise ValueError(f"'{op}' needs '{key}'")
    if not isinstance(v, str):
        raise ValueError(f"'{op}': '{key}' has to be text")
    return v


def _level(op, params):
    level = params.get("level", 1)
    if not isinstance(level, int) or level < 1 or level > 6:
        raise ValueError(f"'{op}': 'level' has to be a whole number from 1 to 6")
    return level


def _add_heading(doc, p):
    doc.add_heading(_str("add_heading", p, "text"), level=_level("add_heading", p))


def _add_paragraph(doc, p):
    doc.add_paragraph(_str("add_paragraph", p, "text"))


def _add_list(doc, p):
    items = p.get("items")
    if not isinstance(items, list) or not items or not all(isinstance(i, str) for i in items):
        raise ValueError("'add_list': 'items' has to be a non-empty list of strings")
    style = p.get("style", "bullet")
    if style not in ("bullet", "number"):
        raise ValueError("'add_list': 'style' has to be 'bullet' or 'number'")
    for item in items:
        doc.add_paragraph(item, style="List Bullet" if style == "bullet" else "List Number")


def _add_table(doc, p):
    rows = p.get("rows")
    if not isinstance(rows, list) or not rows or not all(isinstance(r, list) and r for r in rows):
        raise ValueError("'add_table': 'rows' has to be a non-empty list of non-empty lists")
    width = len(rows[0])
    if any(len(r) != width for r in rows):
        raise ValueError("'add_table': every row needs the same number of cells")
    t = doc.add_table(rows=0, cols=width)
    t.style = "Table Grid"
    for row in rows:
        cells = t.add_row().cells
        for i, value in enumerate(row):
            cells[i].text = str(value)


def _add_page_break(doc, p):
    doc.add_page_break()


def _replace_in_paragraph(para, old, new):
    """Replace every occurrence of old in one paragraph, run by run.

    A match inside a single run keeps that run's formatting. A match split
    across runs puts the replacement in the first run of the match, so the
    rest of the paragraph keeps its formatting instead of being rebuilt.
    """
    if not para.runs:
        return False
    found = False
    start = 0
    while True:
        runs = para.runs
        full = "".join(r.text for r in runs)
        i = full.find(old, start)
        if i < 0:
            return found
        found = True
        j = i + len(old)
        first = last = None
        pos = 0
        for k, r in enumerate(runs):
            end = pos + len(r.text)
            if first is None and r.text and i < end:
                first, first_off = k, i - pos
            if r.text and j - 1 < end:
                last, last_off = k, j - 1 - pos
                break
            pos = end
        before = runs[first].text[:first_off]
        after = runs[last].text[last_off + 1:]
        if first == last:
            runs[first].text = before + new + after
        else:
            runs[first].text = before + new
            for k in range(first + 1, last):
                runs[k].text = ""
            runs[last].text = after
        start = i + len(new)


def _replace_text(doc, p):
    old = _str("replace_text", p, "old")
    new = _str("replace_text", p, "new")
    if not old:
        raise ValueError("'replace_text': 'old' can't be empty")
    found = False
    for para in doc.paragraphs:
        found = _replace_in_paragraph(para, old, new) or found
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    found = _replace_in_paragraph(para, old, new) or found
    if not found:
        raise ValueError(f"'replace_text': '{old}' not found in the document")


def _set_metadata(doc, p):
    title = p.get("title")
    author = p.get("author")
    if title is None and author is None:
        raise ValueError("'set_metadata' needs 'title' or 'author'")
    if title is not None:
        doc.core_properties.title = str(title)
    if author is not None:
        doc.core_properties.author = str(author)


OPS = {
    "add_heading": {"description": "Add a heading, level 1-6.", "params": {"text": {"type": "string"}, "level": {"type": "integer", "default": 1, "min": 1, "max": 6}}, "run": _add_heading},
    "add_paragraph": {"description": "Add a paragraph of text at the end.", "params": {"text": {"type": "string"}}, "run": _add_paragraph},
    "add_list": {"description": "Add a bulleted or numbered list at the end.", "params": {"items": {"type": "array", "items": {"type": "string"}}, "style": {"type": "string", "enum": ["bullet", "number"], "default": "bullet"}}, "run": _add_list},
    "add_table": {"description": "Add a table from a list of rows (list of lists of strings).", "params": {"rows": {"type": "array", "items": {"type": "array", "items": {"type": "string"}}}}, "run": _add_table},
    "add_page_break": {"description": "Insert a page break.", "params": {}, "run": _add_page_break},
    "replace_text": {"description": "Replace every occurrence of 'old' with 'new'. A match split across formatted runs keeps the first run's formatting.", "params": {"old": {"type": "string"}, "new": {"type": "string"}}, "run": _replace_text},
    "set_metadata": {"description": "Set the document title and/or author.", "params": {"title": {"type": "string"}, "author": {"type": "string"}}, "run": _set_metadata},
}


def list_ops():
    return {name: {"description": spec["description"], "params": spec["params"]} for name, spec in OPS.items()}


def apply_ops(input_path, output_path, ops):
    if not isinstance(ops, list) or not ops:
        raise ValueError("ops has to be a non-empty list, e.g. [{\"op\": \"add_paragraph\", \"text\": \"hi\"}]")
    if os.path.splitext(input_path)[1].lower() != ".docx":
        raise ValueError("apply_ops only edits .docx files")
    doc = Document(input_path)
    applied = []
    for item in ops:
        if not isinstance(item, dict) or "op" not in item:
            raise ValueError("every op needs an 'op' name, e.g. {\"op\": \"add_paragraph\", \"text\": \"hi\"}")
        name = item["op"]
        if name not in OPS:
            raise ValueError(f"unknown op '{name}'. Run 'docforge ops' to see them all.")
        OPS[name]["run"](doc, item)
        applied.append(name)
    doc.save(output_path)
    out = {"output": output_path, "ops_applied": applied}
    out.update(describe(output_path))
    return out
