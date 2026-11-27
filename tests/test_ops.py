"""Tests run against small generated documents, no fixtures needed."""

import json
import os
import subprocess
import sys
import tempfile
import unittest

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))

from docforge import apply_ops, convert, create_docx, describe, list_ops, read_tables, read_text, to_markdown, to_pdf  # noqa: E402


def _make_docx(path):
    from docx import Document

    doc = Document()
    doc.core_properties.title = "Test doc"
    doc.core_properties.author = "Alfredo Ramos"
    doc.add_heading("Intro", level=1)
    doc.add_paragraph("Hello world, this is a draft.")
    doc.add_paragraph("Second paragraph here.")
    t = doc.add_table(rows=0, cols=2)
    t.style = "Table Grid"
    for row in [["Name", "Value"], ["alpha", "1"], ["beta", "2"]]:
        cells = t.add_row().cells
        for i, v in enumerate(row):
            cells[i].text = v
    doc.save(path)


def _make_pdf(path):
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import getSampleStyleSheet
    from reportlab.platypus import Paragraph, SimpleDocTemplate

    styles = getSampleStyleSheet()
    SimpleDocTemplate(path, pagesize=A4).build([
        Paragraph("Report title", styles["Heading1"]),
        Paragraph("Some pdf text here.", styles["Normal"]),
        Paragraph("Second page coming.", styles["Normal"]),
    ])


class TestDocforge(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.tmp = tempfile.mkdtemp()
        cls.docx = os.path.join(cls.tmp, "test.docx")
        _make_docx(cls.docx)
        cls.pdf = os.path.join(cls.tmp, "test.pdf")
        _make_pdf(cls.pdf)
        cls.txt = os.path.join(cls.tmp, "test.txt")
        with open(cls.txt, "w", encoding="utf-8") as f:
            f.write("# Notes\n\nFirst line of notes.\n\nSecond line here.\n")

    def out(self, name):
        return os.path.join(self.tmp, name)

    def test_list_ops(self):
        ops = list_ops()
        self.assertEqual(len(ops), 7)
        for name in ("add_heading", "add_paragraph", "add_table", "add_list",
                     "add_page_break", "replace_text", "set_metadata"):
            self.assertIn(name, ops)

    def test_describe_docx(self):
        info = describe(self.docx)
        self.assertEqual(info["format"], "docx")
        self.assertEqual(info["paragraphs"], 3)
        self.assertEqual(info["tables"], 1)
        self.assertGreater(info["words"], 10)
        self.assertEqual(info["title"], "Test doc")
        self.assertEqual(info["author"], "Alfredo Ramos")

    def test_describe_pdf(self):
        info = describe(self.pdf)
        self.assertEqual(info["format"], "pdf")
        self.assertEqual(info["pages"], 1)
        self.assertGreater(info["words"], 5)

    def test_describe_errors(self):
        with self.assertRaises(ValueError):
            describe(os.path.join(self.tmp, "nope.docx"))
        with self.assertRaises(ValueError):
            describe(self.txt)

    def test_read_text_docx(self):
        res = read_text(self.docx)
        self.assertEqual(res["format"], "docx")
        self.assertIn("Hello world", res["text"])
        self.assertIn("Second paragraph", res["text"])

    def test_read_text_pdf(self):
        res = read_text(self.pdf)
        self.assertEqual(res["format"], "pdf")
        self.assertEqual(len(res["pages"]), 1)
        self.assertIn("Some pdf text", res["text"])
        self.assertIn("Some pdf text", res["pages"][0])

    def test_read_tables_docx(self):
        res = read_tables(self.docx)
        self.assertEqual(len(res["tables"]), 1)
        self.assertEqual(res["tables"][0][0], ["Name", "Value"])
        self.assertEqual(res["tables"][0][2], ["beta", "2"])

    def test_read_tables_pdf(self):
        res = read_tables(self.pdf)
        self.assertEqual(res["tables"], [])
        self.assertIn("note", res)

    def test_create_docx_roundtrip(self):
        out = self.out("created.docx")
        res = create_docx({
            "title": "My report",
            "author": "Alfredo Ramos",
            "sections": [
                {"heading": "Summary", "level": 1, "paragraphs": ["Short summary."]},
                {"heading": "Data", "level": 2, "paragraphs": ["Numbers below."],
                 "table": [["A", "B"], ["1", "2"]]},
            ],
        }, out)
        self.assertEqual(res["output"], out)
        self.assertEqual(res["title"], "My report")
        self.assertEqual(res["tables"], 1)
        info = describe(out)
        self.assertEqual(info["title"], "My report")
        text = read_text(out)["text"]
        self.assertIn("Summary", text)
        self.assertIn("Short summary.", text)
        tables = read_tables(out)["tables"]
        self.assertEqual(tables[0][1], ["1", "2"])

    def test_create_docx_bad_level(self):
        with self.assertRaises(ValueError):
            create_docx({"sections": [{"heading": "X", "level": 9}]}, self.out("bad.docx"))

    def test_to_pdf_from_docx(self):
        out = self.out("from-docx.pdf")
        res = to_pdf(self.docx, out)
        self.assertTrue(os.path.getsize(out) > 500)
        self.assertEqual(res["format"], "pdf")
        text = read_text(out)["text"]
        self.assertIn("Hello world", text)
        self.assertIn("alpha", text)

    def test_to_pdf_from_txt(self):
        out = self.out("from-txt.pdf")
        to_pdf(self.txt, out)
        self.assertTrue(os.path.getsize(out) > 500)
        text = read_text(out)["text"]
        self.assertIn("First line of notes", text)

    def test_to_markdown_from_docx(self):
        out = self.out("doc.md")
        res = to_markdown(self.docx, out)
        self.assertGreater(res["words"], 5)
        with open(out, encoding="utf-8") as f:
            md = f.read()
        self.assertIn("# Intro", md)
        self.assertIn("Hello world", md)
        self.assertIn("| Name | Value |", md)
        self.assertIn("| alpha | 1 |", md)

    def test_to_markdown_from_pdf(self):
        out = self.out("pdf.md")
        to_markdown(self.pdf, out)
        with open(out, encoding="utf-8") as f:
            md = f.read()
        self.assertIn("Some pdf text", md)

    def test_convert(self):
        pdf = convert(self.docx, self.out("c.pdf"))
        self.assertEqual(pdf["format"], "pdf")
        md = convert(self.docx, self.out("c.md"))
        self.assertGreater(md["words"], 5)
        txt = convert(self.docx, self.out("c.txt"))
        self.assertGreater(txt["words"], 5)
        with self.assertRaises(ValueError):
            convert(self.pdf, self.out("c.docx"))
        with self.assertRaises(ValueError):
            convert(self.txt, self.out("c.md"))

    def test_op_add_heading_and_paragraph(self):
        out = apply_ops(self.docx, self.out("h.docx"), [
            {"op": "add_heading", "text": "New section", "level": 2},
            {"op": "add_paragraph", "text": "Brand new paragraph."},
        ])
        self.assertEqual(out["ops_applied"], ["add_heading", "add_paragraph"])
        text = read_text(self.out("h.docx"))["text"]
        self.assertIn("New section", text)
        self.assertIn("Brand new paragraph.", text)

    def test_op_add_table(self):
        out = apply_ops(self.docx, self.out("t.docx"), [
            {"op": "add_table", "rows": [["x", "y"], ["3", "4"]]},
        ])
        tables = read_tables(self.out("t.docx"))["tables"]
        self.assertEqual(len(tables), 2)
        self.assertEqual(tables[1], [["x", "y"], ["3", "4"]])

    def test_op_add_list(self):
        out = apply_ops(self.docx, self.out("l.docx"), [
            {"op": "add_list", "items": ["one", "two", "three"]},
            {"op": "add_list", "items": ["first", "second"], "style": "number"},
        ])
        self.assertEqual(out["ops_applied"], ["add_list", "add_list"])
        text = read_text(self.out("l.docx"))["text"]
        for word in ("one", "two", "three", "first", "second"):
            self.assertIn(word, text)
        from docx import Document

        paras = Document(self.out("l.docx")).paragraphs
        styles = [p.style.name for p in paras if p.text in ("one", "first")]
        self.assertEqual(styles, ["List Bullet", "List Number"])
        with self.assertRaises(ValueError):
            apply_ops(self.docx, self.out("l2.docx"), [{"op": "add_list", "items": []}])
        with self.assertRaises(ValueError):
            apply_ops(self.docx, self.out("l3.docx"), [{"op": "add_list", "items": ["x"], "style": "stars"}])

    def test_op_add_page_break(self):
        out = apply_ops(self.docx, self.out("pb.docx"), [{"op": "add_page_break"}])
        self.assertEqual(out["ops_applied"], ["add_page_break"])
        self.assertTrue(os.path.getsize(self.out("pb.docx")) > 1000)

    def test_op_replace_text(self):
        out = apply_ops(self.docx, self.out("r.docx"), [
            {"op": "replace_text", "old": "draft", "new": "final"},
        ])
        text = read_text(self.out("r.docx"))["text"]
        self.assertIn("final", text)
        self.assertNotIn("draft", text)

    def test_op_replace_text_split_across_runs_keeps_bold(self):
        from docx import Document
        path = self.out("split.docx")
        doc = Document()
        para = doc.add_paragraph()
        para.add_run("Hello ")
        bold = para.add_run("wo")
        bold.bold = True
        para.add_run("rld, see you.")
        doc.save(path)
        out = apply_ops(path, self.out("split-out.docx"),
                        [{"op": "replace_text", "old": "world", "new": "there"}])
        self.assertEqual(out["ops_applied"], ["replace_text"])
        paras = Document(self.out("split-out.docx")).paragraphs
        self.assertEqual(paras[0].text, "Hello there, see you.")
        runs = [(r.text, bool(r.bold)) for r in paras[0].runs if r.text]
        self.assertIn(("there", True), runs)
        self.assertIn(("Hello ", False), runs)

    def test_to_pdf_escapes_markup(self):
        from docx import Document
        path = self.out("markup.docx")
        doc = Document()
        doc.add_paragraph("Use <b> tags & ampersands like this: a < b & c > d.")
        doc.save(path)
        out = self.out("markup.pdf")
        to_pdf(path, out)
        self.assertTrue(os.path.getsize(out) > 500)
        text = read_text(out)["text"]
        self.assertIn("<b>", text)
        self.assertIn("&", text)

    def test_op_replace_text_missing(self):
        with self.assertRaises(ValueError):
            apply_ops(self.docx, self.out("r2.docx"),
                      [{"op": "replace_text", "old": "zzz-nope", "new": "x"}])

    def test_op_set_metadata(self):
        out = apply_ops(self.docx, self.out("m.docx"), [
            {"op": "set_metadata", "title": "Renamed", "author": "Someone Else"},
        ])
        info = describe(self.out("m.docx"))
        self.assertEqual(info["title"], "Renamed")
        self.assertEqual(info["author"], "Someone Else")

    def test_op_errors(self):
        with self.assertRaises(ValueError):
            apply_ops(self.docx, self.out("x.docx"), [{"op": "nope"}])
        with self.assertRaises(ValueError):
            apply_ops(self.docx, self.out("x.docx"), [{"op": "add_heading", "text": "T", "level": 9}])
        with self.assertRaises(ValueError):
            apply_ops(self.docx, self.out("x.docx"), [{"op": "add_table", "rows": [["a"], ["b", "c"]]}])
        with self.assertRaises(ValueError):
            apply_ops(self.pdf, self.out("x.docx"), [{"op": "add_paragraph", "text": "hi"}])

    def test_cli_ops(self):
        res = subprocess.run([sys.executable, "-m", "docforge.cli", "ops"],
                             capture_output=True, text=True,
                             cwd=os.path.join(os.path.dirname(__file__), ".."))
        self.assertEqual(res.returncode, 0, res.stderr)
        ops = json.loads(res.stdout)
        self.assertEqual(len(ops), 7)
        self.assertIn("replace_text", ops)

    def test_cli_describe(self):
        res = subprocess.run([sys.executable, "-m", "docforge.cli", "describe", "-i", self.docx],
                             capture_output=True, text=True,
                             cwd=os.path.join(os.path.dirname(__file__), ".."))
        self.assertEqual(res.returncode, 0, res.stderr)
        info = json.loads(res.stdout)
        self.assertEqual(info["format"], "docx")
        self.assertEqual(info["tables"], 1)

    def test_cli_read_and_convert(self):
        res = subprocess.run([sys.executable, "-m", "docforge.cli", "read", "-i", self.docx, "--as", "tables"],
                             capture_output=True, text=True,
                             cwd=os.path.join(os.path.dirname(__file__), ".."))
        self.assertEqual(res.returncode, 0, res.stderr)
        self.assertEqual(json.loads(res.stdout)["tables"][0][0], ["Name", "Value"])

        res = subprocess.run([sys.executable, "-m", "docforge.cli", "convert",
                              "-i", self.docx, "-o", self.out("cli.pdf")],
                             capture_output=True, text=True,
                             cwd=os.path.join(os.path.dirname(__file__), ".."))
        self.assertEqual(res.returncode, 0, res.stderr)
        self.assertTrue(os.path.getsize(self.out("cli.pdf")) > 500)

    def test_cli_read_markdown(self):
        res = subprocess.run([sys.executable, "-m", "docforge.cli", "read",
                              "-i", self.docx, "--as", "markdown"],
                             capture_output=True, text=True,
                             cwd=os.path.join(os.path.dirname(__file__), ".."))
        self.assertEqual(res.returncode, 0, res.stderr)
        out = json.loads(res.stdout)
        self.assertEqual(out["format"], "docx")
        self.assertIn("# Intro", out["markdown"])
        self.assertIn("Hello world", out["markdown"])
        self.assertIn("| Name | Value |", out["markdown"])
        self.assertIn("| alpha | 1 |", out["markdown"])

    def test_cli_edit(self):
        res = subprocess.run([sys.executable, "-m", "docforge.cli", "edit",
                              "-i", self.docx, "-o", self.out("cli.docx"),
                              "--ops", '[{"op": "add_paragraph", "text": "via cli"}]'],
                             capture_output=True, text=True,
                             cwd=os.path.join(os.path.dirname(__file__), ".."))
        self.assertEqual(res.returncode, 0, res.stderr)
        self.assertIn("via cli", read_text(self.out("cli.docx"))["text"])


if __name__ == "__main__":
    unittest.main()
