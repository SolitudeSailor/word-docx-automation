import json
from pathlib import Path
import sys
import tempfile
import unittest

from docx import Document

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))
import bootstrap_cn_doc as fmt
import lab_form
import word_modes as engine


class SkillTests(unittest.TestCase):
    def test_example_matches_document(self):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "demo.docx"
            fmt.demo(str(path))
            doc = Document(path)
            plan = json.loads((ROOT / "examples/demo.json").read_text("utf8"))
            for title in plan.keys() - {"$objects"}:
                self.assertEqual([p.text for p in doc.paragraphs].count(title), 1)
            self.assertGreaterEqual(len(doc.tables), 1)
            with self.assertRaises(ValueError):
                lab_form.prepare(path)

    def test_content_guard(self):
        with tempfile.TemporaryDirectory() as folder:
            a, b = [Path(folder) / n for n in ("a.docx", "b.docx")]
            doc = Document()
            doc.add_paragraph("正文")
            doc.save(a)
            doc.paragraphs[0].runs[0].bold = True
            doc.save(b)
            engine.verify(a, b)
            doc.add_paragraph("新增")
            doc.save(b)
            with self.assertRaises(ValueError):
                engine.verify(a, b)

    def test_lab(self):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "form.docx"
            doc = Document()
            table = doc.add_table(rows=2, cols=1)
            table.cell(0, 0).text = "一、实验名称"
            table.cell(0, 0).add_paragraph("八、实验总结")
            table.cell(1, 0).text = "成绩评定"
            doc.save(path)
            self.assertEqual(len(lab_form.prepare(path)), 2)

    def test_optional_cursor(self):
        if engine.CURSOR.is_file():
            self.assertEqual(engine.overlay().__name__, "Cursors")
        else:
            self.assertFalse(engine.CURSOR.exists())

