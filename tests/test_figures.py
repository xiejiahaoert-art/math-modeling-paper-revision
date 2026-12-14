import subprocess
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

CLI = Path(__file__).resolve().parents[1] / "scripts" / "figures.py"


class FigureTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        self.data = self.root / "test.csv"
        self.data.write_text("time,A,B\n0,0,1\n1,2,3\n2,3,4\n", encoding="utf8")

    def call(self, *args, ok=True):
        r = subprocess.run(
            [sys.executable, "-X", "utf8", str(CLI), *map(str, args)],
            check=False,
            capture_output=True,
            encoding="utf8",
        )
        self.assertEqual(r.returncode == 0, ok, r.stderr)
        return r

    def test_plan_and_missing_required_environment(self):
        r = subprocess.run(
            [
                sys.executable,
                "-X",
                "utf8",
                "-S",
                str(CLI),
                "line",
                "--engine",
                "python",
                "--plan",
            ],
            check=False,
            capture_output=True,
            encoding="utf8",
        )
        self.assertNotEqual(r.returncode, 0)
        self.assertIn("环境提醒", r.stderr)
        self.assertIn("matplotlib", r.stderr)
        self.assertIn(
            "plan python", self.call("line", "--engine", "python", "--plan").stdout
        )

    def test_figure_and_insertion(self):
        from docx import Document

        src = self.root / "original.docx"
        doc = Document()
        doc.add_paragraph("[[FIGURE]]")
        doc.save(src)
        before = src.read_bytes()
        target = self.root / "lines"
        self.call(
            "compare",
            self.data,
            "--engine",
            "python",
            "--out",
            target,
            "--docx",
            src,
            "--caption",
            "Figure 1",
        )
        self.assertEqual(src.read_bytes(), before)
        result = Document(target / "revision.docx")
        self.assertEqual(len(result.inline_shapes), 1)
        self.assertTrue(result.paragraphs[0].paragraph_format.keep_with_next)
        self.assertEqual(result.paragraphs[1].text, "Figure 1")
        for e in ["svg", "png", "pdf"]:
            self.assertGreater((target / ("figure." + e)).stat().st_size, 100)
        self.call("compare", self.data, "--engine", "python", "--out", target, ok=False)

    def test_table(self):
        from docx import Document

        out = self.root / "table"
        self.call("table", self.data, "--out", out, "--caption", "Table 1")
        doc = Document(out / "revision.docx")
        self.assertEqual(doc.tables[0].cell(2, 2).text, "3")
        self.assertIn("w:tblHeader", doc.tables[0]._tbl.xml)
        self.assertEqual(doc.paragraphs[0].text, "Table 1")

    def test_flow_and_panel(self):
        from importlib.util import find_spec

        nodes = self.root / "nodes.txt"
        nodes.write_text("A & B\nC\nD", encoding="utf8")
        out = self.root / "flow"
        self.call("flow", nodes, "--engine", "xml", "--out", out)
        self.assertEqual(
            len(ET.parse(out / "figure.drawio").findall('.//mxCell[@edge="1"]')), 2
        )
        if find_spec("pptx"):
            self.call(
                "panel",
                out / "figure.png",
                "--other",
                out / "figure.png",
                "--engine",
                "pptx",
                "--out",
                self.root / "slides",
            )
            self.assertTrue(zipfile.is_zipfile(self.root / "slides" / "figure.pptx"))

    def test_invalid_data(self):
        self.data.write_text("t,v\n0,nan\n1,2", encoding="utf8")
        self.call(
            "line",
            self.data,
            "--engine",
            "python",
            "--out",
            self.root / "bad",
            ok=False,
        )
        self.assertFalse((self.root / "bad").exists())


if __name__ == "__main__":
    unittest.main()
