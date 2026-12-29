from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory
import unittest
from xml.etree import ElementTree as ET
from zipfile import ZipFile


SCRIPT = Path(__file__).resolve().parents[1] / "skills/gongwen-write/scripts/to_docx.py"
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def text(node):
    return "".join(t.text or "" for t in node.iter(W + "t"))


def has_page_field(footer):
    codes = [n.text or "" for n in footer.iter(W + "instrText")]
    codes += [n.get(W + "instr", "") for n in footer.iter(W + "fldSimple")]
    return "PAGE" in " ".join(codes).split() and text(footer).count("—") == 2


class DocxTest(unittest.TestCase):
    def setUp(self):
        directory = TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.source = Path(directory.name) / "输入.md"
        self.output = Path(directory.name) / "输出.docx"

    def run_cli(self, source, *options):
        self.assertTrue(SCRIPT.is_file(), "找不到排版脚本")
        self.source.write_text(source, encoding="utf-8")
        return subprocess.run([sys.executable, SCRIPT, self.source, self.output, *options],
                              cwd=self.source.parent, capture_output=True, timeout=30)

    def render(self, source, *options):
        result = self.run_cli(source, *options)
        self.assertEqual(result.returncode, 0, result.stderr)
        with ZipFile(self.output) as doc:
            body = ET.fromstring(doc.read("word/document.xml")).find(W + "body")
            footers = [ET.fromstring(doc.read(n)) for n in doc.namelist()
                       if n.startswith("word/footer") and n.endswith(".xml")]
        hidden = body.find(f"{W}sectPr/{W}titlePg")
        self.assertEqual(hidden is not None and hidden.get(W + "val") not in ("0", "false"),
                         "--hide-first-page-number" in options)
        self.assertTrue(any(has_page_field(f) for f in footers))
        return body

    def test_four_levels_and_paragraphs(self):
        body = self.render("# 培训通知\n@称谓 各单位：\n## 课前\n### 报名\n### 分组\n"
                           "## 课中\n### 实操\n#### 演练\n请按组参加。\n@附件 清单\n@附件 课表")
        paragraphs = body.findall(W + "p")
        lines = ["".join(text(p).split()) for p in paragraphs]
        self.assertEqual(lines, ["培训通知", "各单位：", "一、课前", "（一）报名", "（二）分组",
                                 "二、课中", "（一）实操", "（1）演练", "请按组参加。", "附件：1.清单", "2.课表"])
        fonts = {0: "方正小标宋_GBK", 1: "黑体", 2: "楷体", 3: "仿宋_GB2312", 9: "仿宋_GB2312"}
        for p, level in zip(paragraphs, [0, 9, 1, 2, 2, 1, 2, 3, 9, 9, 9]):
            with self.subTest(line=text(p)):
                props = p.find(W + "pPr")
                self.assertEqual(props.find(W + "outlineLvl").get(W + "val"), str(level))
                self.assertIn(props.find(W + "adjustRightInd").get(W + "val"), ("0", "false"))
                spacing = props.find(W + "spacing")
                self.assertEqual([spacing.get(W + a) for a in ("before", "after", "line", "lineRule")],
                                 ["0", "0", "560", "exact"])
                self.assertIn(p.find(f"{W}r/{W}rPr/{W}i").get(W + "val"), ("0", "false"))
                self.assertEqual(p.find(f"{W}r/{W}rPr/{W}rFonts").get(W + "eastAsia"), fonts[level])
        ind = paragraphs[1].find(f"{W}pPr/{W}ind")
        if ind is not None:
            for attr in ("firstLine", "firstLineChars", "left", "leftChars"):
                self.assertEqual(ind.get(W + attr, "0"), "0")

    def test_attachment_alignment(self):
        body = self.render("# 通知\n@附件 申请表\n@附件 清单")
        first, second = [p.find(f"{W}pPr/{W}ind") for p in body.findall(W + "p")[1:]]
        self.assertEqual((first.get(W + "left"), first.get(W + "hanging")), ("1600", "960"))
        self.assertIsNone(first.get(W + "leftChars"))
        self.assertEqual(second.get(W + "left"), "1600")

    def test_three_levels_table_and_hidden_number(self):
        body = self.render("# 培训计划\n## 安排\n### 课程\n\n| 课程 | 课时 |\n"
                           "| --- | --- |\n| 实操 | 2 |", "--hide-first-page-number")
        heading = body.findall(W + "p")[2]
        self.assertEqual(text(heading).replace(" ", ""), "（1）课程")
        self.assertEqual(heading.find(f"{W}r/{W}rPr/{W}rFonts").get(W + "eastAsia"), "仿宋_GB2312")
        rows = body.findall(f"{W}tbl/{W}tr")
        self.assertEqual([text(r) for r in rows], ["课程课时", "实操2"])
        for row in rows:
            self.assertEqual(row.find(f"{W}trPr/{W}trHeight").get(W + "val"), "567")
            for p in row.iter(W + "p"):
                spacing = p.find(f"{W}pPr/{W}spacing")
                self.assertEqual((spacing.get(W + "line"), spacing.get(W + "lineRule")), ("240", "auto"))

    def test_invalid_outline(self):
        for draft in ("只有正文", "# 计划\n### 跳级"):
            with self.subTest(draft=draft):
                self.assertNotEqual(self.run_cli(draft).returncode, 0)
                self.assertFalse(self.output.exists())

    def test_no_overwrite(self):
        self.output.write_bytes(b"original")
        self.assertNotEqual(self.run_cli("# 通知\n正文").returncode, 0)
        self.assertEqual(self.output.read_bytes(), b"original")


if __name__ == "__main__":
    unittest.main()
