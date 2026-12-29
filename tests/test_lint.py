import contextlib
import importlib.util
import io
import json
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from zipfile import ZipFile


SCRIPT = Path(__file__).resolve().parents[1] / "skills/gongwen-write/scripts/lint.py"
SPEC = importlib.util.spec_from_file_location("gongwen_lint", SCRIPT)
lint = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(lint)


class LintTest(unittest.TestCase):
    def setUp(self):
        directory = TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.root = Path(directory.name)

    def run_cli(self, path, *extra):
        out, err = io.StringIO(), io.StringIO()
        with contextlib.redirect_stdout(out), contextlib.redirect_stderr(err):
            status = lint.main([str(path), *extra])
        return status, out.getvalue(), err.getvalue()

    def test_clean(self):
        path = self.root / "稿件.md"
        path.write_text("# 关于转发培训通知的通知\n\n依据教发〔2024〕3号，"
                        "截至2024年2月29日，合格率提高5个百分点。\n"
                        "（一）安排\n1. 核实时间\n（1）检查设备", encoding="utf-8-sig")
        self.assertEqual(self.run_cli(path, "--json"), (0, "[]\n", ""))

    def test_report_does_not_echo_content_or_edit_file(self):
        path = self.root / "稿件.txt"
        path.write_text("关于设备采购的报告\n\n请批准采购保密样机。", encoding="utf8")
        before = path.read_bytes()
        status, out, err = self.run_cli(path)
        self.assertEqual(status, 1)
        self.assertFalse(err)
        self.assertIn("第3行", out)
        self.assertIn("报告夹带请示", out)
        self.assertNotIn("保密样机", out)
        self.assertEqual(before, path.read_bytes())

    def test_request_context(self):
        path = self.root / "语境.txt"
        for draft in ["关于设备采购的请示\n妥否，请批示。", "关于采购情况的报告\n本次采购已按程序申请批准。"]:
            with self.subTest(draft=draft):
                path.write_text(draft, encoding="utf8")
                self.assertEqual(self.run_cli(path, "--json"), (0, "[]\n", ""))

    def test_clues(self):
        path = self.root / "稿件.txt"
        path.write_text("关于培训通知的通知\n教发[2024]3号\n（一）、截止目前，"
                        "到课率同比上升2%。。\n2025年2月29日待核实\n附件：课表。"
                        "\n根据根据本次安排", encoding="utf8")
        status, out, _ = self.run_cli(path, "--json")
        self.assertEqual(status, 1)
        self.assertEqual({r["rule"] for r in json.loads(out)},
                         {"文种重叠", "发文字号", "层次序号", "截止与截至", "百分比口径",
                          "标点重复", "日期无效", "占位内容", "附件标点", "词语重复"})

    def test_pending_details_and_month_day(self):
        path = self.root / "日期.md"
        path.write_text("【待核：办理时限】\n请于4月31日提交。\n截至2月29日", encoding="utf8")
        rows = lint.check(path)
        self.assertEqual([(r["location"], r["rule"]) for r in rows],
                         [("第1行", "占位内容"), ("第2行", "日期无效")])

    def test_docx_table_revision_and_split_runs(self):
        path = self.root / "稿件.docx"
        with ZipFile(path, "w") as f:
            f.writestr("word/document.xml", f"""<w:document xmlns:w="{lint.W}"><w:body>
                <w:p><w:del><w:r><w:delText>待核实</w:delText></w:r></w:del></w:p>
                <w:tbl><w:tr><w:tc><w:p><w:r><w:t>待</w:t></w:r>
                <w:ins><w:r><w:t>填写</w:t></w:r></w:ins></w:p></w:tc></w:tr></w:tbl>
                </w:body></w:document>""")
        status, out, _ = self.run_cli(path, "--json")
        self.assertEqual(status, 1)
        self.assertEqual([(i["location"], i["rule"]) for i in json.loads(out)],
                         [("正文", "修订痕迹"), ("第2段", "占位内容")])

    def test_unreadable_empty_or_unsupported(self):
        for name, content in [("不存在.txt", None), ("空.md", b" "), ("旧.doc", b"text"),
                              ("损坏.docx", b"bad"), ("编码.txt", b"\xff\xff")]:
            with self.subTest(name=name):
                path = self.root / name
                if content is not None:
                    path.write_bytes(content)
                status, out, err = self.run_cli(path)
                self.assertEqual(status, 2)
                self.assertFalse(out)
                self.assertNotIn(name, err)


if __name__ == "__main__":
    unittest.main()
