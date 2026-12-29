"""检查独立安装所需的入口、引用和可运行样稿。"""
from pathlib import Path
import re
import subprocess
import sys
from tempfile import TemporaryDirectory
import unittest

ROOT = Path(__file__).resolve().parents[1]
SKILL = ROOT / "skills" / "gongwen-write"


class PackageTest(unittest.TestCase):
    def test_metadata(self):
        start, fields, body = (SKILL / "SKILL.md").read_text("utf8").split("---\n", 2)
        self.assertEqual(start, "")
        info = dict(field.split(": ", 1) for field in fields.strip().splitlines())
        self.assertEqual(info["name"], SKILL.name)
        self.assertRegex(info["name"], r"^[a-z0-9]+(-[a-z0-9]+)*$")
        self.assertLessEqual(len(info["name"]), 64)
        self.assertTrue(1 <= len(info["description"]) <= 1024)
        self.assertIn("$" + SKILL.name, (SKILL / "agents/openai.yaml").read_text("utf8"))
        for path in (SKILL / "references").glob("*.md"):
            self.assertIn(path.relative_to(SKILL).as_posix(), body)

    def test_local_links(self):
        pages = [ROOT / "README.md", *SKILL.rglob("*.md"), *(ROOT / "docs").glob("*.md")]
        for page in pages:
            for href in re.findall(r"\[[^\]]+\]\(([^)]+)\)", page.read_text("utf8")):
                if href.startswith(("https://", "#")):
                    continue
                target = (page.parent / href.split("#", 1)[0]).resolve()
                with self.subTest(file=page.name, href=href):
                    self.assertTrue(target.exists())
                    self.assertIn(SKILL if SKILL in page.parents else ROOT, target.parents)

    def test_example_roundtrip(self):
        with TemporaryDirectory() as directory:
            target = Path(directory) / "样例.docx"
            sample = SKILL / "assets/样稿.md"
            for script, args in [
                ("lint.py", [sample]), ("to_docx.py", [sample, target]), ("lint.py", [target])
            ]:
                result = subprocess.run([sys.executable, SKILL / "scripts" / script, *args],
                                        cwd=directory, capture_output=True, timeout=30)
                self.assertEqual(result.returncode, 0, result.stderr or result.stdout)


if __name__ == "__main__":
    unittest.main()
