# -*- coding: utf-8 -*-
import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

from docx import Document

ROOT = Path(__file__).resolve().parent.parent
REFORMAT = ROOT / "scripts" / "reformat.py"
VERIFY = ROOT / "scripts" / "verify.py"
PROFILE = ROOT / "profiles" / "gbt9704.json"


def make_doc(path, paragraphs, table=False, header=None):
    d = Document()
    for t in paragraphs:
        d.add_paragraph(t)
    if table:
        tb = d.add_table(rows=2, cols=2)
        tb.cell(0, 0).text = "项目"
        tb.cell(0, 1).text = "数值"
        tb.cell(1, 0).text = "数量"
        tb.cell(1, 1).text = "10"
        tb.cell(0, 1).merge(tb.cell(0, 0))
    if header is not None:
        d.sections[0].header.paragraphs[0].text = header
    d.save(str(path))


BASE = [
    "关于开展年度案卷评查工作的通知",
    "各执法大队：",
    "为提升案卷质量，现就年度评查工作通知如下。",
    "一、评查范围",
    "本年度办结的行政处罚案卷。",
    "（一）抽查比例",
    "各大队不低于30%。",
    "1. 抽取方式",
    "由法制部门随机抽取。",
    "二、工作要求",
    "各单位要认真组织，确保实效。",
    "2026年12月10日",
    "某某市城市管理局",
]


def run(cmd, cwd=ROOT):
    return subprocess.run([sys.executable, *cmd], cwd=str(cwd),
                          capture_output=True, text=True, encoding="utf-8", errors="replace")


class ReformatTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self.tmp.name)

    def tearDown(self):
        self.tmp.cleanup()

    def _src(self, **kw):
        p = self.dir / "input.docx"
        make_doc(p, BASE, **kw)
        return p

    def test_text_preserved_and_roles(self):
        src = self._src()
        out = self.dir / "out.docx"
        r = run([str(REFORMAT), str(src), "-o", str(out)])
        self.assertEqual(r.returncode, 0, r.stderr)
        data = json.loads(r.stdout)
        self.assertTrue(data["text_unchanged"])
        self.assertEqual(data["counts"]["title"], 1)
        self.assertEqual(data["counts"]["addressee"], 1)
        self.assertEqual(data["counts"]["h1"], 2)
        self.assertEqual(data["counts"]["h2"], 1)
        self.assertEqual(data["counts"]["h3"], 1)

    def test_refuses_existing_output(self):
        src = self._src()
        out = self.dir / "out.docx"
        out.write_text("x", encoding="utf-8")
        r = run([str(REFORMAT), str(src), "-o", str(out)])
        self.assertEqual(r.returncode, 2)

    def test_damaged_file(self):
        bad = self.dir / "bad.docx"
        bad.write_bytes(b"not a real docx")
        r = run([str(REFORMAT), str(bad)])
        self.assertNotEqual(r.returncode, 0)
        self.assertIn("无法打开文档", r.stderr)

    def test_profile_validation(self):
        p = self.dir / "bad-profile.json"
        p.write_text('{"page":{}}', encoding="utf-8")
        r = run([str(REFORMAT), "--check-profile", str(p)])
        self.assertEqual(r.returncode, 2)
        self.assertIn("配置校验失败", r.stderr)

    def test_typo_replace(self):
        src = self._src()
        fix = self.dir / "fix.json"
        fix.write_text(json.dumps({"某某市": "某市"}, ensure_ascii=False), encoding="utf-8")
        out = self.dir / "out.docx"
        r = run([str(REFORMAT), str(src), "-o", str(out), "--fix", str(fix)])
        self.assertEqual(r.returncode, 0, r.stderr)
        data = json.loads(r.stdout)
        self.assertTrue(data["text_unchanged"])
        texts = [p.text for p in Document(str(out)).paragraphs]
        self.assertIn("某市城市管理局", texts)

    def test_custom_profile_applied(self):
        src = self._src()
        prof = json.loads(PROFILE.read_text(encoding="utf-8"))
        prof["page"]["margin_top_mm"] = 36
        prof["roles"]["body"]["size_pt"] = 15
        prof["roles"]["body"]["font"] = "仿宋_GB2312"
        pp = self.dir / "custom.json"
        pp.write_text(json.dumps(prof, ensure_ascii=False), encoding="utf-8")
        out = self.dir / "out.docx"
        r = run([str(REFORMAT), str(src), "-o", str(out), "--profile", str(pp)])
        self.assertEqual(r.returncode, 0, r.stderr)
        d = Document(str(out))
        self.assertAlmostEqual(d.sections[0].top_margin.mm, 36, delta=0.5)
        body = next(p for p in d.paragraphs if p.text.startswith("为提升"))
        ea = body.runs[0]._element.rPr.rFonts.get(
            "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}eastAsia")
        self.assertEqual(ea, "仿宋_GB2312")
        self.assertAlmostEqual(body.runs[0].font.size.pt, 15, delta=0.1)

    def test_table_and_header_preserved(self):
        src = self._src(table=True, header="内部资料")
        out = self.dir / "out.docx"
        r = run([str(REFORMAT), str(src), "-o", str(out)])
        self.assertEqual(r.returncode, 0, r.stderr)
        v = run([str(VERIFY), str(out), "--reference", str(src)])
        self.assertEqual(v.returncode, 0, v.stdout + v.stderr)

    def test_verify_detects_tampering(self):
        src = self._src()
        out = self.dir / "out.docx"
        run([str(REFORMAT), str(src), "-o", str(out)])
        d = Document(str(out))
        for p in d.paragraphs:
            if p.runs and "评查" in p.text:
                p.runs[0].text = p.runs[0].text.replace("评查", "检查", 1)
                break
        d.save(str(out))
        v = run([str(VERIFY), str(out), "--reference", str(src),
                 "--report", str(self.dir / "v.json"), "--overwrite"])
        self.assertEqual(v.returncode, 1)
        self.assertIn("失败：正文文字一致", v.stdout)


if __name__ == "__main__":
    unittest.main()
