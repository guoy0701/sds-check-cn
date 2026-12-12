# -*- coding: utf-8 -*-
"""sds-check-cn 单元测试。"""

import html
import os
import sys
import tempfile
import unittest
import zipfile

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import sds_check_cn as sc  # noqa: E402

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
BAD = os.path.join(ROOT, "examples", "bad_sds.txt")
GOOD = os.path.join(ROOT, "examples", "good_sds.txt")

DOCXML_TYPES = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
    '<Default Extension="xml" ContentType="application/xml"/>'
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-'
    'officedocument.wordprocessingml.document.main+xml"/></Types>')

DOCXML_BODY = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
    '<w:body>%s</w:body></w:document>')


def _make_docx(path, lines):
    paras = "".join(
        '<w:p><w:r><w:t xml:space="preserve">%s</w:t></w:r></w:p>' % html.escape(line)
        for line in lines)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", DOCXML_TYPES)
        z.writestr("word/document.xml", DOCXML_BODY % paras)


def _errors(findings):
    return [f for f in findings if f["level"] == "error"]


class TestBadSds(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.findings = sc.check_file(BAD)

    def test_r1_missing_section_12(self):
        hits = [f for f in self.findings
                if f["rule"] == "R1" and f["level"] == "error" and "12" in f["message"]]
        self.assertTrue(hits, "应报缺第 12 部分")

    def test_r6_signal_word_error(self):
        hits = [f for f in self.findings
                if f["rule"] == "R6" and f["level"] == "error" and "信号词应为" in f["message"]]
        self.assertTrue(hits, "H314 要求信号词“危险”，现写“警告”，应报 error")

    def test_gb12268_2012_is_warn(self):
        hits = [f for f in self.findings
                if f["rule"] == "R3" and "GB 12268-2012" in f["message"]]
        self.assertTrue(hits, "应提示 GB 12268-2012 已被代替")
        self.assertEqual({f["level"] for f in hits}, {"warn"})

    def test_gb13690_2009_is_error(self):
        hits = [f for f in self.findings
                if f["rule"] == "R3" and "GB 13690-2009" in f["message"]]
        self.assertTrue(hits)
        self.assertEqual({f["level"] for f in hits}, {"error"})

    def test_r4_no_safety_law_warn(self):
        hits = [f for f in self.findings if f["rule"] == "R4" and f["level"] == "warn"]
        self.assertTrue(hits, "第 15 部分未提《危险化学品安全法》，应 warn")

    def test_r2_placeholder_warn(self):
        hits = [f for f in self.findings if f["rule"] == "R2" and f["level"] == "warn"]
        self.assertTrue(hits, "“暂无资料”单独成行，应 warn")

    def test_gb30000_2013_not_flagged(self):
        for f in self.findings:
            self.assertNotIn("30000.2", f["message"])

    def test_has_un1760_no_r7(self):
        self.assertFalse([f for f in self.findings if f["rule"] == "R7"])


class TestGoodSds(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.findings = sc.check_file(GOOD)

    def test_no_errors(self):
        errs = _errors(self.findings)
        self.assertEqual(errs, [], "good 示例不应有 error：%s" % errs)

    def test_no_r6_error(self):
        self.assertFalse([f for f in self.findings
                          if f["rule"] == "R6" and f["level"] == "error"])


class TestDocxReading(unittest.TestCase):
    def test_docx_same_as_txt(self):
        text = sc.read_text_file(GOOD)
        txt_findings = sc.check_text("good_sds.txt", text)
        tmpdir = tempfile.mkdtemp(prefix="sdsdocx")
        docx_path = os.path.join(tmpdir, "good_sds.docx")
        try:
            _make_docx(docx_path, text.splitlines())
            docx_findings = sc.check_file(docx_path)
        finally:
            import shutil
            shutil.rmtree(tmpdir, ignore_errors=True)
        self.assertEqual(len(_errors(docx_findings)), 0)
        self.assertEqual(len(_errors(docx_findings)), len(_errors(txt_findings)))


class TestCliExitCode(unittest.TestCase):
    def test_strict_and_plain(self):
        # good 示例可能产生 warn（如 H319 与 H225 混合时的保守提示），
        # 但绝不应产生 error；--strict 只在有 warn 时才返回 1。
        rc = sc.main(["check", GOOD])
        self.assertIn(rc, (0,))
        findings = sc.check_file(GOOD)
        _err, warn, _info = sc.count_levels(findings)
        rc2 = sc.main(["check", GOOD, "--strict"])
        expected = 1 if warn > 0 else 0
        self.assertEqual(rc2, expected)
        bad_rc = sc.main(["check", BAD])
        self.assertEqual(bad_rc, 1)

class TestUnNumberFormats(unittest.TestCase):
    def test_un_formats(self):
        import sds_check_cn as s
        for x in ["UN1760", "UN 1170", "联合国危险货物编号（UN号）：1170", "UN编号：1993", "UN No. 1993"]:
            self.assertTrue(s._RE_UN.search(x), x)
        for x in ["FUNC1234", "联合国编号：12345", "不受限制"]:
            self.assertFalse(s._RE_UN.search(x), x)


if __name__ == "__main__":
    unittest.main()