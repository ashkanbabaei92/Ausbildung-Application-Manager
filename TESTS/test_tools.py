"""Unit tests for TOOLS/build_vba.py and TOOLS/lint_vba.py (run: python3 -m unittest)."""
import os
import subprocess
import sys
import tempfile
import unittest

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "TOOLS"))
import build_vba  # noqa: E402
import lint_vba  # noqa: E402

HDR = 'Attribute VB_Name = "modX"\nOption Explicit\n'


class TestBuild(unittest.TestCase):
    def conv(self, body, hdr=HDR):
        return build_vba.convert_source(hdr + body, "modX.bas")

    def test_persian_string(self):
        out, errs = self.conv('Public Function F() As String\n    F = "\u0622\u0630\u0631 1"\nEnd Function\n')
        self.assertEqual(errs, [])
        self.assertIn('ChrW(1570) & ChrW(1584) & ChrW(1585) & " 1"', out)
        self.assertTrue(all(ord(c) < 128 for c in out))

    def test_german_and_quotes(self):
        out, errs = self.conv('Public Function F() As String\n    F = "Gr\u00fc\u00dfe ""x"""\nEnd Function\n')
        self.assertEqual(errs, [])
        self.assertIn('"Gr" & ChrW(252) & ChrW(223) & "e ""x"""', out)

    def test_comment_folding(self):
        out, errs = self.conv("' B\u00fcro \u2013 Test\n")
        self.assertEqual(errs, [])
        self.assertIn("' Buero - Test", out)

    def test_apostrophe_inside_string_not_comment(self):
        out, errs = self.conv('x = "it\'s \u00e4"\n')
        self.assertIn("ChrW(228)", out)

    def test_unicode_in_code_is_error(self):
        _, errs = self.conv("Dim \u00e4 As Long\n")
        self.assertTrue(any("outside string" in e and ":3:" in e for e in errs), errs)

    def test_const_with_unicode_is_error(self):
        _, errs = self.conv('Public Const A As String = "\u00e4"\n')
        self.assertTrue(any("Const" in e for e in errs), errs)

    def test_crlf_output(self):
        out, _ = self.conv("x = 1\n")
        self.assertNotRegex(out, r"(?<!\r)\n")
        self.assertTrue(out.endswith("\r\n"))

    def test_long_line_error(self):
        _, errs = self.conv('x = "' + "a" * 1100 + '"\n')
        self.assertTrue(any("too long" in e for e in errs))

    def test_unterminated_string(self):
        _, errs = self.conv('x = "abc\n')
        self.assertTrue(any("unterminated" in e for e in errs))

    def test_header_mismatch(self):
        errs = build_vba.check_module_header('Attribute VB_Name = "modY"\n', "modX.bas")
        self.assertTrue(errs)

    def test_cli_exit_code_nonzero(self):
        with tempfile.TemporaryDirectory() as d:
            src, out = os.path.join(d, "s"), os.path.join(d, "o")
            os.makedirs(src)
            with open(os.path.join(src, "modBad.bas"), "w", encoding="utf-8") as fh:
                fh.write('Attribute VB_Name = "modBad"\nOption Explicit\nDim \u00e4 As Long\n')
            r = subprocess.run([sys.executable, os.path.join(ROOT, "TOOLS", "build_vba.py"),
                                "--src", src, "--out", out], capture_output=True, text=True)
            self.assertEqual(r.returncode, 1)
            self.assertIn("modBad.bas:3", r.stderr)
            self.assertFalse(os.path.exists(os.path.join(out, "modBad.bas")))


class TestLint(unittest.TestCase):
    def codes(self, text, name="modX.bas", gen=False):
        issues, _ = lint_vba.lint_text(text, name, gen, False)
        return {i.code for i in issues}

    GOOD = (HDR + "Public Sub A()\n    If True Then\n        Debug.Print 1\n    End If\n"
            "    For i = 1 To 2\n    Next i\nEnd Sub\n")

    def test_good(self):
        self.assertEqual(self.codes(self.GOOD), set())

    def test_missing_option_explicit(self):
        self.assertIn("E001", self.codes('Attribute VB_Name = "modX"\nPublic Sub A()\nEnd Sub\n'))

    def test_missing_end_sub(self):
        self.assertIn("E004", self.codes(HDR + "Public Sub A()\n    x = 1\n"))

    def test_missing_end_if(self):
        self.assertIn("E004", self.codes(HDR + "Public Sub A()\n    If x Then\nEnd Sub\n"))

    def test_single_line_if_ok(self):
        self.assertEqual(self.codes(HDR + "Public Sub A()\n    If x Then y = 1\nEnd Sub\n"), set())

    def test_duplicate_proc(self):
        self.assertIn("E003", self.codes(HDR + "Sub A()\nEnd Sub\nSub a()\nEnd Sub\n"))

    def test_unterminated_string(self):
        self.assertIn("E006", self.codes(HDR + 'Sub A()\n x = "abc\nEnd Sub\n'))

    def test_non_ascii_in_generated(self):
        self.assertIn("E005", self.codes(HDR + "' \u00e4\n", gen=True))

    def test_non_ascii_in_code(self):
        self.assertIn("E005", self.codes(HDR + "Dim \u00e4 As Long\n"))

    def test_continuation_limit(self):
        body = "x = 1 + _\n" * 26 + "1\n"
        self.assertIn("E008", self.codes(HDR + "Sub A()\n" + body + "End Sub\n"))

    def test_block_keywords_in_strings_ignored(self):
        self.assertEqual(self.codes(HDR + 'Sub A()\n x = "If a Then"\nEnd Sub\n'), set())

    def test_duplicate_module_across_files(self):
        with tempfile.TemporaryDirectory() as d:
            for fn in ("a.bas", "b.bas"):
                with open(os.path.join(d, fn), "w", encoding="utf-8") as fh:
                    fh.write('Attribute VB_Name = "modX"\nOption Explicit\n')
            issues, _ = lint_vba.lint_dir(d, False, False)
            self.assertTrue({"E009", "E002"} & {i.code for i in issues})


class TestRepository(unittest.TestCase):
    def test_vba_output_is_current_and_clean(self):
        """VBA/ must equal a fresh build of SRC/ and lint without errors."""
        with tempfile.TemporaryDirectory() as d:
            r = subprocess.run([sys.executable, os.path.join(ROOT, "TOOLS", "build_vba.py"),
                                "--out", d], capture_output=True, text=True)
            self.assertEqual(r.returncode, 0, r.stderr)
            for fn in os.listdir(d):
                with open(os.path.join(d, fn), "rb") as a, \
                        open(os.path.join(ROOT, "VBA", fn), "rb") as b:
                    self.assertEqual(a.read(), b.read(), "VBA/%s is stale - run build_vba.py" % fn)
            self.assertEqual(sorted(os.listdir(d)), sorted(
                f for f in os.listdir(os.path.join(ROOT, "VBA")) if f.endswith(".bas")))
        r = subprocess.run([sys.executable, os.path.join(ROOT, "TOOLS", "lint_vba.py")],
                           capture_output=True, text=True)
        self.assertEqual(r.returncode, 0, r.stderr)


if __name__ == "__main__":
    unittest.main()
