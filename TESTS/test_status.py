"""Tests for SRC/modStatus.bas (central application statuses).

Two kinds of tests:

* Static tests (always run): the status names are read from the source text of
  modStatus.bas and compared with an independent list written down in this file;
  other modules must not contain status literals; SRC and VBA must be in sync.
* LibreOffice tests (skipped without soffice + python3-uno): the VBA test module
  TESTS/vba/modTestStatus.bas is executed (pure checks) and the worksheet checks
  of modApplications run in a real Calc document.

LIMITATION: LibreOffice, not Microsoft Excel (see README "Testing limits").
"""
from __future__ import annotations

import os
import re
import shutil
import sys

import pytest

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, HERE)
sys.path.insert(0, os.path.join(ROOT, "TOOLS"))

# Independent expectation (NOT derived from the VBA code).
OFFICIAL = ["Entwurf", "Beworben", "Eingangsbest\u00e4tigung", "R\u00fcckfrage",
            "Vorstellungsgespr\u00e4ch", "Probearbeit", "Zusage", "Absage",
            "Zur\u00fcckgezogen", "Keine Antwort"]
CLOSED = ["Zusage", "Absage", "Zur\u00fcckgezogen", "Keine Antwort"]


def read(rel):
    with open(os.path.join(ROOT, rel), encoding="utf-8") as fh:
        return fh.read()


def code_lines(text):
    """Lines without comments (strings are kept)."""
    out = []
    for line in text.splitlines():
        in_str, res = False, []
        for ch in line:
            if ch == '"':
                in_str = not in_str
            if ch == "'" and not in_str:
                break
            res.append(ch)
        out.append("".join(res))
    return out


class TestStaticStatusSource:
    def test_module_exists_in_src_and_vba(self):
        assert os.path.isfile(os.path.join(ROOT, "SRC", "modStatus.bas"))
        assert os.path.isfile(os.path.join(ROOT, "VBA", "modStatus.bas"))

    def test_src_and_vba_in_sync(self):
        import build_vba
        import tempfile
        with tempfile.TemporaryDirectory() as d:
            assert build_vba.build(os.path.join(ROOT, "SRC"), d, ["modStatus.bas"]) == 0
            with open(os.path.join(d, "modStatus.bas"), "rb") as a, \
                    open(os.path.join(ROOT, "VBA", "modStatus.bas"), "rb") as b:
                assert a.read() == b.read()

    def test_generated_module_is_ascii_crlf(self):
        with open(os.path.join(ROOT, "VBA", "modStatus.bas"), "rb") as fh:
            raw = fh.read()
        assert all(c < 128 for c in raw)
        assert b"\r\n" in raw and b"\n" not in raw.replace(b"\r\n", b"")

    def test_every_official_status_is_defined_exactly_once(self):
        src = "\n".join(code_lines(read("SRC/modStatus.bas")))
        consts = re.findall(r'Public Const STATUS_\w+ As String = "([^"]+)"', src)
        funcs = []
        # umlaut statuses:  StatusX = "Eingangsbest" & ChrW(228) & "tigung"
        for x in re.findall(r'^\s*Status(?:Confirmation|Inquiry|Interview|Withdrawn) = (.+)$', src, re.M):
            parts = re.findall(r'"([^"]*)"|ChrW\((\d+)\)', x)
            funcs.append("".join(chr(int(n)) if n else p for p, n in parts))
        found = consts + funcs
        assert sorted(found) == sorted(OFFICIAL)
        assert len(set(f.lower() for f in found)) == len(OFFICIAL)

    def test_no_public_duplicates_with_other_modules(self):
        # the project-wide check is lint E010 (run by test_tools.py); this is a direct check
        names = re.findall(r'^Public (?:Function|Sub|Const) (\w+)', read("SRC/modStatus.bas"), re.M)
        assert len(names) == len(set(n.lower() for n in names))
        for fn in os.listdir(os.path.join(ROOT, "SRC")):
            if fn in ("modStatus.bas",):
                continue
            other = set(n.lower() for n in re.findall(
                r'^Public (?:Function|Sub|Const) (\w+)', read("SRC/" + fn), re.M))
            assert not (other & set(n.lower() for n in names)), fn

    @pytest.mark.parametrize("fn", ["modApplications.bas", "modValidation.bas", "modUtilities.bas",
                                    "modCalendar.bas", "modCalendarSheet.bas"])
    def test_no_hardcoded_status_literals_elsewhere(self, fn):
        """No other module may use a status name as a string literal in code.

        ChrW fragments are joined first, so "Zur" & ChrW(252) & "ckgezogen" is caught too.
        A literal counts when it IS a status name (case-insensitive, trimmed); longer
        message texts that merely mention a field name (e.g. "Datum des Vorstellungsgespraechs
        ist ungueltig.") are not statuses.  AppHeaders is excluded: its entries are sheet
        COLUMN TITLES ("Vorstellungsgespraech" is the title of the interview-date column).
        """
        text = read("SRC/" + fn)
        text = re.sub(r"Public Function AppHeaders\(\).*?End Function", "", text, flags=re.S)
        code = "\n".join(code_lines(text))
        code = re.sub(r'"\s*&\s*ChrW\((\d+)\)\s*&\s*"', lambda m: chr(int(m.group(1))), code)
        literals = [x.strip().lower() for x in re.findall(r'"((?:[^"\n]|"")*)"', code)]
        official = [o.lower() for o in OFFICIAL]
        bad = [x for x in literals if x in official]
        assert not bad, "%s: status literal(s) in code: %r" % (fn, bad)

    def test_literal_check_is_not_vacuous(self):
        """The same scan must find the statuses inside modStatus itself."""
        code = "\n".join(code_lines(read("SRC/modStatus.bas")))
        code = re.sub(r'"\s*&\s*ChrW\((\d+)\)\s*&\s*"', lambda m: chr(int(m.group(1))), code)
        literals = {x.strip().lower() for x in re.findall(r'"((?:[^"\n]|"")*)"', code)}
        assert set(o.lower() for o in OFFICIAL) <= literals

    def test_status_users_depend_on_modstatus(self):
        assert "modStatus." in read("SRC/modValidation.bas")
        assert "modStatus." in read("SRC/modApplications.bas")

    def test_no_circular_dependency(self):
        """modStatus may call modUtilities only; modUtilities must not know modStatus."""
        refs = set(re.findall(r'\b(mod\w+)\.', "\n".join(code_lines(read("SRC/modStatus.bas")))))
        refs.discard("modStatus")
        assert refs == {"modUtilities"}, refs
        assert "modStatus" not in read("SRC/modUtilities.bas")
        for fn in ("modCalendar.bas", "modCalendarSheet.bas"):
            assert "modStatus" not in read("SRC/" + fn)

    def test_calls_file_lists_status_report(self):
        assert "modTestStatus.TestStatusReport" in read("TESTS/vba/CALLS.txt").split()


# ---------------------------------------------------------------------------
# LibreOffice
# ---------------------------------------------------------------------------
try:
    import uno  # noqa: F401
    HAVE_UNO = True
except Exception:  # pragma: no cover
    HAVE_UNO = False

lo_only = pytest.mark.skipif(not (HAVE_UNO and shutil.which("soffice")),
                             reason="LibreOffice with python3-uno not available")

MODULES = ["modCalendar", "modUtilities", "modStatus", "modValidation",
           "modCalendarSheet", "modApplications", "modTestStatus"]


@pytest.fixture(scope="module")
def status_sess():
    from test_calendar_sheet_lo import Session
    s = Session(MODULES, extra_sheets=("Bewerbungen", "Listen"))
    try:
        yield s
    finally:
        s.close()


@lo_only
class TestStatusInLibreOffice:
    def test_pure_vba_checks(self, status_sess):
        result = str(status_sess.call("modTestStatus", "TestStatusReport"))
        assert result.startswith("PASS"), result
        n = int(re.match(r"PASS: (\d+) checks", result).group(1))
        assert n >= 200, "suspiciously few checks: %s" % result

    def test_worksheet_checks(self, status_sess):
        result = str(status_sess.call("modTestStatus", "TestStatusSheetReport"))
        assert result.startswith("PASS"), result

    def test_status_cells_in_sheet(self, status_sess):
        """Independent look at the sheet content written by the previous test."""
        ws = status_sess.doc.Sheets.getByName("Bewerbungen")
        rows = {}
        for r in range(4, 12):
            rid = ws.getCellByPosition(0, r).getString()
            if rid:
                rows[rid] = ws.getCellByPosition(9, r).getString()
        # B-0001 draft, B-0002 Absage (Beworben -> Probearbeit -> Absage), B-0003 withdrawn,
        # B-0004 = row prepared by PrepareNewApplicationRow
        assert rows.get("B-0001") == "Entwurf", rows
        assert rows.get("B-0002") == "Absage", rows
        assert rows.get("B-0003") == "Zur\u00fcckgezogen", rows
        assert "Unbekannt" not in rows.values()


@lo_only
def test_mutation_wrong_status_spelling_is_detected():
    """A wrong spelling in modStatus must make the VBA tests fail (tests are not vacuous)."""
    import tempfile
    from test_calendar_sheet_lo import Session
    import build_vba
    tmp = tempfile.mkdtemp(prefix="mut_status_")
    try:
        text = read("SRC/modStatus.bas").replace('"Keine Antwort"', '"Keine  Antwort"')
        assert text != read("SRC/modStatus.bas")
        os.makedirs(os.path.join(tmp, "src"))
        with open(os.path.join(tmp, "src", "modStatus.bas"), "w", encoding="utf-8") as fh:
            fh.write(text)
        assert build_vba.build(os.path.join(tmp, "src"), os.path.join(tmp, "out")) == 0
        with open(os.path.join(tmp, "out", "modStatus.bas"), encoding="ascii") as fh:
            mutated = fh.read()
        mods = [m for m in MODULES if m != "modStatus"]
        s = Session(mods, extra_sheets=("Bewerbungen", "Listen"),
                    extra_sources={"modStatus": mutated.replace("\r\n", "\n")})
        try:
            result = str(s.call("modTestStatus", "TestStatusReport"))
            assert result.startswith("FAIL"), result
        finally:
            s.close()
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
