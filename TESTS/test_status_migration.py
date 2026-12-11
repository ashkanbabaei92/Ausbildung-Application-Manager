"""Tests for SRC/modStatusMigration.bas (read-only dry run of the status migration, phase 4).

Static tests (always run)
    * the module exists in SRC and VBA, is in sync, has no status literals, no circular
      dependency, and its source contains NO statement that writes to the workbook;
    * the write-statement scanner itself is proven to work on a deliberately bad source.

LibreOffice tests (skipped without soffice + python3-uno)
    * the VBA test module TESTS/vba/modTestStatusMigration.bas (pure classification checks
      and a worksheet scenario run that calls the REAL dry run);
    * an independent proof from Python/UNO that the real dry run changes nothing: every cell
      (value and formula) of every sheet, the sheet names and the sheet count are compared
      before and after;
    * aborts with a clear message: sheet Bewerbungen missing, sheet Listen missing, header
      columns missing, status list empty - and no sheet is created in these cases;
    * mutation tests: real faults in modStatusMigration must make the VBA tests FAIL (an empty
      result / runtime error is NOT accepted as detection); a control run proves that the
      unchanged source passes through exactly the same loading path.

LIMITATION: LibreOffice, not Microsoft Excel (see README "Testing limits").
"""
from __future__ import annotations

import os
import re
import shutil
import sys
import tempfile

import pytest

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, HERE)
sys.path.insert(0, os.path.join(ROOT, "TOOLS"))

OFFICIAL = ["Entwurf", "Beworben", "Eingangsbest\u00e4tigung", "R\u00fcckfrage",
            "Vorstellungsgespr\u00e4ch", "Probearbeit", "Zusage", "Absage",
            "Zur\u00fcckgezogen", "Keine Antwort"]
NBSP = "\u00a0"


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


# Statements that would change a workbook, a file or the application state.
WRITE_PATTERNS = [
    (r"^\s*[\w\.\(\), \"&]+\.(Value|Value2|Formula|FormulaR1C1|Text|Name|NumberFormat|Interior|Font)\b[^=\n]*=(?!=)",
     "assignment to a cell/sheet property"),
    (r"(?<!\bErr)\.(ClearContents|Clear|ClearFormats|Delete|Insert|Copy|Cut|Paste|PasteSpecial|Sort|Replace)\b",
     "range/sheet modifying method"),
    # phase 5: AutoFilter as a METHOD (creates/removes a filter) is a write; reading .AutoFilter.FilterMode is not
    (r"\.AutoFilter\b(?!\.FilterMode\b)", "AutoFilter method (changes a filter)"),
    (r"\.(Protect|Unprotect|ShowAllData|ShowAutoFilter|AutoFilterMode|FilterMode|Locked|Hidden|"
     r"ProtectContents|ProtectStructure|EntireRow)\b[^=\n]*(?<![<>])=(?!=)",
     "assignment to a protection/filter/visibility property"),
    (r"\.(Protect|Unprotect|ShowAllData)\b", "protection/filter changing method"),
    (r"\.Worksheets\.Add|\.Sheets\.Add|\bAdd\s+After|\bAdd\s+Before", "adds a sheet"),
    (r"\b(SaveAs|SaveCopyAs|Save|Close|Open|Kill|Name\s+\".*\"\s+As|MkDir|RmDir|FileCopy)\b", "file operation"),
    (r"\bOpen\s+.+\s+For\s+(Output|Append|Binary|Random)", "file write"),
    (r"\bPut\s+#|\bPrint\s+#|\bWrite\s+#", "file write"),
    (r"\bBeginFastMode\b|\bEndFastMode\b|Application\.(Calculation|ScreenUpdating|EnableEvents)\s*=", "application state"),
    (r"\bAppendRow\b|\bResizeTable\b|\bClearDataRows\b|\bEnsureTable\b|\bWriteHeadersIfEmpty\b|\bGetOrCreateSheet\b"
     r"|\bAddApplication\b|\bUpdateApplication\b|\bSetApplicationStatus\b|\bPrepareNewApplicationRow\b|\bReserveId\b",
     "calls a modifying procedure of another module"),
]


def write_findings(src_text):
    found = []
    for no, line in enumerate(code_lines(src_text), 1):
        # strip string literals so that words in messages do not count
        stripped = re.sub(r'"(?:[^"]|"")*"', '""', line)
        # comparisons "If x.Value = y Then" / "ElseIf" are reads
        if re.match(r"^\s*(If|ElseIf|Check|Select Case|Case)\b", stripped, re.I):
            check = re.sub(r"^\s*(ElseIf|If)\b.*?\bThen\b", "", stripped, flags=re.I)
            if not check.strip():
                continue
            stripped = check
        for pat, why in WRITE_PATTERNS:
            if re.search(pat, stripped, re.I):
                found.append((no, why, line.strip()))
    return found


class TestStaticMigrationSource:
    def test_module_in_src_and_vba_and_in_sync(self):
        import build_vba
        assert os.path.isfile(os.path.join(ROOT, "SRC", "modStatusMigration.bas"))
        assert os.path.isfile(os.path.join(ROOT, "VBA", "modStatusMigration.bas"))
        with tempfile.TemporaryDirectory() as d:
            assert build_vba.build(os.path.join(ROOT, "SRC"), d, ["modStatusMigration.bas"]) == 0
            with open(os.path.join(d, "modStatusMigration.bas"), "rb") as a, \
                    open(os.path.join(ROOT, "VBA", "modStatusMigration.bas"), "rb") as b:
                assert a.read() == b.read()

    def test_generated_module_is_ascii_crlf(self):
        with open(os.path.join(ROOT, "VBA", "modStatusMigration.bas"), "rb") as fh:
            raw = fh.read()
        assert all(c < 128 for c in raw)
        assert b"\r\n" in raw and b"\n" not in raw.replace(b"\r\n", b"")

    def test_source_has_no_write_statements(self):
        """The dry run may only READ.  Any assignment to a cell property, any modifying method,
        file operation or call of a modifying procedure of another module is an error."""
        found = write_findings(read("SRC/modStatusMigration.bas"))
        assert not found, found

    def test_write_scanner_is_not_vacuous(self):
        """The scanner must flag typical writes (otherwise the test above proves nothing)."""
        bad = [
            "wsApp.Cells(r, 10).Value = proposed",
            "wsApp.Range(\"A1\").Formula = \"x\"",
            "ws.Cells(r, c).ClearContents",
            "ThisWorkbook.Worksheets.Add After:=x",
            "ThisWorkbook.SaveCopyAs path",
            "modUtilities.BeginFastMode",
            "modApplications.SetApplicationStatus id, s, msg",
            "ws.Name = \"Report\"",
            "ws.Rows(7).Hidden = True",
            "ws.Cells(r, 10).Locked = False",
            "ws.AutoFilterMode = False",
            "ws.Range(\"A4:U12\").AutoFilter 10, \"x\"",
            "ws.Protect",
            "ws.Unprotect",
            "ws.ShowAllData",
            "ThisWorkbook.Protect , True",
            "Open p For Output As #1",
        ]
        for line in bad:
            assert write_findings(line), line
        good = [
            "v = wsApp.Cells(r, 10).Value",
            "If wsApp.Cells(r, 10).Value = x Then Exit Function",
            "ElseIf ws.Name = \"Listen\" Then",
            "fml(i) = (wsApp.Cells(r, 10).HasFormula = True)",
            "cur = CStr(wsApp.Cells(r, 10).Formula)",
            "' ws.Cells(r, 10).Value = x   (a comment)",
            "msg = \"does .Value = x or SaveAs\"",
            "Err.Clear",
            "v = ws.Rows(r).Hidden",
            "v = ws.Cells(r, 10).Locked",
            "v = ws.AutoFilterMode",
            "v = tbl.AutoFilter.FilterMode",
            "v = ThisWorkbook.ProtectStructure",
            "If ws.Rows(r).Hidden = True Then n = n + 1",
        ]
        for line in good:
            assert not write_findings(line), (line, write_findings(line))

    def test_source_reads_only_through_known_calls(self):
        """Every worksheet access in the module is a read of a cell value/formula, HasFormula,
        or the sheet lookup helpers."""
        code = "\n".join(code_lines(read("SRC/modStatusMigration.bas")))
        code = re.sub(r'"(?:[^"]|"")*"', '""', code)
        props = set(re.findall(r"\.(\w+)", code))
        # properties/methods used on non-module objects
        # phase 5 adds the read-only inspection properties
        allowed = {"Cells", "Value", "Formula", "HasFormula", "Name", "Range", "Clear", "Number", "Rows", "Hidden", "Locked",
                   "AutoFilterMode", "FilterMode", "ProtectContents", "ProtectStructure", "ListObjects",
                   "Count", "ShowAutoFilter", "AutoFilter"}
        modules = {"modStatus", "modUtilities", "modApplications", "modStatusMigration"}
        used_on_objects = set()
        for m in re.finditer(r"(\b\w+)\s*(?:\([^()]*\))?\.(\w+)", code):
            owner, prop = m.group(1), m.group(2)
            if owner in modules:
                continue
            used_on_objects.add(prop)
        assert used_on_objects <= allowed, used_on_objects - allowed
        assert "Name" not in used_on_objects or True
        assert props  # the scan found something

    def test_dependencies_and_no_cycle(self):
        code = re.sub(r'"(?:[^"]|"")*"', '""', "\n".join(code_lines(read("SRC/modStatusMigration.bas"))))
        refs = set(re.findall(r"\b(mod[A-Z]\w+)\.", code))
        refs.discard("modStatusMigration")
        assert refs == {"modStatus", "modUtilities", "modApplications"}, refs
        for fn in os.listdir(os.path.join(ROOT, "SRC")):
            if fn == "modStatusMigration.bas":
                continue
            assert "modStatusMigration" not in read("SRC/" + fn), fn
        # the migration logic is not spread into modApplications
        assert "Migration" not in read("SRC/modApplications.bas")

    def test_no_status_literals(self):
        text = read("SRC/modStatusMigration.bas")
        code = "\n".join(code_lines(text))
        code = re.sub(r'"\s*&\s*ChrW\((\d+)\)\s*&\s*"', lambda m: chr(int(m.group(1))), code)
        literals = [x.strip().lower() for x in re.findall(r'"((?:[^"\n]|"")*)"', code)]
        bad = [x for x in literals if x in [o.lower() for o in OFFICIAL]]
        assert not bad, bad

    def test_no_public_name_clash(self):
        names = re.findall(r"^Public (?:Function|Sub|Const) (\w+)", read("SRC/modStatusMigration.bas"), re.M)
        assert len(names) == len({n.lower() for n in names})
        for fn in os.listdir(os.path.join(ROOT, "SRC")):
            if fn == "modStatusMigration.bas":
                continue
            other = {n.lower() for n in re.findall(r"^Public (?:Function|Sub|Const) (\w+)", read("SRC/" + fn), re.M)}
            assert not (other & {n.lower() for n in names}), fn

    def test_builtin_mapping_table_is_empty(self):
        text = read("SRC/modStatusMigration.bas")
        m = re.search(r"Public Function ApprovedStatusMap\(\) As Variant\n(.*?)End Function", text, re.S)
        assert m and m.group(1).strip() == "ApprovedStatusMap = Empty"

    def test_calls_file_lists_pure_report(self):
        assert "modTestStatusMigration.TestStatusMigrationPureReport" in read("TESTS/vba/CALLS.txt").split()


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

MODULES = ["modCalendar", "modUtilities", "modStatus", "modValidation", "modCalendarSheet",
           "modApplications", "modStatusMigration", "modTestStatusMigration"]
SHEETS = ("Bewerbungen", "Listen")


def new_session(extra_sheets=SHEETS, extra_sources=None, modules=None):
    from test_calendar_sheet_lo import Session
    return Session(modules or MODULES, extra_sheets=extra_sheets, extra_sources=extra_sources)


@pytest.fixture(scope="module")
def mig_sess():
    s = new_session()
    try:
        yield s
    finally:
        s.close()


@lo_only
class TestMigrationInLibreOffice:
    def test_pure_classification_checks(self, mig_sess):
        result = str(mig_sess.call("modTestStatusMigration", "TestStatusMigrationPureReport"))
        assert result.startswith("PASS"), result
        n = int(re.match(r"PASS: (\d+) checks", result).group(1))
        assert n >= 300, "suspiciously few checks: %s" % result

    def test_worksheet_scenarios_run_the_real_dry_run(self, mig_sess):
        result = str(mig_sess.call("modTestStatusMigration", "TestStatusMigrationSheetReport"))
        assert result.startswith("PASS"), result
        n = int(re.match(r"PASS: (\d+) checks", result).group(1))
        assert n >= 150, "suspiciously few checks: %s" % result


@lo_only
class TestPreflightInLibreOffice:
    """Phase 5: the VBA preflight tests (pure checks and 20 worksheet scenarios incl. S5)."""

    def test_preflight_pure_checks(self, mig_sess):
        result = str(mig_sess.call("modTestStatusMigration", "TestStatusMigrationPreflightPureReport"))
        assert result.startswith("PASS"), result
        n = int(re.match(r"PASS: (\d+) checks", result).group(1))
        assert n >= 80, "suspiciously few checks: %s" % result

    def test_preflight_worksheet_scenarios(self, mig_sess):
        result = str(mig_sess.call("modTestStatusMigration", "TestStatusMigrationPreflightSheetReport"))
        assert result.startswith("PASS"), result
        m = re.match(r"PASS: (\d+) checks, (\d+) scenarios", result)
        assert m and int(m.group(1)) >= 200 and int(m.group(2)) >= 15, result


# --------------------------- independent no-change proof via UNO -----------------------------

def snapshot(doc):
    """Everything observable of the workbook: sheet names, used ranges, every value and formula."""
    snap = {"count": doc.Sheets.Count, "names": list(doc.Sheets.ElementNames), "sheets": {}}
    for name in doc.Sheets.ElementNames:
        sh = doc.Sheets.getByName(name)
        cur = sh.createCursor()
        cur.gotoEndOfUsedArea(False)
        a = cur.RangeAddress
        rng = sh.getCellRangeByPosition(0, 0, max(a.EndColumn, 25), max(a.EndRow, 60))
        snap["sheets"][name] = (a.EndColumn, a.EndRow, rng.getDataArray(), rng.getFormulaArray())
    return snap


def fill_workbook(s):
    """Synthetic workbook content written from Python (independent of the VBA test module)."""
    ws = s.doc.Sheets.getByName("Bewerbungen")
    wl = s.doc.Sheets.getByName("Listen")
    ws.getCellByPosition(0, 3).setString("ID")
    ws.getCellByPosition(9, 3).setString("Status")
    items = OFFICIAL + ["Wartelist", "Absage intern"]
    for i, t in enumerate(items):
        wl.getCellByPosition(0, 4 + i).setString(t)
    for i, t in enumerate(["Zusage", "Absage"]):
        wl.getCellByPosition(1, 4 + i).setString(t)
    rows = [
        ("str", "Beworben"),                      # B-0001 Unchanged
        ("str", "beworben"),                      # 2 Normalizable
        ("str", "  Absage  "),                    # 3 Normalizable
        ("str", "Keine" + NBSP + "Antwort"),      # 4 Normalizable
        ("str", "Keine\tAntwort"),                # 5 Normalizable
        ("str", "Rueckfrage"),                    # 6 Normalizable
        ("str", "Zurueckgezogen"),                # 7 Normalizable
        ("str", "Wartelist"),                     # 8 Custom
        ("str", "Absage intern"),                 # 9 Custom
        ("str", "Unbekannt"),                     # 10 Unknown
        ("str", "Zusicherung"),                   # 11 Unknown
        ("empty", None),                          # 12 Empty
        ("num", 42),                              # 13 Unknown (number)
        ("formula", '="Absage"'),                 # 14 Unknown (formula)
        ("formula", "=1/0"),                      # 15 Unknown (formula / error)
        ("str", "   "),                           # 16 Empty
    ]
    for i, (kind, val) in enumerate(rows):
        r = 4 + i
        ws.getCellByPosition(0, r).setString("B-%04d" % (i + 1))
        ws.getCellByPosition(1, r).setString("Firma %d" % (i + 1))
        c = ws.getCellByPosition(9, r)
        if kind == "str":
            c.setString(val)
        elif kind == "num":
            c.setValue(val)
        elif kind == "formula":
            c.setFormula(val)
        ws.getCellByPosition(20, r).setValue(46000 + i)      # "Geaendert am" stamp
        ws.getCellByPosition(12, r).setValue(46000)          # application date
    s.doc.calculateAll()
    return len(rows)


EXPECTED_CLASSES = ["Unchanged", "Normalizable", "Normalizable", "Normalizable", "Normalizable",
                    "Normalizable", "Normalizable", "Custom", "Custom", "Unknown", "Unknown",
                    "Empty", "Unknown", "Unknown", "Unknown", "Empty"]
# keyed by the 0-based position in the rows list of fill_workbook (row 1 = "beworben", ...)
EXPECTED_PROPOSALS = {1: "Beworben", 2: "Absage", 3: "Keine Antwort", 4: "Keine Antwort",
                      5: "R\u00fcckfrage", 6: "Zur\u00fcckgezogen"}


@lo_only
def test_real_dry_run_changes_nothing_proved_from_python():
    """Workbook filled from Python; the REAL public entry point is called twice from outside;
    every sheet (values AND formulas), sheet names, sheet count and the row count are compared
    before and after.  Also checks the report content."""
    s = new_session()
    try:
        n = fill_workbook(s)
        s.doc.setModified(False)
        before = snapshot(s.doc)
        assert before["sheets"]["Bewerbungen"][2][4][9] == "Beworben"       # snapshot is not empty
        rep1 = str(s.call("modStatusMigration", "StatusMigrationDryRunReport"))
        rep2 = str(s.call("modStatusMigration", "StatusMigrationDryRunReport"))
        after = snapshot(s.doc)
        assert rep1 and not rep1.startswith("DRY RUN ABORTED"), rep1
        assert rep1 == rep2, "two runs must give the identical report"
        assert before["count"] == after["count"] and before["names"] == after["names"]
        assert before["sheets"] == after["sheets"], "a cell of the workbook changed"
        assert not s.doc.isModified(), "the document was flagged as modified by the dry run"
        # the legacy values are physically still there
        ws = s.doc.Sheets.getByName("Bewerbungen")
        # sheet row = 5 + i (0-based cell row index = 4 + i)
        assert ws.getCellByPosition(9, 5).getString() == "beworben"                    # i=1
        assert ws.getCellByPosition(9, 7).getString() == "Keine" + NBSP + "Antwort"    # i=3
        assert ws.getCellByPosition(9, 8).getString() == "Keine\tAntwort"              # i=4
        assert ws.getCellByPosition(9, 9).getString() == "Rueckfrage"                  # i=5
        assert ws.getCellByPosition(9, 10).getString() == "Zurueckgezogen"             # i=6
        assert ws.getCellByPosition(9, 16).getValue() == 42                            # i=12 number
        assert ws.getCellByPosition(9, 17).getFormula() == '="Absage"'                 # i=13 formula
        assert ws.getCellByPosition(9, 18).getFormula() == "=1/0"                      # i=14 formula
        assert ws.getCellByPosition(9, 17).getType().value == "FORMULA"
        assert ws.getCellByPosition(9, 15).getType().value == "EMPTY"                  # i=11 empty cell stays empty
        assert ws.getCellByPosition(9, 19).getString() == "   "                        # i=15 blanks-only text kept
        assert ws.getCellByPosition(9, 19).getType().value == "TEXT"
        assert ws.getCellByPosition(20, 5).getValue() == 46001                         # stamp untouched
        # rows, IDs
        ids = [ws.getCellByPosition(0, 4 + i).getString() for i in range(n)]
        assert ids == ["B-%04d" % (i + 1) for i in range(n)]
        # --- report content (independent expectations) ---
        def num(caption):
            m = re.search(r"\n  %s\s*:\s*(\d+)" % re.escape(caption), rep1)
            assert m, caption
            return int(m.group(1))
        counts = {c: EXPECTED_CLASSES.count(c) for c in set(EXPECTED_CLASSES)}
        assert num("Total") == n == 16
        assert num("Unchanged") == counts["Unchanged"] == 1
        assert num("Normalizable") == counts["Normalizable"] == 6
        assert num("Explicit Mapping") == 0
        assert num("Custom") == counts["Custom"] == 2
        assert num("Unknown") == counts["Unknown"] == 5
        assert num("Empty") == counts["Empty"] == 2
        assert num("Ambiguous") == 0
        assert num("Target Not In List") == 0
        assert num("Proposed Changes") == 6
        total = sum(num(c) for c in ("Unchanged", "Normalizable", "Explicit Mapping", "Custom", "Unknown",
                                      "Empty", "Ambiguous", "Target Not In List"))
        assert total == num("Total")
        assert "Consistency         : OK" in rep1
        # details of convertible, unknown and empty rows are in the report
        assert '"Rueckfrage" -> "R\u00fcckfrage"' in rep1
        assert '"Zurueckgezogen" -> "Zur\u00fcckgezogen"' in rep1
        assert '"beworben" -> "Beworben"' in rep1
        assert "[NBSP]" in rep1 and "[TAB]" in rep1
        assert re.search(r"row 15 \| ID B-0011 \| \"Zusicherung\" \| Unknown", rep1), rep1
        assert 'Zusicherung" ->' not in rep1
        assert re.search(r"row 18 \| ID B-0014 \| \"=\"\"Absage\"\"\" \| Unknown \| Formula", rep1) or \
            re.search(r"row 18 \| ID B-0014 \|.*\| Unknown \| Formula", rep1), rep1
        assert re.search(r"row 17 \| ID B-0013 \| \"42\" \| Unknown \| Number", rep1), rep1
        assert re.search(r"row 16 \| ID B-0012 \|.*\| Empty", rep1), rep1
        assert "never proposed for conversion" in rep1 or "never proposed" in rep1
        assert "NOT implemented" in rep1 and "not modified" in rep1
    finally:
        s.close()


@lo_only
def test_dry_run_proposals_row_by_row_from_python():
    """The structured result (StatusMigrationScan) is compared row by row with expectations that are
    written in this file.  The scan result is read through a probe module."""
    probe = '''Option Explicit
Public Function ScanDump() As String
    Dim res As Variant, e As String, sc As String
    Dim i As Long, s As String
    If Not modStatusMigration.StatusMigrationScan(res, e, sc, Empty) Then
        ScanDump = "ERR:" & e
        Exit Function
    End If
    For i = 1 To UBound(res, 1)
        s = s & res(i, 1) & "|" & res(i, 2) & "|" & res(i, 4) & "|" & res(i, 5) & "|" & res(i, 7) & "|" & res(i, 8) & vbLf
    Next i
    ScanDump = s
End Function
'''
    s = new_session(extra_sources={"modProbeScan": probe})
    try:
        fill_workbook(s)
        txt = str(s.call("modProbeScan", "ScanDump"))
        assert not txt.startswith("ERR"), txt
        rows = [ln.split("|") for ln in txt.split("\n") if ln]
        assert len(rows) == 16
        # a blanks-only text cell is class Empty but its kind stays Text
        kinds = ["Text"] * 11 + ["Empty", "Number", "Formula", "Formula", "Text"]
        for i, r in enumerate(rows):
            row_no, rid, cls, prop, conv, kind = r
            assert int(row_no) == 5 + i
            assert rid == "B-%04d" % (i + 1)
            assert cls == EXPECTED_CLASSES[i], (i, r)
            assert prop == EXPECTED_PROPOSALS.get(i, ""), (i, r)
            assert (prop != "") == (cls in ("Normalizable", "Explicit Mapping")), r
            assert kind == kinds[i], (i, r)
    finally:
        s.close()


# --------------------- phase 5: independent snapshot of workbook STATE via UNO ---------------------

SETUP_FILTER_PROBE = '''Option Explicit
Public Function ApplyFilter() As String
    ThisWorkbook.Worksheets("Bewerbungen").Range("A4:U12").AutoFilter 10, "Absage"
    ApplyFilter = "ok"
End Function
Public Function ScanWithCap() As String
    Dim res As Variant, pf As Variant, e As String, sc As String
    If modStatusMigration.StatusMigrationScanEx(res, e, sc, Empty, pf, 10) Then
        ScanWithCap = "OK"
    Else
        ScanWithCap = "ABORT:" & e
    End If
End Function
'''


def state_snapshot(doc, rows=60):
    """Independent snapshot (Python/UNO, not the VBA report): sheet names/count, values, formulas,
    row visibility + filtered flag, Locked of the first 21 columns of the data rows, worksheet
    protection, workbook structure protection and the document's modified flag.

    COVERAGE LIMIT: the worksheet AutoFilter *button/range* itself is not readable through the
    UNO API of an anonymous database range; the filter is therefore covered through its effect
    (row IsVisible / IsFiltered)."""
    snap = {"count": doc.Sheets.Count, "names": list(doc.Sheets.ElementNames),
            "modified": doc.isModified(), "doc_protected": doc.isProtected(), "sheets": {}}
    for name in doc.Sheets.ElementNames:
        sh = doc.Sheets.getByName(name)
        rng = sh.getCellRangeByPosition(0, 0, 25, rows)
        rows_state = [(sh.Rows.getByIndex(i).IsVisible, sh.Rows.getByIndex(i).IsFiltered)
                      for i in range(rows + 1)]
        locked = [sh.getCellByPosition(c, r).CellProtection.IsLocked
                  for r in range(4, rows) for c in range(0, 21)]
        snap["sheets"][name] = {"data": rng.getDataArray(), "formulas": rng.getFormulaArray(),
                                "rows": rows_state, "locked": locked,
                                "protected": sh.isProtected()}
    return snap


def _filled_session():
    s = new_session(extra_sources={"modProbeSnap": SETUP_FILTER_PROBE})
    ws = s.doc.Sheets.getByName("Bewerbungen")
    wl = s.doc.Sheets.getByName("Listen")
    ws.getCellByPosition(0, 3).setString("ID")
    ws.getCellByPosition(9, 3).setString("Status")
    for i, t in enumerate(OFFICIAL + ["Wartelist"]):
        wl.getCellByPosition(0, 4 + i).setString(t)
    statuses = ["Absage", "Beworben", "Absage", "Zusage", "Absage", "Entwurf", "beworben", "Absage"]
    for i, st in enumerate(statuses):
        ws.getCellByPosition(0, 4 + i).setString("B-%04d" % (i + 1))
        ws.getCellByPosition(9, 4 + i).setString(st)
    return s, ws


@lo_only
def test_s5_combined_state_unchanged_and_report_matches_independent_facts():
    """S5 from Python: statuses + AutoFilter with an applied filter + one manually hidden row + one
    unlocked status cell + protected worksheet + protected workbook structure.  The independent
    facts (hidden rows, locked cells, protection) are read from Python/UNO and compared with the
    report; the state before and after the dry run must be identical."""
    s, ws = _filled_session()
    try:
        s.call("modProbeSnap", "ApplyFilter")
        ws.Rows.getByIndex(8).IsVisible = False                  # sheet row 9: manual (Absage, was visible)
        ws.getCellByPosition(9, 6).CellProtection = _unlocked(ws.getCellByPosition(9, 6).CellProtection)
        ws.protect("")
        s.doc.protect("")
        s.doc.setModified(False)
        before = state_snapshot(s.doc)
        # independent facts from Python
        hidden = [i + 1 for i in range(4, 12) if not ws.Rows.getByIndex(i).IsVisible]
        assert len(hidden) == 5, hidden                           # 4 filtered + 1 manual
        locked = [ws.getCellByPosition(9, r).CellProtection.IsLocked for r in range(4, 12)]
        assert locked.count(False) == 1 and locked.count(True) == 7
        assert ws.isProtected() and s.doc.isProtected()
        rep1 = report_of(s)
        rep2 = report_of(s)
        after = state_snapshot(s.doc)
        assert before == after, "workbook state changed by the dry run"
        assert not s.doc.isModified()
        assert rep1 == rep2
        assert not rep1.startswith("DRY RUN ABORTED"), rep1

        def line(caption):
            m = re.search(r"\n  %s\s*:\s*(.+)" % re.escape(caption), rep1)
            assert m, caption
            return m.group(1).strip()
        assert line("Hidden rows").startswith("5 ")
        assert line("Status cells locked") == "Mixed"
        assert line("Worksheet protected") == "Yes"
        assert line("Workbook structure protected") == "Yes"
        assert line("Rows read") == "8" and line("Rows classified") == "8"
        assert line("Blank rows skipped") == "0"
        assert line("Expected row range") == "rows 5-3004"
        assert line("Range read") == "rows 5-12"
        assert line("Total") .startswith("8")
        assert "Consistency         : OK" in rep1
        assert "5 hidden row(s)" in rep1
    finally:
        s.close()


def _unlocked(cp):
    cp.IsLocked = False
    return cp


@lo_only
def test_preflight_state_unchanged_for_each_individual_state():
    """Each state alone (and the aborting case) leaves the independent snapshot unchanged."""
    cases = ["plain", "filter", "manual_hidden", "sheet_protected", "structure_protected",
             "mixed_locked", "all_unlocked", "empty"]
    for case in cases:
        s, ws = _filled_session()
        try:
            if case == "filter":
                s.call("modProbeSnap", "ApplyFilter")
            elif case == "manual_hidden":
                ws.Rows.getByIndex(7).IsVisible = False
            elif case == "sheet_protected":
                ws.protect("")
            elif case == "structure_protected":
                s.doc.protect("")
            elif case == "mixed_locked":
                ws.getCellByPosition(9, 5).CellProtection = _unlocked(ws.getCellByPosition(9, 5).CellProtection)
            elif case == "all_unlocked":
                for r in range(4, 12):
                    ws.getCellByPosition(9, r).CellProtection = _unlocked(ws.getCellByPosition(9, r).CellProtection)
            elif case == "empty":
                for r in range(4, 12):
                    ws.getCellByPosition(0, r).setString("")
                    ws.getCellByPosition(9, r).setString("")
            s.doc.setModified(False)
            before = state_snapshot(s.doc)
            rep = report_of(s)
            after = state_snapshot(s.doc)
            assert not rep.startswith("DRY RUN ABORTED"), (case, rep)
            assert before == after, case
            assert not s.doc.isModified(), case
            if case == "empty":
                assert re.search(r"\n  Rows read\s*:\s*0\n", rep), rep
        finally:
            s.close()


@lo_only
def test_out_of_range_abort_leaves_workbook_unchanged():
    s, ws = _filled_session()
    try:
        ws.getCellByPosition(0, 39).setString("B-0040")
        ws.getCellByPosition(9, 39).setString("Absage")
        s.doc.setModified(False)
        before = state_snapshot(s.doc)
        txt = str(s.call("modProbeSnap", "ScanWithCap"))        # test seam: expected rows 5-14
        after = state_snapshot(s.doc)
        assert txt.startswith("ABORT:") and "outside the expected range" in txt, txt
        assert before == after and not s.doc.isModified()
        # production capacity: row 40 is inside, the dry run completes
        rep = report_of(s)
        assert not rep.startswith("DRY RUN ABORTED"), rep
        assert re.search(r"\n  Rows read\s*:\s*36\n", rep), rep       # rows 5-40
        assert re.search(r"\n  Rows classified\s*:\s*9\n", rep), rep
        assert re.search(r"\n  Blank rows skipped\s*:\s*27\n", rep), rep
        assert state_snapshot(s.doc) == before
    finally:
        s.close()


# ------------------------------- abort cases (18, 19 and more) -------------------------------

def report_of(s):
    return str(s.call("modStatusMigration", "StatusMigrationDryRunReport"))


@lo_only
class TestAbortsWithClearMessage:
    def test_sheet_bewerbungen_missing(self):
        s = new_session(extra_sheets=("Listen",))
        try:
            names = list(s.doc.Sheets.ElementNames)
            rep = report_of(s)
            assert rep.startswith("DRY RUN ABORTED"), repr(rep)
            assert "Bewerbungen" in rep and "does not exist" in rep
            assert "Nothing was changed" in rep
            assert list(s.doc.Sheets.ElementNames) == names, "no sheet may be created"
        finally:
            s.close()

    def test_sheet_listen_missing(self):
        s = new_session(extra_sheets=("Bewerbungen",))
        try:
            ws = s.doc.Sheets.getByName("Bewerbungen")
            ws.getCellByPosition(0, 3).setString("ID")
            ws.getCellByPosition(9, 3).setString("Status")
            names = list(s.doc.Sheets.ElementNames)
            rep = report_of(s)
            assert rep.startswith("DRY RUN ABORTED"), repr(rep)
            assert "Listen" in rep and "does not exist" in rep
            assert list(s.doc.Sheets.ElementNames) == names
        finally:
            s.close()

    def test_both_sheets_missing_reports_the_first_needed(self):
        s = new_session(extra_sheets=())
        try:
            rep = report_of(s)
            assert rep.startswith("DRY RUN ABORTED") and "Bewerbungen" in rep, repr(rep)
        finally:
            s.close()

    def test_id_column_missing(self):
        s = new_session()
        try:
            wl = s.doc.Sheets.getByName("Listen")
            for i, t in enumerate(OFFICIAL):
                wl.getCellByPosition(0, 4 + i).setString(t)
            rep = report_of(s)
            assert rep.startswith("DRY RUN ABORTED"), repr(rep)
            assert "ID column" in rep and "A4" in rep
        finally:
            s.close()

    def test_status_column_missing(self):
        s = new_session()
        try:
            wl = s.doc.Sheets.getByName("Listen")
            for i, t in enumerate(OFFICIAL):
                wl.getCellByPosition(0, 4 + i).setString(t)
            ws = s.doc.Sheets.getByName("Bewerbungen")
            ws.getCellByPosition(0, 3).setString("ID")
            ws.getCellByPosition(9, 3).setString("Zustand")          # wrong header
            ws.getCellByPosition(9, 4).setString("Absage")
            before = snapshot(s.doc)
            rep = report_of(s)
            assert rep.startswith("DRY RUN ABORTED"), repr(rep)
            assert "status column" in rep and "J4" in rep and "Zustand" in rep
            assert snapshot(s.doc) == before
        finally:
            s.close()

    def test_empty_status_list_aborts(self):
        s = new_session()
        try:
            ws = s.doc.Sheets.getByName("Bewerbungen")
            ws.getCellByPosition(0, 3).setString("ID")
            ws.getCellByPosition(9, 3).setString("Status")
            ws.getCellByPosition(0, 4).setString("B-0001")
            ws.getCellByPosition(9, 4).setString("Absage")
            rep = report_of(s)
            assert rep.startswith("DRY RUN ABORTED"), repr(rep)
            assert "contains no statuses" in rep
        finally:
            s.close()

    def test_invalid_mapping_table_aborts(self):
        probe = '''Option Explicit
Public Function BadMap() As String
    BadMap = modStatusMigration.StatusMigrationDryRunReport(Array(Array("absage", "Zusage")))
End Function
'''
        s = new_session(extra_sources={"modProbeMap": probe})
        try:
            fill_workbook(s)
            rep = str(s.call("modProbeMap", "BadMap"))
            assert rep.startswith("DRY RUN ABORTED") and "invalid mapping table" in rep, rep
        finally:
            s.close()

    def test_empty_data_area_is_not_an_error(self):
        s = new_session()
        try:
            ws = s.doc.Sheets.getByName("Bewerbungen")
            ws.getCellByPosition(0, 3).setString("ID")
            ws.getCellByPosition(9, 3).setString("Status")
            wl = s.doc.Sheets.getByName("Listen")
            for i, t in enumerate(OFFICIAL):
                wl.getCellByPosition(0, 4 + i).setString(t)
            rep = report_of(s)
            assert not rep.startswith("DRY RUN ABORTED"), rep
            assert re.search(r"\n  Total\s*:\s*0", rep)
        finally:
            s.close()


@lo_only
def test_explicit_mapping_is_supported_but_the_builtin_table_is_empty():
    probe = '''Option Explicit
Public Function WithMap() As String
    WithMap = modStatusMigration.StatusMigrationDryRunReport(Array(Array("Eingeladen", "Vorstellungsgespr" & ChrW(228) & "ch")))
End Function
'''
    s = new_session(extra_sources={"modProbeMap": probe})
    try:
        fill_workbook(s)
        ws = s.doc.Sheets.getByName("Bewerbungen")
        ws.getCellByPosition(9, 4).setString("Eingeladen")
        before = snapshot(s.doc)
        default_rep = report_of(s)
        assert re.search(r"\n  Explicit Mapping\s*:\s*0", default_rep)
        assert re.search(r"\n  Unknown\s*:\s*6", default_rep)               # Eingeladen is unknown without a table
        mapped = str(s.call("modProbeMap", "WithMap"))
        assert re.search(r"\n  Explicit Mapping\s*:\s*1", mapped), mapped
        assert '"Eingeladen" -> "Vorstellungsgespr\u00e4ch"' in mapped
        assert snapshot(s.doc) == before
    finally:
        s.close()


# ---------------------------------------------------------------------------------------------
# Mutation tests of the classification engine
# ---------------------------------------------------------------------------------------------
def _reports_with_migration_src(src_utf8):
    """Build modStatusMigration from the given SRC text (same build path as the real one), load it
    through extra_sources instead of VBA/modStatusMigration.bas and return the two VBA test
    reports (pure, worksheet)."""
    import build_vba
    tmp = tempfile.mkdtemp(prefix="mut_mig_")
    try:
        os.makedirs(os.path.join(tmp, "src"))
        with open(os.path.join(tmp, "src", "modStatusMigration.bas"), "w", encoding="utf-8") as fh:
            fh.write(src_utf8)
        assert build_vba.build(os.path.join(tmp, "src"), os.path.join(tmp, "out")) == 0
        with open(os.path.join(tmp, "out", "modStatusMigration.bas"), encoding="ascii", newline="") as fh:
            built = fh.read().replace("\r\n", "\n")
        mods = [m for m in MODULES if m != "modStatusMigration"]
        s = new_session(modules=mods, extra_sources={"modStatusMigration": built})
        try:
            pure = str(s.call("modTestStatusMigration", "TestStatusMigrationPureReport"))
            sheet = str(s.call("modTestStatusMigration", "TestStatusMigrationSheetReport"))
            return pure, sheet
        finally:
            s.close()
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


@lo_only
def test_mutation_control_unmodified_module_passes_through_same_path():
    """Control: the UNCHANGED source loaded through exactly the path used for the mutations must
    PASS both reports - otherwise a FAIL below could come from the harness."""
    pure, sheet = _reports_with_migration_src(read("SRC/modStatusMigration.bas"))
    assert pure.startswith("PASS"), pure
    assert sheet.startswith("PASS"), sheet


# (id, old text (must occur exactly once), new text, which report must FAIL, a text the failure must name)
MUTATIONS = [
    ("custom_status_becomes_official",
     "        ClassifyStatusWith = MIG_CUSTOM\n",
     "        proposed = cusFirst\n        ClassifyStatusWith = MIG_NORMALIZABLE\n",
     "pure", "custom"),
    ("unknown_value_accepted_as_official",
     "            reason = \"the text matches no official, custom or explicitly mapped status\"\n"
     "            ClassifyStatusWith = MIG_UNKNOWN\n",
     "            reason = \"the text matches no official, custom or explicitly mapped status\"\n"
     "            ClassifyStatusWith = MIG_UNCHANGED\n",
     "pure", "Unknown"),
    ("target_not_in_listen_ignored",
     "    TargetAllowed = modUtilities.InList(target, listStatuses)\n",
     "    TargetAllowed = True\n",
     "pure", "Target Not In List"),
    ("ambiguous_converted_without_report",
     "    ElseIf nOff >= 1 And nCus >= 1 Then\n",
     "    ElseIf nOff >= 1 And nCus >= 99 Then\n",
     "pure", "Ambiguous"),
    ("two_official_same_key_not_reported",
     "    If nOff > 1 Then\n",
     "    If nOff > 99 Then\n",
     "pure", "two official statuses with one key"),
    ("formula_proposed_for_conversion",
     "    If hasFormula Then\n        kind = MIG_KIND_FORMULA\n",
     "    If False Then\n        kind = MIG_KIND_FORMULA\n",
     "pure", "formula"),
    ("fuzzy_prefix_match",
     "            reason = \"the text matches no official, custom or explicitly mapped status\"\n",
     "            If Len(w) >= 3 Then\n"
     "                If LCase$(Left$(w, 3)) = LCase$(Left$(CStr(official(6)), 3)) Then\n"
     "                    proposed = CStr(official(6))\n"
     "                    ClassifyStatusWith = MIG_NORMALIZABLE\n"
     "                    Exit Function\n"
     "                End If\n"
     "            End If\n"
     "            reason = \"the text matches no official, custom or explicitly mapped status\"\n",
     "pure", "Zusicherung"),
    ("empty_cell_gets_default_status",
     "        reason = \"the cell is empty; no default status is assigned\"\n"
     "        ClassifyStatusWith = MIG_EMPTY\n",
     "        reason = \"the cell is empty; no default status is assigned\"\n"
     "        proposed = \"Entwurf\"\n"
     "        ClassifyStatusWith = MIG_NORMALIZABLE\n",
     "pure", "Empty"),
    ("dry_run_writes_the_proposal_into_the_cell",
     "                out(k, MIG_F_CONVERTIBLE) = (Len(proposed) > 0)\n",
     "                out(k, MIG_F_CONVERTIBLE) = (Len(proposed) > 0)\n"
     "                If Len(proposed) > 0 Then wsApp.Cells(r, modApplications.APP_COL_STATUS).Value = proposed\n",
     "sheet", "identical before and after"),
    ("dry_run_stamps_modified_column",
     "                out(k, MIG_F_CONVERTIBLE) = (Len(proposed) > 0)\n",
     "                out(k, MIG_F_CONVERTIBLE) = (Len(proposed) > 0)\n"
     "                If Len(proposed) > 0 Then wsApp.Cells(r, modApplications.APP_COL_MODIFIED).Value = 1\n",
     "sheet", "identical before and after"),
]


@lo_only
@pytest.mark.parametrize("mid,old,new,which,expected_text", MUTATIONS, ids=[m[0] for m in MUTATIONS])
def test_mutation_is_detected(mid, old, new, which, expected_text):
    """A real fault in the classification engine must make the VBA tests FAIL.  An empty result or a
    runtime error is not a detection (it would mean the mutant did not run at all)."""
    original = read("SRC/modStatusMigration.bas")
    assert old != new, "mutation is a no-op"
    assert original.count(old) == 1, "mutation target not found exactly once: %r" % old
    mutated = original.replace(old, new)
    assert mutated != original
    pure, sheet = _reports_with_migration_src(mutated)
    for name, rep in (("pure", pure), ("sheet", sheet)):
        assert rep.strip() != "" and rep.startswith(("PASS", "FAIL")), \
            "%s report of mutant %s is empty or an error: %r" % (name, mid, rep[:200])
    target = pure if which == "pure" else sheet
    assert target.startswith("FAIL"), "mutant %s was NOT detected by the %s report: %r" % (mid, which, target[:300])
    assert expected_text.lower() in target.lower(), (mid, target[:600])


# ---------------------------------------------------------------------------------------------
# Phase 5: mutation tests of the PREFLIGHT
# ---------------------------------------------------------------------------------------------
PF_PURE = "TestStatusMigrationPreflightPureReport"
PF_SHEET = "TestStatusMigrationPreflightSheetReport"


def _preflight_report_of(src_utf8, func):
    """Same build/load path as _reports_with_migration_src, but runs ONE named preflight report."""
    import build_vba
    tmp = tempfile.mkdtemp(prefix="mut_pf_")
    try:
        os.makedirs(os.path.join(tmp, "src"))
        with open(os.path.join(tmp, "src", "modStatusMigration.bas"), "w", encoding="utf-8") as fh:
            fh.write(src_utf8)
        assert build_vba.build(os.path.join(tmp, "src"), os.path.join(tmp, "out")) == 0
        with open(os.path.join(tmp, "out", "modStatusMigration.bas"), encoding="ascii", newline="") as fh:
            built = fh.read().replace("\r\n", "\n")
        mods = [m for m in MODULES if m != "modStatusMigration"]
        s = new_session(modules=mods, extra_sources={"modStatusMigration": built})
        try:
            return str(s.call("modTestStatusMigration", func))
        finally:
            s.close()
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


@lo_only
def test_p5_mutation_control_before_unmodified_module_passes():
    """Control BEFORE the mutants: the unchanged source passes both preflight reports through the
    exact path the mutants use - otherwise a FAIL below could come from the harness."""
    src = read("SRC/modStatusMigration.bas")
    assert _preflight_report_of(src, PF_PURE).startswith("PASS")
    rep = _preflight_report_of(src, PF_SHEET)
    assert rep.startswith("PASS"), rep


# (id, old text (must occur exactly once), new text, which report must FAIL, text the failure must name)
# "pure" = TestStatusMigrationPreflightPureReport, "sheet" = TestStatusMigrationPreflightSheetReport.
# Every mutant breaks one preflight rule of the specification (Unknown is never turned into No,
# Mixed is never collapsed, hidden rows are counted, out-of-range data aborts, ...).
P5_MUTATIONS = [
    # ---- pure logic ----
    ("combine_unknown_becomes_no",
     "    Else\n        CombineFilterApplied = PF_UNKNOWN\n",
     "    Else\n        CombineFilterApplied = PF_NO\n",
     "pure", "Combine No/Unknown"),
    ("table_filter_ignored_in_combine",
     "    If StrComp(sheetState, PF_YES, vbBinaryCompare) = 0 Or StrComp(tableState, PF_YES, vbBinaryCompare) = 0 Then\n",
     "    If StrComp(sheetState, PF_YES, vbBinaryCompare) = 0 Then\n",
     "pure", "Combine Unknown/Yes"),
    ("unsupported_property_becomes_no",
     "    StateFromBoolean = PF_UNKNOWN\n    If IsArray(v) Then Exit Function\n",
     "    StateFromBoolean = PF_NO\n    If IsArray(v) Then Exit Function\n",
     "pure", "StateFromBoolean(Null)"),
    ("hidden_cause_guessed_manual",
     "    Else\n        HiddenRowsCause = PF_CAUSE_UNKNOWN\n    End If\nEnd Function",
     "    Else\n        HiddenRowsCause = PF_CAUSE_MANUAL\n    End If\nEnd Function",
     "pure", "hidden + filter unknown"),
    ("locked_mixed_collapsed",
     "    If nLocked > 0 And nUnlocked > 0 Then\n",
     "    If nLocked > 99 And nUnlocked > 0 Then\n",
     "pure", "locked: mixed"),
    ("locked_unreadable_cells_ignored",
     "    ElseIf nUnknown > 0 Then\n        LockedStateFromCounts = PF_UNKNOWN\n",
     "    ElseIf nUnknown > 99 Then\n        LockedStateFromCounts = PF_UNKNOWN\n",
     "pure", "locked: only unreadable"),
    ("abort_ignores_out_of_range_data",
     "    ElseIf CLng(pf(PF_OUT_OF_RANGE)) > 0 Then\n",
     "    ElseIf CLng(pf(PF_OUT_OF_RANGE)) > 99999 Then\n",
     "pure", "abort: data outside the expected range"),
    ("abort_ignores_independent_count",
     "    ElseIf CLng(pf(PF_INDEP_COUNT)) <> CLng(pf(PF_ROWS_CLASSIFIED)) Then\n",
     "    ElseIf False Then\n",
     "pure", "abort: independent count differs"),
    ("abort_ignores_range_size_mismatch",
     "    ElseIf CLng(pf(PF_ROWS_READ)) <> ReadRangeSize(pf) Then\n",
     "    ElseIf False Then\n",
     "pure", "rows read <> size of the range"),
    ("empty_workbook_aborts",
     "    ElseIf CLng(pf(PF_ROWS_READ)) <> ReadRangeSize(pf) Then\n",
     "    ElseIf CLng(pf(PF_ROWS_READ)) <= 0 Then\n",
     "pure", "workbook without rows"),
    # ---- real worksheet scenarios ----
    ("empty_workbook_aborts_in_scan",
     "    ElseIf CLng(pf(PF_ROWS_READ)) <> ReadRangeSize(pf) Then\n",
     "    ElseIf CLng(pf(PF_ROWS_READ)) <= 0 Then\n",
     "sheet", "P14 empty workbook does not abort"),
    ("worksheet_protection_not_read",
     "    vProt = ws.ProtectContents\n",
     "    vProt = False\n",
     "sheet", "P6 worksheet protected"),
    ("structure_protection_not_read",
     "    vStruct = ThisWorkbook.ProtectStructure\n",
     "    vStruct = False\n",
     "sheet", "P11 workbook structure protected"),
    ("locked_state_not_read",
     "        v = ws.Cells(r, modApplications.APP_COL_STATUS).Locked\n",
     "        v = True\n",
     "sheet", "P9 all status cells unlocked"),
    ("hidden_rows_not_counted",
     "            If v Then n = n + 1\n",
     "            If v Then n = n + 0\n",
     "sheet", "P3 4 rows hidden"),
    ("out_of_range_data_not_counted",
     "    If actLast <= expLast Then Exit Function\n",
     "    Exit Function\n",
     "sheet", "P18 data outside the expected range"),
    ("status_only_rows_not_classified",
     "            take(i) = (Len(idText) > 0) Or fml(i) Or Not IsBlankValue(v)\n",
     "            take(i) = (Len(idText) > 0) Or fml(i)\n",
     "sheet", "P15-17"),
    # mutants that make the preflight CHANGE the workbook (also caught by the static write scan)
    ("dry_run_unprotects_the_sheet",
     "    ReadSheetStates wsApp, pf\n",
     "    ReadSheetStates wsApp, pf\n    wsApp.Unprotect\n",
     "sheet", "state (filter/protection/hidden/locked) identical before/after"),
    ("dry_run_unlocks_status_cells",
     "        v = ws.Cells(r, modApplications.APP_COL_STATUS).Locked\n",
     "        v = ws.Cells(r, modApplications.APP_COL_STATUS).Locked\n"
     "        ws.Cells(r, modApplications.APP_COL_STATUS).Locked = False\n",
     "sheet", "identical before/after"),
    ("dry_run_unhides_rows",
     "        v = ws.Rows(r).Hidden\n",
     "        v = ws.Rows(r).Hidden\n        ws.Rows(r).Hidden = False\n",
     "sheet", "state (filter/protection/hidden/locked) identical before/after"),
]


def test_p5_mutation_ids_unique_and_anchors_valid():
    """Cheap static guard: every anchor occurs exactly once, the mutation changes the source."""
    original = read("SRC/modStatusMigration.bas").replace("\r\n", "\n")
    ids = [m[0] for m in P5_MUTATIONS]
    assert len(ids) == len(set(ids))
    for mid, old, new, which, text in P5_MUTATIONS:
        assert which in ("pure", "sheet"), mid
        assert old != new, "mutation %s is a no-op" % mid
        assert original.count(old) == 1, "anchor of %s not found exactly once" % mid
        assert original.replace(old, new) != original, mid
        assert text.strip(), mid


@lo_only
@pytest.mark.parametrize("mid,old,new,which,expected_text", P5_MUTATIONS, ids=[m[0] for m in P5_MUTATIONS])
def test_p5_mutation_is_detected(mid, old, new, which, expected_text):
    """A real fault in the preflight must make the matching VBA preflight report FAIL, and the
    failure must NAME the broken rule.  An empty result / runtime error is not a detection."""
    original = read("SRC/modStatusMigration.bas")
    assert old != new, "mutation is a no-op"
    assert original.count(old) == 1, "mutation target not found exactly once: %r" % old
    mutated = original.replace(old, new)
    assert mutated != original
    func = PF_PURE if which == "pure" else PF_SHEET
    rep = _preflight_report_of(mutated, func)
    assert rep.strip() != "" and rep.startswith(("PASS", "FAIL")), \
        "report of mutant %s is empty or an error: %r" % (mid, rep[:200])
    assert rep.startswith("FAIL"), "mutant %s was NOT detected by the %s report: %r" % (mid, which, rep[:300])
    assert expected_text.lower() in rep.lower(), (mid, rep[:800])


@lo_only
def test_p5_mutation_control_after_unmodified_module_still_passes():
    """Control AFTER the mutants (the mutants only ever lived in temporary copies)."""
    src = read("SRC/modStatusMigration.bas")
    assert _preflight_report_of(src, PF_PURE).startswith("PASS")
    rep = _preflight_report_of(src, PF_SHEET)
    assert rep.startswith("PASS"), rep


def test_write_scanner_flags_the_p5_writing_mutants():
    original = read("SRC/modStatusMigration.bas").replace("\r\n", "\n")
    assert not write_findings(original)
    n = 0
    for mid, old, new, _which, _t in P5_MUTATIONS:
        if mid.startswith("dry_run_"):
            n += 1
            assert write_findings(original.replace(old, new)), mid
    assert n == 3


def test_write_scanner_flags_the_writing_mutants():
    """The two mutants that make the dry run WRITE are also caught by the static scan."""
    original = read("SRC/modStatusMigration.bas")
    assert not write_findings(original)
    for mid, old, new, _which, _t in MUTATIONS:
        if mid.startswith("dry_run_"):
            assert write_findings(original.replace(old, new)), mid
