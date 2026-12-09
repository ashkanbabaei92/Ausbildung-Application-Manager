"""Worksheet-level tests of the JalaliText UDF (SRC/modCalendarSheet.bas).

These tests run in LibreOffice Calc (headless, via UNO).  The VBA modules from
VBA/ are embedded in a document, the document is saved and re-loaded (LibreOffice
only activates document macros as cell functions after loading), and real cell
formulas ``=JalaliText(...)`` are calculated by the spreadsheet engine.

Expected values come from TESTS/jalali_reference.py (an independent Python
implementation), never from the VBA code under test.

LIMITATION: this is LibreOffice, not Microsoft Excel.  See README.md
("Testing limits") for what is and is not proven.
"""
from __future__ import annotations

import datetime
import os
import shutil
import subprocess
import sys
import tempfile
import time

import pytest

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, HERE)
sys.path.insert(0, os.path.join(ROOT, "TOOLS"))

import jalali_reference as jr  # noqa: E402

try:
    import uno  # noqa: F401
    from com.sun.star.beans import PropertyValue
    HAVE_UNO = True
except Exception:  # pragma: no cover
    HAVE_UNO = False

pytestmark = pytest.mark.skipif(
    not (HAVE_UNO and shutil.which("soffice")),
    reason="LibreOffice with python3-uno not available")

import lo_vba_runner as runner  # noqa: E402

ERR_VALUE = 519   # LibreOffice error code of #VALUE!
ERR_NA = 32767    # #N/A
ERR_NAME = 525    # #NAME?

# LibreOffice/Excel difference (documented in README "Testing limits"):
# when a Basic UDF returns CVErr(2015), Excel shows a real #VALUE! error, whereas
# LibreOffice shows the TEXT "Error 2015" in a cell whose error code is 0.
# is_value_error() accepts exactly these two representations and nothing else
# (in particular not "", not a date, not #NAME?).
LO_CVERR_TEXT = {2015: "Error 2015", 2042: "Error 2042", 2007: "Error 2007"}


def is_value_error(result):
    err, txt = result
    return err == ERR_VALUE or (err == 0 and txt == LO_CVERR_TEXT[2015])

PERSIAN_MONTHS = ["فروردین", "اردیبهشت", "خرداد", "تیر", "مرداد", "شهریور",
                  "مهر", "آبان", "آذر", "دی", "بهمن", "اسفند"]
PERSIAN_WEEKDAYS_SAT_FIRST = ["شنبه", "یکشنبه", "دوشنبه", "سه\u200cشنبه",
                              "چهارشنبه", "پنجشنبه", "جمعه"]
PERSIAN_ZERO = 0x6F0


def serial(y, m, d):
    return (datetime.date(y, m, d) - datetime.date(1899, 12, 30)).days


def jtext(jy, jm, jd):
    return "%04d/%02d/%02d" % (jy, jm, jd)


def persian(s):
    return "".join(chr(PERSIAN_ZERO + int(c)) if c.isdigit() else c for c in s)


def pv(name, value):
    p = PropertyValue()
    p.Name, p.Value = name, value
    return p


class Session:
    """One LibreOffice instance with a reloaded document that contains the VBA modules."""

    def __init__(self, module_names, extra_sheets=(), extra_sources=None):
        self.tmp = tempfile.mkdtemp(prefix="lo_sheet_")
        self.port = runner.free_port()
        self.profile = tempfile.mkdtemp(prefix="lo_profile_")
        self.proc = runner.start_office(self.port, self.profile)
        self.ctx = runner.connect(self.port)
        smgr = self.ctx.ServiceManager
        self.smgr = smgr
        self.desktop = smgr.createInstanceWithContext("com.sun.star.frame.Desktop", self.ctx)
        self._allow_macros()
        doc = self.desktop.loadComponentFromURL("private:factory/scalc", "_blank", 0,
                                                (pv("Hidden", True),))
        libs = doc.BasicLibraries
        if not libs.hasByName("Standard"):
            libs.createLibrary("Standard")
        lib = libs.getByName("Standard")
        test_build = os.path.join(self.tmp, "tests")
        os.makedirs(test_build)
        import build_vba
        assert build_vba.build(os.path.join(ROOT, "TESTS", "vba"), test_build) == 0
        for name in module_names:
            for d in (os.path.join(ROOT, "VBA"), test_build):
                path = os.path.join(d, name + ".bas")
                if os.path.isfile(path):
                    lib.insertByName(name, runner.prepare_source(path))
                    break
            else:
                raise RuntimeError("module %s not found" % name)
        for name, text in (extra_sources or {}).items():
            lib.insertByName(name, "Option VBASupport 1\n" + text)
        for sheet_name in extra_sheets:
            doc.Sheets.insertNewByName(sheet_name, doc.Sheets.Count)
        path = os.path.join(self.tmp, "book.ods")
        doc.storeToURL("file://" + path, (pv("FilterName", "calc8"),))
        doc.close(True)
        self.doc = self.desktop.loadComponentFromURL(
            "file://" + path, "_blank", 0, (pv("Hidden", True), pv("MacroExecutionMode", 4)))
        self.sheet = self.doc.Sheets.getByIndex(0)
        self.provider = smgr.createInstanceWithContext(
            "com.sun.star.script.provider.MasterScriptProviderFactory",
            self.ctx).createScriptProvider(self.doc)

    def _allow_macros(self):
        cp = self.smgr.createInstanceWithContext(
            "com.sun.star.configuration.ConfigurationProvider", self.ctx)
        ca = cp.createInstanceWithArguments(
            "com.sun.star.configuration.ConfigurationUpdateAccess",
            (pv("nodepath", "/org.openoffice.Office.Common/Security/Scripting"),))
        ca.setPropertyValue("MacroSecurityLevel", 0)
        ca.commitChanges()

    def call(self, module, func):
        url = "vnd.sun.star.script:Standard.%s.%s?language=Basic&location=document" % (module, func)
        result, _i, _o = self.provider.getScript(url).invoke((), (), ())
        return result

    def close(self):
        try:
            self.doc.close(True)
        except Exception:
            pass
        try:
            self.desktop.terminate()
        except Exception:
            pass
        try:
            self.proc.wait(timeout=20)
        except Exception:
            self.proc.kill()
        shutil.rmtree(self.profile, ignore_errors=True)
        shutil.rmtree(self.tmp, ignore_errors=True)

    # --- cell helpers ----------------------------------------------------
    def cell(self, col, row):
        return self.sheet.getCellByPosition(col, row)

    def put(self, col, row, spec):
        c = self.cell(col, row)
        kind = spec[0]
        if kind == "empty":
            c.clearContents(1 | 2 | 4 | 16)
        elif kind == "num":
            c.setValue(spec[1])
        elif kind == "str":
            c.setString(spec[1])
        elif kind == "datecell":       # number cell with a date number format
            c.setValue(spec[1])
            fmts = self.doc.NumberFormats
            loc = uno.createUnoStruct("com.sun.star.lang.Locale")
            key = fmts.queryKey("DD.MM.YYYY", loc, False)
            if key == -1:
                key = fmts.addNew("DD.MM.YYYY", loc)
            c.NumberFormat = key
        elif kind == "formula":
            c.setFormula(spec[1])
        elif kind == "bool":
            c.setFormula("=TRUE()")
        else:
            raise ValueError(kind)

    def udf(self, spec, *extra):
        """Evaluate =JalaliText(A1[;extra...]) with A1 set from spec.  -> (error, text)."""
        self.put(0, 0, spec)
        args = ["A1"] + [a for a in extra]
        self.cell(1, 0).setFormula("=JalaliText(%s)" % ";".join(args))
        self.doc.calculateAll()
        c = self.cell(1, 0)
        return c.getError(), c.getString()


@pytest.fixture(scope="module")
def sess():
    s = Session(["modCalendar", "modUtilities", "modValidation", "modCalendarSheet"])
    try:
        yield s
    finally:
        s.close()


# --------------------------------------------------------------------------
# JalaliText in real cell formulas
# --------------------------------------------------------------------------

class TestNoNameError:
    def test_function_is_known_to_the_spreadsheet(self, sess):
        err, txt = sess.udf(("num", serial(2026, 12, 7)))
        assert err != ERR_NAME and txt != "#NAME?"
        assert (err, txt) == (0, "1405/09/16")

    def test_detection_of_name_error_is_meaningful(self, sess):
        """An unknown function must produce #NAME? here - otherwise the check above proves nothing."""
        sess.put(0, 0, ("num", 1))
        sess.cell(1, 0).setFormula("=NoSuchUdfAnywhere(A1)")
        sess.doc.calculateAll()
        assert sess.cell(1, 0).getError() == ERR_NAME

    def test_original_bug_reproduced_without_the_module(self):
        """Without modCalendarSheet the Phase-2b formula really yields #NAME? (the reported bug)."""
        s = Session(["modCalendar", "modUtilities", "modStatus", "modValidation", "modApplications"])
        try:
            s.put(0, 0, ("num", serial(2026, 12, 7)))
            formula = str(s.call("modApplications", "JalaliFormulaR1C1"))
            assert "JalaliText" in formula
            s.cell(1, 0).setFormula('=IF(A1="";"";JalaliText(A1))')
            s.doc.calculateAll()
            assert s.cell(1, 0).getError() == ERR_NAME
        finally:
            s.close()


class TestValidConversion:
    # (gregorian y, m, d) -> jalali expected comes from the independent reference
    CASES = [
        (2026, 12, 7), (2026, 3, 20), (2026, 3, 21), (2024, 3, 20), (2025, 3, 20),
        (2021, 3, 20), (2024, 2, 29), (2026, 12, 31), (2027, 1, 1), (2026, 9, 22),
        (2026, 9, 23), (2026, 4, 20), (2026, 10, 22), (2027, 3, 20), (2000, 1, 1),
        (1990, 6, 15), (2100, 3, 21),
    ]

    @pytest.mark.parametrize("g", CASES)
    def test_serial_number(self, sess, g):
        exp = jtext(*jr.gregorian_to_jalali(*g))
        assert sess.udf(("num", serial(*g))) == (0, exp)

    @pytest.mark.parametrize("g", CASES)
    def test_date_formatted_cell(self, sess, g):
        exp = jtext(*jr.gregorian_to_jalali(*g))
        assert sess.udf(("datecell", serial(*g))) == (0, exp)

    @pytest.mark.parametrize("g", CASES)
    def test_german_text(self, sess, g):
        exp = jtext(*jr.gregorian_to_jalali(*g))
        assert sess.udf(("str", "%02d.%02d.%04d" % (g[2], g[1], g[0]))) == (0, exp)

    def test_iso_text(self, sess):
        assert sess.udf(("str", "2026-12-07")) == (0, "1405/09/16")

    def test_time_part_is_ignored(self, sess):
        assert sess.udf(("num", serial(2026, 12, 7) + 0.9)) == (0, "1405/09/16")

    def test_known_example_from_requirements(self, sess):
        # 07.12.2026 == 16 Azar 1405
        assert sess.udf(("str", "07.12.2026"), '"D MMMM YYYY"') == (0, "16 آذر 1405")


class TestJalaliInput:
    @pytest.mark.parametrize("j", [(1405, 9, 16), (1405, 1, 1), (1403, 12, 30), (1399, 12, 30),
                                   (1405, 1, 31), (1405, 7, 30), (1405, 12, 29)])
    def test_roundtrip_ascii(self, sess, j):
        assert sess.udf(("str", jtext(*j))) == (0, jtext(*j))

    def test_dashes_accepted(self, sess):
        assert sess.udf(("str", "1405-09-16")) == (0, "1405/09/16")


class TestPersianAndEnglishDigits:
    def test_english_digits_gregorian(self, sess):
        assert sess.udf(("str", "07.12.2026")) == (0, "1405/09/16")

    def test_persian_digits_gregorian_input(self, sess):
        assert sess.udf(("str", persian("07.12.2026"))) == (0, "1405/09/16")

    def test_persian_digits_jalali_input(self, sess):
        assert sess.udf(("str", persian("1405/09/16"))) == (0, "1405/09/16")

    def test_arabic_indic_digits(self, sess):
        arabic = "".join(chr(0x660 + int(c)) if c.isdigit() else c for c in "07.12.2026")
        assert sess.udf(("str", arabic)) == (0, "1405/09/16")

    def test_persian_digit_output(self, sess):
        assert sess.udf(("num", serial(2026, 12, 7)), '""', "TRUE()") == (0, persian("1405/09/16"))

    def test_persian_digit_output_numeric_flag(self, sess):
        assert sess.udf(("num", serial(2026, 12, 7)), '""', "1") == (0, persian("1405/09/16"))

    def test_empty_string_as_format_with_digit_flag(self, sess):
        """Portable way to keep the default format: =JalaliText(A1;"";TRUE)."""
        assert sess.udf(("num", serial(2026, 12, 7)), '""', "TRUE()") == (0, persian("1405/09/16"))

    def test_skipped_format_slot_libreoffice_behaviour(self, sess):
        """=JalaliText(A1;;TRUE()) - KNOWN LibreOffice/Excel DIFFERENCE.

        LibreOffice passes a skipped slot to a Basic UDF as the number 0 (verified with a
        probe function: IsMissing=False, TypeName=Double), so the format is "not text" and
        the result is #VALUE!.  In Excel a skipped Variant slot arrives as Missing and the
        default format is used (this path is covered at VBA level by the check "missing
        format, digits flag" in modTestSheet, but not in a real Excel cell - see README).
        Users should write "" for the format to be portable.
        """
        assert is_value_error(sess.udf(("num", serial(2026, 12, 7)), "", "TRUE()"))

    def test_digit_flag_false(self, sess):
        assert sess.udf(("num", serial(2026, 12, 7)), '""', "FALSE()") == (0, "1405/09/16")

    def test_invisible_marks_around_text_are_ignored(self, sess):
        assert sess.udf(("str", "\u200f07.12.2026\u200e ")) == (0, "1405/09/16")
        assert sess.udf(("str", "\u00a007.12.2026")) == (0, "1405/09/16")


class TestFormats:
    def test_month_name_and_weekday(self, sess):
        # 2026-12-07 is a Monday = Doshanbe; Azar is month 9
        assert sess.udf(("num", serial(2026, 12, 7)), '"DDDD D MMMM YYYY"') == (
            0, "%s 16 %s 1405" % (PERSIAN_WEEKDAYS_SAT_FIRST[2], PERSIAN_MONTHS[8]))

    def test_all_month_names(self, sess):
        for jm in range(1, 13):
            g = jr.jalali_to_gregorian(1405, jm, 1)
            assert sess.udf(("num", serial(*g)), '"MMMM"') == (0, PERSIAN_MONTHS[jm - 1])

    def test_two_digit_year(self, sess):
        assert sess.udf(("num", serial(2026, 12, 7)), '"YY/M/D"') == (0, "05/9/16")

    def test_dot_format(self, sess):
        assert sess.udf(("num", serial(2026, 12, 7)), '"DD.MM.YYYY"') == (0, "16.09.1405")

    def test_empty_format_uses_default(self, sess):
        assert sess.udf(("num", serial(2026, 12, 7)), '""') == (0, "1405/09/16")

    def test_format_given_as_cell_reference(self, sess):
        sess.cell(2, 0).setString("YYYY.MM.DD")
        assert sess.udf(("num", serial(2026, 12, 7)), "C1") == (0, "1405.09.16")
        sess.cell(2, 0).clearContents(1 | 2 | 4 | 16)

    def test_non_text_format_is_error(self, sess):
        assert is_value_error(sess.udf(("num", serial(2026, 12, 7)), "5"))


class TestEmptyAndInvalid:
    def test_empty_cell(self, sess):
        assert sess.udf(("empty",)) == (0, "")

    def test_empty_string_cell(self, sess):
        assert sess.udf(("str", "")) == (0, "")

    def test_formula_returning_empty_string(self, sess):
        assert sess.udf(("formula", '=""')) == (0, "")

    def test_blank_text(self, sess):
        assert sess.udf(("str", "   ")) == (0, "")

    @pytest.mark.parametrize("bad", [
        "abc", "31.02.2026", "29.02.2025", "32.01.2026", "01.13.2026", "0.0.0", "1.2",
        "1404/12/30",      # 1404 is not a Jalali leap year
        "1405/13/01", "1405/07/31", "1405/00/10", "2026-13-01", "morgen", "07.12.", "--",
        "1405/09/16/03",
    ])
    def test_invalid_text_is_value_error(self, sess, bad):
        res = sess.udf(("str", bad))
        assert is_value_error(res), (bad, res)
        assert "#NAME" not in res[1]

    @pytest.mark.parametrize("bad", [0.0, -5.0, 0.5, 3000000000.0])
    def test_invalid_numbers(self, sess, bad):
        assert is_value_error(sess.udf(("num", bad))), bad

    def test_boolean_is_invalid(self, sess):
        assert is_value_error(sess.udf(("bool",)))

    def test_error_in_input_is_never_turned_into_a_date_or_empty(self, sess):
        """#N/A in the input must never produce a date or an empty result.

        KNOWN LibreOffice/Excel DIFFERENCE: LibreOffice hands the cell to the UDF as a
        Range whose .Value is the number 0 (verified with a probe function), so the UDF
        cannot see the error and answers #VALUE! (shown as text "Error 2015").  Excel
        returns CVErr(2042) from Range.Value, and JalaliText passes it through unchanged
        (checked at VBA level in modTestSheet: "#N/A passes through").  The Excel
        behaviour for this case therefore still needs the manual check in README.
        """
        res = sess.udf(("formula", "=NA()"))
        assert res[0] == ERR_NA or is_value_error(res), res
        assert res[1] not in ("",) and not res[1][:1].isdigit(), res

    def test_date_outside_supported_range(self, sess):
        # Gregorian year 9000 is beyond the Jalali table (max Gregorian 3798)
        assert is_value_error(sess.udf(("num", serial(9000, 1, 1))))

    def test_multi_cell_range_is_value_error(self, sess):
        sess.put(0, 0, ("num", serial(2026, 12, 7)))
        sess.put(0, 1, ("num", serial(2026, 12, 8)))
        sess.cell(1, 0).setFormula("=JalaliText(A1:A2)")
        sess.doc.calculateAll()
        # In Excel (implicit intersection / arrays) the exact outcome differs; here we only
        # require a defined result: an error value or one converted date - never #NAME?.
        assert sess.cell(1, 0).getError() != ERR_NAME
        sess.cell(0, 1).clearContents(1 | 2 | 4 | 16)


class TestAgainstReference:
    def test_sweep_every_5th_day_1950_2100(self, sess):
        start, end = datetime.date(1950, 1, 1), datetime.date(2100, 12, 31)
        days = []
        d = start
        while d <= end:
            days.append(d)
            d += datetime.timedelta(days=5)
        n = len(days)
        for i, d in enumerate(days):
            sess.cell(0, i).setValue(serial(d.year, d.month, d.day))
            sess.cell(1, i).setFormula("=JalaliText(A%d)" % (i + 1))
        sess.doc.calculateAll()
        bad = []
        for i, d in enumerate(days):
            exp = jtext(*jr.gregorian_to_jalali(d.year, d.month, d.day))
            c = sess.cell(1, i)
            if c.getError() != 0 or c.getString() != exp:
                bad.append((d.isoformat(), exp, c.getError(), c.getString()))
        assert not bad, "%d of %d mismatches, first: %s" % (len(bad), n, bad[:5])
        assert n > 10000

    def test_every_month_boundary_of_four_years(self, sess):
        """First and last day of every Jalali month in 1402..1405 (leap 1403 included)."""
        pairs = []
        for jy in (1402, 1403, 1404, 1405):
            for jm in range(1, 13):
                pairs.append((jy, jm, 1))
                pairs.append((jy, jm, jr.jalali_month_length(jy, jm)))
        for i, j in enumerate(pairs):
            g = jr.jalali_to_gregorian(*j)
            sess.cell(0, i).setValue(serial(*g))
            sess.cell(1, i).setFormula("=JalaliText(A%d)" % (i + 1))
        sess.doc.calculateAll()
        for i, j in enumerate(pairs):
            assert sess.cell(1, i).getString() == jtext(*j), j
        assert jr.jalali_month_length(1403, 12) == 30 and jr.jalali_month_length(1404, 12) == 29
        assert {jr.jalali_month_length(1405, m) for m in range(1, 13)} == {31, 30, 29}


# --------------------------------------------------------------------------
# Integration with modApplications
# --------------------------------------------------------------------------

@pytest.fixture(scope="module")
def app_sess():
    s = Session(["modCalendar", "modUtilities", "modStatus", "modValidation",
                 "modCalendarSheet", "modApplications", "modTestSheet"],
                extra_sheets=("Bewerbungen", "Listen"))
    try:
        yield s
    finally:
        s.close()


class TestApplicationsIntegration:
    def test_formula_text_uses_existing_function(self, app_sess):
        f = str(app_sess.call("modApplications", "JalaliFormulaR1C1"))
        assert f == '=IF(RC[-1]="","",JalaliText(RC[-1]))'

    def test_vba_level_checks(self, app_sess):
        result = str(app_sess.call("modTestSheet", "TestCalendarSheetReport"))
        assert result.startswith("PASS"), result

    def test_add_application_writes_working_formula(self, app_sess):
        result = str(app_sess.call("modTestSheet", "TestApplicationsSheetReport"))
        assert result.startswith("PASS"), result
        app_sess.doc.calculateAll()
        ws = app_sess.doc.Sheets.getByName("Bewerbungen")
        # APP_COL_APPDATE = 13 (M), APP_COL_APPDATE_J = 14 (N); rows 5 and 6 were written
        for row, (gdate, jexp) in ((4, ((2026, 12, 7), "1405/09/16")),
                                   (5, ((2026, 3, 21), "1405/01/01"))):
            m = ws.getCellByPosition(12, row)
            n = ws.getCellByPosition(13, row)
            assert m.getValue() == serial(*gdate), (row, m.getValue())
            assert n.getError() == 0, (row, n.getError(), n.getString())
            assert n.getString() == jexp, (row, n.getString())
            assert "JALALITEXT" in n.getFormula().upper()
        # row 7: no application date -> formula present, result empty (no #NAME?, no error)
        n = ws.getCellByPosition(13, 6)
        assert n.getError() == 0 and n.getString() == ""
        assert "JALALITEXT" in n.getFormula().upper()
