Attribute VB_Name = "modTestSheet"
Option Explicit
'===============================================================================
' Tests for modCalendarSheet (JalaliText) and its use in modApplications.
'
'   TestCalendarSheetReport      pure VBA-level checks, no worksheets needed
'                                (listed in TESTS/vba/CALLS.txt)
'   TestApplicationsSheetReport  writes three applications into the sheets
'                                "Bewerbungen" / "Listen"; the worksheet results
'                                are verified by TESTS/test_calendar_sheet_lo.py
'
' Manual use in Excel: import this module and run in the Immediate window:
'   ?modTestSheet.TestCalendarSheetReport()
'===============================================================================

Private m_Fails As String
Private m_Total As Long

Private Sub Check(ByVal ok As Boolean, ByVal description As String)
    m_Total = m_Total + 1
    If Not ok Then m_Fails = m_Fails & "  - " & description & vbLf
End Sub

Private Function Report() As String
    If Len(m_Fails) = 0 Then
        Report = "PASS: " & m_Total & " checks"
    Else
        Report = "FAIL: " & vbLf & m_Fails
    End If
End Function

' True if v is the worksheet error #VALUE!
Private Function IsValueError(ByVal v As Variant) As Boolean
    IsValueError = False
    If IsError(v) Then IsValueError = (CLng(v) = 2015)
End Function

Private Function IsErrorNumber(ByVal v As Variant, ByVal n As Long) As Boolean
    IsErrorNumber = False
    If IsError(v) Then IsErrorNumber = (CLng(v) = n)
End Function

Private Function JT(ByVal v As Variant) As Variant
    JT = modCalendarSheet.JalaliText(v)
End Function

Public Function TestCalendarSheetReport() As String
    Dim res As String
    Dim v As Variant
    Dim persianSample As String
    Dim arr2(1 To 1, 1 To 1) As Variant
    Dim arr3(1 To 2, 1 To 1) As Variant
    m_Fails = "": m_Total = 0

    ' --- valid dates --------------------------------------------------------------
    Check JT(DateSerial(2026, 12, 7)) = "1405/09/16", "Date value"
    Check JT(CDbl(46363)) = "1405/09/16", "serial number (Double)"
    Check JT(CLng(46363)) = "1405/09/16", "serial number (Long)"
    Check JT(46363.75) = "1405/09/16", "serial with time"
    Check JT("07.12.2026") = "1405/09/16", "German text"
    Check JT("7.12.26") = "1405/09/16", "German text short"
    Check JT("2026-12-07") = "1405/09/16", "ISO text"
    Check JT("  07.12.2026  ") = "1405/09/16", "German text with blanks"
    Check JT("1405/09/16") = "1405/09/16", "Jalali text stays itself"
    Check JT(DateSerial(2026, 3, 21)) = "1405/01/01", "Nowruz 1405"
    Check JT(DateSerial(2026, 3, 20)) = "1404/12/29", "last day of 1404 (29 days)"
    Check JT(DateSerial(2025, 3, 20)) = "1403/12/30", "leap day 1403/12/30"
    Check JT(DateSerial(2024, 2, 29)) = "1402/12/10", "Gregorian leap day"
    Check JT(DateSerial(2026, 4, 20)) = "1405/01/31", "31-day month, day 31"
    Check JT(DateSerial(2026, 10, 22)) = "1405/07/30", "30-day month, day 30"
    Check JT(DateSerial(2027, 3, 20)) = "1405/12/29", "last day of 1405"

    ' --- digits --------------------------------------------------------------------------
    persianSample = modCalendar.PersianDigits("07.12.2026")
    Check JT(persianSample) = "1405/09/16", "Persian digits (German date)"
    Check JT(modCalendar.PersianDigits("1405/09/16")) = "1405/09/16", "Persian digits (Jalali date)"
    Check modCalendarSheet.JalaliText(DateSerial(2026, 12, 7), "", True) = _
          modCalendar.PersianDigits("1405/09/16"), "Persian digit output"
    Check modCalendarSheet.JalaliText(DateSerial(2026, 12, 7), "", False) = "1405/09/16", "ASCII digit output"
    Check modCalendarSheet.JalaliText(DateSerial(2026, 12, 7), "DD.MM.YYYY") = "16.09.1405", "custom format"
    Check modCalendarSheet.JalaliText(DateSerial(2026, 12, 7), Empty) = "1405/09/16", "format Empty = default"
    Check modCalendarSheet.JalaliText(DateSerial(2026, 12, 7), , True) = _
          modCalendar.PersianDigits("1405/09/16"), "missing format, digits flag"
    Check modCalendarSheet.JalaliText(DateSerial(2026, 12, 7), "D MMMM YYYY") = _
          "16 " & modCalendar.GetPersianMonthName(9) & " 1405", "month name"

    ' --- empty ----------------------------------------------------------------------------------
    Check VarType(JT(Empty)) = vbString And JT(Empty) = "", "Empty -> empty text"
    Check VarType(JT(Null)) = vbString And JT(Null) = "", "Null -> empty text"
    Check VarType(JT("")) = vbString And JT("") = "", "empty text -> empty text"
    Check VarType(JT("   ")) = vbString And JT("   ") = "", "blank text -> empty text"
    Check JT(ChrW(160)) = "", "no-break space only"

    ' --- invalid -----------------------------------------------------------------------------------------
    Check IsValueError(JT("abc")), "text"
    Check IsValueError(JT("31.02.2026")), "31 February"
    Check IsValueError(JT("29.02.2025")), "29 February, no leap year"
    Check IsValueError(JT("1404/12/30")), "Jalali 30 Esfand in a common year"
    Check IsValueError(JT("1405/13/01")), "Jalali month 13"
    Check IsValueError(JT("1405/07/31")), "Jalali day 31 in a 30-day month"
    Check IsValueError(JT(0)), "zero"
    Check IsValueError(JT(-3)), "negative"
    Check IsValueError(JT(True)), "Boolean"
    Check IsValueError(JT(DateSerial(9000, 1, 1))), "outside Jalali range"
    Check IsValueError(modCalendarSheet.JalaliText(DateSerial(2026, 12, 7), 5)), "format is not text"
    Check IsValueError(modCalendarSheet.JalaliText(DateSerial(2026, 12, 7), "", "x")), "flag is not Boolean"
    Check IsValueError(JT(Array(1, 2))), "1-D array with two elements"
    arr3(1, 1) = 46363: arr3(2, 1) = 46364
    Check IsValueError(JT(arr3)), "2-D array with two elements"
    arr2(1, 1) = 46363
    Check JT(arr2) = "1405/09/16", "1x1 array behaves like its element"
    Check JT(Array(46363)) = "1405/09/16", "1-element array behaves like its element"

    ' --- error values are passed through --------------------------------------------------------------
    Check IsErrorNumber(JT(CVErr(2042)), 2042), "#N/A passes through"
    Check IsErrorNumber(JT(CVErr(2007)), 2007), "#DIV/0! passes through"

    ' --- TryJalaliText (no worksheet conventions) --------------------------------------------------
    Check modCalendarSheet.TryJalaliText(DateSerial(2026, 12, 7), "YYYY/MM/DD", False, res) And res = "1405/09/16", "Try ok"
    Check modCalendarSheet.TryJalaliText(Empty, "YYYY/MM/DD", False, res) And res = "", "Try empty"
    Check Not modCalendarSheet.TryJalaliText("abc", "YYYY/MM/DD", False, res) And res = "", "Try invalid"
    Check Not modCalendarSheet.TryJalaliText(CVErr(2042), "YYYY/MM/DD", False, res), "Try error value"
    Check modCalendarSheet.TryJalaliText(DateSerial(2026, 12, 7), "", False, res) And res = "1405/09/16", "Try empty format"

    ' --- consistency with the other modules -----------------------------------------------------------
    Check JT(DateSerial(2026, 12, 7)) = modCalendar.FormatJalaliFromDate(DateSerial(2026, 12, 7)), "same as modCalendar"
    Check modUtilities.FormatDualDate(DateSerial(2026, 12, 7)) = "07.12.2026 (" & JT(DateSerial(2026, 12, 7)) & ")", "same as FormatDualDate"

    ' --- the formula written by modApplications -----------------------------------------------------
    Check modApplications.JalaliFormulaR1C1() = "=IF(RC[-1]="""","""",JalaliText(RC[-1]))", "formula text"

    TestCalendarSheetReport = Report()
End Function

' Adds three applications through the real code path.  Expects the sheets
' "Bewerbungen" and "Listen" to exist (created by the Python test).
Public Function TestApplicationsSheetReport() As String
    Dim rec As Variant
    Dim newId As String, msg As String
    m_Fails = "": m_Total = 0

    Check modUtilities.SheetExists("Bewerbungen"), "sheet Bewerbungen exists"
    Check modUtilities.SheetExists("Listen"), "sheet Listen exists"

    rec = modApplications.NewRecord()
    rec(modApplications.APP_COL_COMPANY) = "Siemens AG"
    rec(modApplications.APP_COL_PROFESSION) = "Mechatroniker"
    rec(modApplications.APP_COL_APPDATE) = DateSerial(2026, 12, 7)
    Check modApplications.AddApplication(rec, newId, msg), "add #1: " & msg
    Check newId = "B-0001", "id #1 " & newId

    rec = modApplications.NewRecord()
    rec(modApplications.APP_COL_COMPANY) = "Bosch GmbH"
    rec(modApplications.APP_COL_PROFESSION) = "Industriemechaniker"
    rec(modApplications.APP_COL_APPDATE) = "1405/01/01"        ' Jalali text input
    Check modApplications.AddApplication(rec, newId, msg), "add #2: " & msg
    Check newId = "B-0002", "id #2 " & newId

    rec = modApplications.NewRecord()
    rec(modApplications.APP_COL_COMPANY) = "BMW AG"
    rec(modApplications.APP_COL_PROFESSION) = "Fachinformatiker"
    Check modApplications.AddApplication(rec, newId, msg), "add #3 (draft, no date): " & msg

    TestApplicationsSheetReport = Report()
End Function
