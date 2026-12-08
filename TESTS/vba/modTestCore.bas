Attribute VB_Name = "modTestCore"
Option Explicit
'===============================================================================
' Tests for the worksheet-independent parts of modUtilities, modValidation.
' Run through TESTS/lo_vba_runner.py (LibreOffice) or manually in Excel by
' importing this module and calling TestCoreReport in the Immediate window.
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

Private Function NumOk(ByVal text As String, ByVal expected As Double) As Boolean
    Dim x As Double
    NumOk = modValidation.ParseGermanNumber(text, x)
    If NumOk Then NumOk = (Abs(x - expected) < 0.000001)
End Function

Public Function TestCoreReport() As String
    Dim d As Date, wasJ As Boolean
    Dim x As Double
    Dim arr As Variant
    m_Fails = "": m_Total = 0

    ' --- IDs ---------------------------------------------------------------------
    Check modUtilities.FormatId("B", 7) = "B-0007", "FormatId 7"
    Check modUtilities.FormatId("B", 12345) = "B-12345", "FormatId 5 digits"
    Check modUtilities.ParseIdNumber("B-0042", "B") = 42, "ParseIdNumber"
    Check modUtilities.ParseIdNumber("b-0042", "B") = 42, "ParseIdNumber case"
    Check modUtilities.ParseIdNumber("D-0042", "B") = -1, "ParseIdNumber other prefix"
    Check modUtilities.ParseIdNumber("B-", "B") = -1, "ParseIdNumber empty number"
    Check modUtilities.ParseIdNumber("B-12x", "B") = -1, "ParseIdNumber garbage"
    Check modUtilities.ParseIdNumber("B-1234567890", "B") = -1, "ParseIdNumber overlong"
    arr = Array("B-0001", "B-0010", "x", "", "B-0003", "D-0099")
    Check modUtilities.MaxIdNumber("B", arr) = 10, "MaxIdNumber"
    Check modUtilities.NextId("B", arr) = "B-0011", "NextId"
    Check modUtilities.NextId("B", Empty) = "B-0001", "NextId empty"
    Check modUtilities.NextId("B", "B-0005") = "B-0006", "NextId scalar"

    ' --- text helpers -----------------------------------------------------------
    Check modUtilities.CellText(Null) = "", "CellText Null"
    Check modUtilities.CellText(Empty) = "", "CellText Empty"
    Check modUtilities.CellText("  abc ") = "abc", "CellText trim"
    Check modUtilities.CellText(42) = "42", "CellText number"
    Check modUtilities.SafeText("=1+1") = "'=1+1", "SafeText formula"
    Check modUtilities.SafeText("@x") = "'@x", "SafeText at"
    Check modUtilities.SafeText(" Normal ") = "Normal", "SafeText plain"
    Check modUtilities.NormalizeKey("  Siemens   AG ") = "siemens ag", "NormalizeKey"
    Check modUtilities.ColLetter(1) = "A", "ColLetter 1"
    Check modUtilities.ColLetter(26) = "Z", "ColLetter 26"
    Check modUtilities.ColLetter(27) = "AA", "ColLetter 27"
    Check modUtilities.ColLetter(702) = "ZZ", "ColLetter 702"
    Check modUtilities.ColLetter(703) = "AAA", "ColLetter 703"
    Check modUtilities.SheetRef("Follow-ups") = "'Follow-ups'!", "SheetRef"
    arr = Array("Zusage", "Absage")
    Check modUtilities.InList("absage", arr), "InList case-insensitive"
    Check Not modUtilities.InList("", arr), "InList empty"
    Check Not modUtilities.InList("x", arr), "InList missing"
    Check Not modUtilities.InList("x", "notarray"), "InList non-array"

    ' --- German dates ---------------------------------------------------------------
    Check modUtilities.ParseGermanDate("07.12.2026", d) And d = DateSerial(2026, 12, 7), "ParseGermanDate full"
    Check modUtilities.ParseGermanDate("7.1.26", d) And d = DateSerial(2026, 1, 7), "ParseGermanDate short"
    Check modUtilities.ParseGermanDate("2026-12-07", d) And d = DateSerial(2026, 12, 7), "ParseGermanDate ISO"
    Check modUtilities.ParseGermanDate("29.02.2024", d) And d = DateSerial(2024, 2, 29), "ParseGermanDate leap"
    Check Not modUtilities.ParseGermanDate("29.02.2025", d), "ParseGermanDate not leap"
    Check Not modUtilities.ParseGermanDate("31.04.2026", d), "ParseGermanDate April 31"
    Check Not modUtilities.ParseGermanDate("32.01.2026", d), "ParseGermanDate day 32"
    Check Not modUtilities.ParseGermanDate("01.13.2026", d), "ParseGermanDate month 13"
    Check Not modUtilities.ParseGermanDate("1.2", d), "ParseGermanDate two parts"
    Check Not modUtilities.ParseGermanDate("abc", d), "ParseGermanDate text"
    Check Not modUtilities.ParseGermanDate("", d), "ParseGermanDate empty"
    Check Not modUtilities.ParseGermanDate("01.01.1800", d), "ParseGermanDate year range"
    Check modUtilities.ParseGermanDate(modCalendar.PersianDigits("07.12.2026"), d) And d = DateSerial(2026, 12, 7), "ParseGermanDate Persian digits"
    Check modUtilities.ToDate(DateSerial(2026, 12, 7) + 0.75, d) And d = DateSerial(2026, 12, 7), "ToDate drops time"
    Check modUtilities.ToDate(46363#, d) And d = DateSerial(2026, 12, 7), "ToDate serial"
    Check modUtilities.ToDate("08.12.2026", d) And d = DateSerial(2026, 12, 8), "ToDate text"
    Check Not modUtilities.ToDate(Empty, d), "ToDate Empty"
    Check Not modUtilities.ToDate(Null, d), "ToDate Null"
    Check Not modUtilities.ToDate(0, d), "ToDate zero"
    Check Not modUtilities.ToDate(True, d), "ToDate boolean"
    Check modUtilities.FormatGermanDate(DateSerial(2026, 12, 7)) = "07.12.2026", "FormatGermanDate"
    Check modUtilities.FormatDualDate(DateSerial(2026, 12, 7)) = "07.12.2026 (1405/09/16)", "FormatDualDate"
    Check modUtilities.FormatTimestamp(DateSerial(2026, 12, 7) + TimeSerial(14, 5, 0)) = "2026-12-07 14:05", "FormatTimestamp"

    ' --- E-mail -----------------------------------------------------------------------
    Check modValidation.IsValidEmail("max.mustermann@firma.de"), "email ok"
    Check modValidation.IsValidEmail("bewerbung+2026@mail.example.com"), "email plus"
    Check Not modValidation.IsValidEmail("max@firma"), "email no tld"
    Check Not modValidation.IsValidEmail("max@@firma.de"), "email double at"
    Check Not modValidation.IsValidEmail("@firma.de"), "email no local"
    Check Not modValidation.IsValidEmail("max firma@firma.de"), "email space"
    Check Not modValidation.IsValidEmail("max..m@firma.de"), "email double dot"
    Check Not modValidation.IsValidEmail(".max@firma.de"), "email leading dot"
    Check Not modValidation.IsValidEmail("max@-firma.de"), "email host hyphen"
    Check Not modValidation.IsValidEmail("max@firma.d"), "email short tld"
    Check Not modValidation.IsValidEmail("m" & ChrW(252) & "ller@firma.de"), "email non-ascii"
    Check Not modValidation.IsValidEmail(""), "email empty"

    ' --- URL -------------------------------------------------------------------------------
    Check modValidation.IsValidUrl("https://www.firma.de/karriere/ausbildung?id=5#top"), "url ok"
    Check modValidation.IsValidUrl("http://firma.de:8080/x"), "url port"
    Check Not modValidation.IsValidUrl("www.firma.de"), "url no scheme"
    Check Not modValidation.IsValidUrl("ftp://firma.de/x"), "url ftp"
    Check Not modValidation.IsValidUrl("https://firma"), "url no tld"
    Check Not modValidation.IsValidUrl("https://fi rma.de"), "url space"
    Check Not modValidation.IsValidUrl("https://user@firma.de"), "url userinfo"
    Check Not modValidation.IsValidUrl("https://firma.de:abc/"), "url bad port"
    Check Not modValidation.IsValidUrl(""), "url empty"

    ' --- phone -------------------------------------------------------------------------------
    Check modValidation.IsValidPhone("+49 (0) 30 1234567"), "phone intl"
    Check modValidation.IsValidPhone("030/1234567"), "phone slash"
    Check Not modValidation.IsValidPhone("12"), "phone short"
    Check Not modValidation.IsValidPhone("abc12345"), "phone letters"
    Check Not modValidation.IsValidPhone("12+345678"), "phone plus inside"

    ' --- numbers (German notation) -----------------------------------------------------------
    Check NumOk("850", 850), "num int"
    Check NumOk("850,50", 850.5), "num comma"
    Check NumOk("1.234,56", 1234.56), "num thousands+comma"
    Check NumOk("1.500", 1500), "num dot thousands"
    Check NumOk("12.5", 12.5), "num dot decimal"
    Check NumOk("1.234.567", 1234567), "num two thousands"
    Check NumOk("850 EUR", 850), "num EUR"
    Check NumOk("850 " & ChrW(8364), 850), "num euro sign"
    Check NumOk("-5,5", -5.5), "num negative"
    Check NumOk("0.500", 0.5), "num 0.500 is decimal"
    Check Not modValidation.ParseGermanNumber("1,2,3", x), "num two commas"
    Check Not modValidation.ParseGermanNumber("12.34.5", x), "num bad groups"
    Check Not modValidation.ParseGermanNumber("1.2345,6", x), "num bad group size"
    Check Not modValidation.ParseGermanNumber("abc", x), "num text"
    Check Not modValidation.ParseGermanNumber("", x), "num empty"
    Check Not modValidation.ParseGermanNumber("12a", x), "num trailing letter"
    Check modValidation.ParseGermanNumber(1234.5, x) And x = 1234.5, "num numeric input"
    Check modValidation.IsValidAmount("900", 0, 100000), "amount ok"
    Check Not modValidation.IsValidAmount("-1", 0, 100000), "amount negative"
    Check Not modValidation.IsValidAmount("100001", 0, 100000), "amount too high"
    Check Not modValidation.IsValidAmount("viel", 0, 100000), "amount text"

    ' --- flexible dates (Gregorian and Jalali) ----------------------------------------------
    Check modValidation.ParseDateFlexible("07.12.2026", d, wasJ) And d = DateSerial(2026, 12, 7) And Not wasJ, "flex gregorian"
    Check modValidation.ParseDateFlexible("1405/09/16", d, wasJ) And d = DateSerial(2026, 12, 7) And wasJ, "flex jalali"
    Check modValidation.ParseDateFlexible(modCalendar.PersianDigits("1405/09/16"), d, wasJ) And wasJ, "flex jalali Persian digits"
    Check modValidation.ParseDateFlexible("1403-12-30", d, wasJ) And d = DateSerial(2025, 3, 20), "flex jalali leap day"
    Check Not modValidation.ParseDateFlexible("1404/12/30", d, wasJ), "flex jalali invalid leap day"
    Check Not modValidation.ParseDateFlexible("1405/13/01", d, wasJ), "flex jalali month 13"
    Check modValidation.ParseDateFlexible("2026-12-07", d, wasJ) And Not wasJ, "flex ISO is Gregorian"
    Check modValidation.ParseDateFlexible(DateSerial(2026, 12, 7), d, wasJ) And Not wasJ, "flex Date value"
    Check Not modValidation.ParseDateFlexible("", d, wasJ), "flex empty"
    Check Not modValidation.ParseDateFlexible("morgen", d, wasJ), "flex text"
    Check modValidation.IsValidJalaliText("1405/09/16"), "IsValidJalaliText"
    Check Not modValidation.IsValidJalaliText("1404/12/30"), "IsValidJalaliText invalid"
    Check modValidation.IsValidGregorianValue("07.12.2026"), "IsValidGregorianValue"
    Check Not modValidation.IsValidGregorianValue("31.02.2026"), "IsValidGregorianValue invalid"

    ' --- dropdowns, required, duplicates ---------------------------------------------------------
    arr = Array("Hoch", "Mittel", "Niedrig")
    Check modValidation.IsValidDropdownValue("mittel", arr), "dropdown case"
    Check modValidation.IsValidDropdownValue("", arr, True), "dropdown empty allowed"
    Check Not modValidation.IsValidDropdownValue("", arr, False), "dropdown empty denied"
    Check Not modValidation.IsValidDropdownValue("Extrem", arr), "dropdown unknown"
    Check modValidation.CanonicalListValue("HOCH", arr) = "Hoch", "canonical value"
    Check modValidation.CanonicalListValue("x", arr) = "", "canonical unknown"
    Check modValidation.IsRequiredFilled("x") And Not modValidation.IsRequiredFilled("  "), "required"
    Check modValidation.DuplicateKey(" Siemens  AG", "Mechatroniker", "M" & ChrW(252) & "nchen") = _
          modValidation.DuplicateKey("siemens ag", "MECHATRONIKER", "m" & ChrW(252) & "nchen"), "duplicate key normalised"
    Check modValidation.DuplicateKey("a", "b", "c") <> modValidation.DuplicateKey("a", "b", "d"), "duplicate key differs"

    TestCoreReport = Report()
End Function
