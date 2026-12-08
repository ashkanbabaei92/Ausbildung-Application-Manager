Attribute VB_Name = "modCalendar"
Option Explicit
'===============================================================================
' modCalendar - Persian (Jalali / Shamsi) and Gregorian calendar library
'
' Algorithm : Borkowski / jalaali-js "breaks" algorithm (valid Jalali years
'             -61 .. 3177).  This is a line-by-line port of
'             TESTS/jalali_reference.py, which was verified against the
'             jdatetime package for every day from 1925 to 2100.
' Design    : Pure functions only.  No worksheet access, no globals, no
'             dependency on any other module.  All Julian-day arithmetic is
'             done with Long integers, independent of the Excel date system.
' Notes     : VBA's integer division operator (\) truncates toward zero and
'             Mod takes the sign of the dividend; both match the reference
'             implementation exactly.  Do NOT replace them with Int() / Fix()
'             based formulas without re-running the tests.
' Weekday   : Persian week starts on Saturday (index 0 = Saturday).
' Formats   : Format strings understand runs of Y, M and D (case-insensitive):
'               YYYY / YY   year            M / MM    month number
'               MMMM        month name      D / DD    day of month
'               DDDD        weekday name
'             All other characters are copied unchanged.
'===============================================================================

Public Const CAL_MIN_JALALI_YEAR As Long = -61
Public Const CAL_MAX_JALALI_YEAR As Long = 3177
Public Const CAL_MIN_GREGORIAN_YEAR As Long = 622
Public Const CAL_MAX_GREGORIAN_YEAR As Long = 3798

'-------------------------------------------------------------------------------
' Internal helpers
'-------------------------------------------------------------------------------

' Table of "break" years of the 33-year rule (jalaali-js 1.2.7).
Private Function JalaliBreaks() As Variant
    Static arr As Variant
    Static ready As Boolean
    If Not ready Then
        arr = Array(-61, 9, 38, 199, 426, 686, 756, 818, 1111, 1181, 1210, _
                    1635, 2060, 2097, 2192, 2262, 2324, 2394, 2456, 3178)
        ready = True
    End If
    JalaliBreaks = arr
End Function

' Jalali year characteristics.
'   leapYears : years since the last leap year (0 = jy itself is leap)
'   gYear     : Gregorian year in which Farvardin 1 of jy falls
'   marchDay  : day of March of Farvardin 1
' Returns False if jy is outside the supported range.
Private Function JalCal(ByVal jy As Long, ByRef leapYears As Long, _
                        ByRef gYear As Long, ByRef marchDay As Long) As Boolean
    Dim brk As Variant
    Dim bl As Long, i As Long
    Dim jp As Long, jm As Long, jump As Long, n As Long
    Dim leapJ As Long, leapG As Long

    JalCal = False
    brk = JalaliBreaks()
    bl = UBound(brk) - LBound(brk) + 1
    jp = CLng(brk(0))
    If jy < jp Or jy >= CLng(brk(bl - 1)) Then Exit Function

    gYear = jy + 621
    leapJ = -14
    jump = 0
    For i = 1 To bl - 1
        jm = CLng(brk(i))
        jump = jm - jp
        If jy < jm Then Exit For
        leapJ = leapJ + (jump \ 33) * 8 + ((jump Mod 33) \ 4)
        jp = jm
    Next i
    n = jy - jp

    ' Leap years from AD 621 to the beginning of jy (Persian calendar)
    leapJ = leapJ + (n \ 33) * 8 + (((n Mod 33) + 3) \ 4)
    If (jump Mod 33) = 4 And jump - n = 4 Then leapJ = leapJ + 1

    ' Same count in the Gregorian calendar
    leapG = (gYear \ 4) - (((gYear \ 100) + 1) * 3 \ 4) - 150

    marchDay = 20 + leapJ - leapG

    ' Years since the last leap year
    If jump - n < 6 Then n = n - jump + ((jump + 4) \ 33) * 33
    leapYears = ((n + 1) Mod 33 - 1) Mod 4
    If leapYears = -1 Then leapYears = 4
    JalCal = True
End Function

' Julian Day Number of a Gregorian date (no validation).
Private Function GregorianToJdn(ByVal gy As Long, ByVal gm As Long, _
                                ByVal gd As Long) As Long
    Dim d As Long
    d = ((gy + ((gm - 8) \ 6) + 100100) * 1461) \ 4 _
        + (153 * ((gm + 9) Mod 12) + 2) \ 5 + gd - 34840408
    d = d - (((gy + 100100 + ((gm - 8) \ 6)) \ 100) * 3) \ 4 + 752
    GregorianToJdn = d
End Function

' Gregorian date of a Julian Day Number.
Private Sub JdnToGregorian(ByVal jdn As Long, ByRef gy As Long, _
                           ByRef gm As Long, ByRef gd As Long)
    Dim j As Long, i As Long
    j = 4 * jdn + 139361631
    j = j + (((4 * jdn + 183187720) \ 146097) * 3 \ 4) * 4 - 3908
    i = ((j Mod 1461) \ 4) * 5 + 308
    gd = ((i Mod 153) \ 5) + 1
    gm = ((i \ 153) Mod 12) + 1
    gy = (j \ 1461) - 100100 + ((8 - gm) \ 6)
End Sub

' Julian Day Number of a (valid) Jalali date.
Private Function JalaliToJdn(ByVal jy As Long, ByVal jm As Long, _
                             ByVal jd As Long) As Long
    Dim leapYears As Long, gYear As Long, marchDay As Long
    Call JalCal(jy, leapYears, gYear, marchDay)
    JalaliToJdn = GregorianToJdn(gYear, 3, marchDay) + (jm - 1) * 31 _
                  - (jm \ 7) * (jm - 7) + jd - 1
End Function

' Jalali date of a Julian Day Number.  False if outside the supported range.
Private Function JdnToJalali(ByVal jdn As Long, ByRef jy As Long, _
                             ByRef jm As Long, ByRef jd As Long) As Boolean
    Dim gy As Long, gm As Long, gd As Long
    Dim leapYears As Long, gYear As Long, marchDay As Long
    Dim jdn1f As Long, k As Long

    JdnToJalali = False
    Call JdnToGregorian(jdn, gy, gm, gd)
    jy = gy - 621
    If Not JalCal(jy, leapYears, gYear, marchDay) Then Exit Function
    jdn1f = GregorianToJdn(gy, 3, marchDay)
    k = jdn - jdn1f
    If k >= 0 Then
        If k <= 185 Then
            jm = 1 + (k \ 31)
            jd = (k Mod 31) + 1
            JdnToJalali = True
            Exit Function
        End If
        k = k - 186
    Else
        jy = jy - 1
        k = k + 179
        If leapYears = 1 Then k = k + 1
        If jy < CAL_MIN_JALALI_YEAR Then Exit Function
    End If
    jm = 7 + (k \ 30)
    jd = (k Mod 30) + 1
    JdnToJalali = True
End Function

' Left-pad a number with zeros (locale independent).
Private Function PadNumber(ByVal value As Long, ByVal width As Long) As String
    Dim s As String
    s = Trim$(Str$(Abs(value)))
    Do While Len(s) < width
        s = "0" & s
    Loop
    If value < 0 Then s = "-" & s
    PadNumber = s
End Function

' Shared format engine (see header for the supported tokens).
Private Function ApplyDateFormat(ByVal fmt As String, ByVal y As Long, _
                                 ByVal m As Long, ByVal d As Long, _
                                 ByVal monthName As String, _
                                 ByVal weekdayName As String) As String
    Dim i As Long, n As Long, runLen As Long
    Dim ch As String, up As String
    Dim res As String

    n = Len(fmt)
    i = 1
    Do While i <= n
        ch = Mid$(fmt, i, 1)
        up = UCase$(ch)
        If up = "Y" Or up = "M" Or up = "D" Then
            runLen = 1
            Do While i + runLen <= n
                If UCase$(Mid$(fmt, i + runLen, 1)) <> up Then Exit Do
                runLen = runLen + 1
            Loop
            Select Case up
                Case "Y"
                    If runLen >= 3 Then
                        res = res & PadNumber(y, 4)
                    Else
                        res = res & PadNumber(Abs(y) Mod 100, 2)
                    End If
                Case "M"
                    If runLen = 1 Then
                        res = res & Trim$(Str$(m))
                    ElseIf runLen = 2 Then
                        res = res & PadNumber(m, 2)
                    Else
                        res = res & monthName
                    End If
                Case "D"
                    If runLen = 1 Then
                        res = res & Trim$(Str$(d))
                    ElseIf runLen = 2 Then
                        res = res & PadNumber(d, 2)
                    Else
                        res = res & weekdayName
                    End If
            End Select
            i = i + runLen
        Else
            res = res & ch
            i = i + 1
        End If
    Loop
    ApplyDateFormat = res
End Function

'-------------------------------------------------------------------------------
' Gregorian helpers
'-------------------------------------------------------------------------------

Public Function IsGregorianLeapYear(ByVal gy As Long) As Boolean
    IsGregorianLeapYear = ((gy Mod 4 = 0) And (gy Mod 100 <> 0)) Or (gy Mod 400 = 0)
End Function

' Number of days of a Gregorian month; 0 if the month is invalid.
Public Function GregorianMonthLength(ByVal gy As Long, ByVal gm As Long) As Long
    Select Case gm
        Case 1, 3, 5, 7, 8, 10, 12: GregorianMonthLength = 31
        Case 4, 6, 9, 11: GregorianMonthLength = 30
        Case 2
            If IsGregorianLeapYear(gy) Then
                GregorianMonthLength = 29
            Else
                GregorianMonthLength = 28
            End If
        Case Else: GregorianMonthLength = 0
    End Select
End Function

' True if the Gregorian date exists and lies in the supported range.
Public Function IsValidGregorianDate(ByVal gy As Long, ByVal gm As Long, _
                                     ByVal gd As Long) As Boolean
    IsValidGregorianDate = False
    If gy < CAL_MIN_GREGORIAN_YEAR Or gy > CAL_MAX_GREGORIAN_YEAR Then Exit Function
    If gm < 1 Or gm > 12 Then Exit Function
    If gd < 1 Or gd > GregorianMonthLength(gy, gm) Then Exit Function
    IsValidGregorianDate = True
End Function

'-------------------------------------------------------------------------------
' Jalali core functions
'-------------------------------------------------------------------------------

' True if jy is a Persian leap year (366 days).  False for unsupported years.
Public Function IsJalaliLeapYear(ByVal jy As Long) As Boolean
    Dim leapYears As Long, gYear As Long, marchDay As Long
    If JalCal(jy, leapYears, gYear, marchDay) Then
        IsJalaliLeapYear = (leapYears = 0)
    Else
        IsJalaliLeapYear = False
    End If
End Function

' Number of days of a Jalali month; 0 if year or month is invalid.
Public Function JalaliMonthLength(ByVal jy As Long, ByVal jm As Long) As Long
    JalaliMonthLength = 0
    If jy < CAL_MIN_JALALI_YEAR Or jy > CAL_MAX_JALALI_YEAR Then Exit Function
    If jm < 1 Or jm > 12 Then Exit Function
    If jm <= 6 Then
        JalaliMonthLength = 31
    ElseIf jm <= 11 Then
        JalaliMonthLength = 30
    ElseIf IsJalaliLeapYear(jy) Then
        JalaliMonthLength = 30
    Else
        JalaliMonthLength = 29
    End If
End Function

' True if the Jalali date exists (leap-year aware).
Public Function IsValidJalaliDate(ByVal jy As Long, ByVal jm As Long, _
                                  ByVal jd As Long) As Boolean
    IsValidJalaliDate = False
    If jy < CAL_MIN_JALALI_YEAR Or jy > CAL_MAX_JALALI_YEAR Then Exit Function
    If jm < 1 Or jm > 12 Then Exit Function
    If jd < 1 Or jd > JalaliMonthLength(jy, jm) Then Exit Function
    IsValidJalaliDate = True
End Function

' Gregorian -> Jalali.  Returns False (outputs set to 0) for invalid input.
Public Function GregorianToJalali(ByVal gy As Long, ByVal gm As Long, _
                                  ByVal gd As Long, ByRef jy As Long, _
                                  ByRef jm As Long, ByRef jd As Long) As Boolean
    GregorianToJalali = False
    jy = 0: jm = 0: jd = 0
    If Not IsValidGregorianDate(gy, gm, gd) Then Exit Function
    If Not JdnToJalali(GregorianToJdn(gy, gm, gd), jy, jm, jd) Then
        jy = 0: jm = 0: jd = 0
        Exit Function
    End If
    GregorianToJalali = True
End Function

' Jalali -> Gregorian.  Returns False (outputs set to 0) for invalid input.
Public Function JalaliToGregorian(ByVal jy As Long, ByVal jm As Long, _
                                  ByVal jd As Long, ByRef gy As Long, _
                                  ByRef gm As Long, ByRef gd As Long) As Boolean
    JalaliToGregorian = False
    gy = 0: gm = 0: gd = 0
    If Not IsValidJalaliDate(jy, jm, jd) Then Exit Function
    Call JdnToGregorian(JalaliToJdn(jy, jm, jd), gy, gm, gd)
    JalaliToGregorian = True
End Function

'-------------------------------------------------------------------------------
' Date-typed convenience wrappers (Excel serial dates)
'-------------------------------------------------------------------------------

' Jalali parts of a Date value.  False if outside the supported range.
Public Function DateToJalali(ByVal d As Date, ByRef jy As Long, _
                             ByRef jm As Long, ByRef jd As Long) As Boolean
    DateToJalali = GregorianToJalali(Year(d), Month(d), Day(d), jy, jm, jd)
End Function

' Date value of a Jalali date.  False (result = 0) if the Jalali date is invalid.
Public Function TryJalaliToDate(ByVal jy As Long, ByVal jm As Long, _
                                ByVal jd As Long, ByRef result As Date) As Boolean
    Dim gy As Long, gm As Long, gd As Long
    TryJalaliToDate = False
    result = 0
    If Not JalaliToGregorian(jy, jm, jd, gy, gm, gd) Then Exit Function
    If gy < 100 Or gy > 9999 Then Exit Function
    result = DateSerial(gy, gm, gd)
    TryJalaliToDate = True
End Function

' Date value of a Jalali date; raises error 5 if the date is invalid.
Public Function JalaliToDate(ByVal jy As Long, ByVal jm As Long, _
                             ByVal jd As Long) As Date
    Dim res As Date
    If Not TryJalaliToDate(jy, jm, jd, res) Then
        Err.Raise 5, "modCalendar.JalaliToDate", "Ungueltiges persisches Datum"
    End If
    JalaliToDate = res
End Function

' Date of Nowruz (Farvardin 1) of a Jalali year; raises error 5 if unsupported.
Public Function JalaliNewYearDate(ByVal jy As Long) As Date
    JalaliNewYearDate = JalaliToDate(jy, 1, 1)
End Function

'-------------------------------------------------------------------------------
' Names (Persian and German) - locale independent
'-------------------------------------------------------------------------------

Public Function GetPersianMonthName(ByVal jm As Long) As String
    Select Case jm
        Case 1: GetPersianMonthName = (ChrW(1601) & ChrW(1585) & ChrW(1608) & ChrW(1585) & ChrW(1583) & ChrW(1740) & ChrW(1606))
        Case 2: GetPersianMonthName = (ChrW(1575) & ChrW(1585) & ChrW(1583) & ChrW(1740) & ChrW(1576) & ChrW(1607) & ChrW(1588) & ChrW(1578))
        Case 3: GetPersianMonthName = (ChrW(1582) & ChrW(1585) & ChrW(1583) & ChrW(1575) & ChrW(1583))
        Case 4: GetPersianMonthName = (ChrW(1578) & ChrW(1740) & ChrW(1585))
        Case 5: GetPersianMonthName = (ChrW(1605) & ChrW(1585) & ChrW(1583) & ChrW(1575) & ChrW(1583))
        Case 6: GetPersianMonthName = (ChrW(1588) & ChrW(1607) & ChrW(1585) & ChrW(1740) & ChrW(1608) & ChrW(1585))
        Case 7: GetPersianMonthName = (ChrW(1605) & ChrW(1607) & ChrW(1585))
        Case 8: GetPersianMonthName = (ChrW(1570) & ChrW(1576) & ChrW(1575) & ChrW(1606))
        Case 9: GetPersianMonthName = (ChrW(1570) & ChrW(1584) & ChrW(1585))
        Case 10: GetPersianMonthName = (ChrW(1583) & ChrW(1740))
        Case 11: GetPersianMonthName = (ChrW(1576) & ChrW(1607) & ChrW(1605) & ChrW(1606))
        Case 12: GetPersianMonthName = (ChrW(1575) & ChrW(1587) & ChrW(1601) & ChrW(1606) & ChrW(1583))
        Case Else: GetPersianMonthName = ""
    End Select
End Function

' Persian weekday name of a Date (week starts on Saturday).
Public Function GetPersianWeekdayName(ByVal d As Date) As String
    Select Case Weekday(d, vbSaturday)
        Case 1: GetPersianWeekdayName = (ChrW(1588) & ChrW(1606) & ChrW(1576) & ChrW(1607))
        Case 2: GetPersianWeekdayName = (ChrW(1740) & ChrW(1705) & ChrW(1588) & ChrW(1606) & ChrW(1576) & ChrW(1607))
        Case 3: GetPersianWeekdayName = (ChrW(1583) & ChrW(1608) & ChrW(1588) & ChrW(1606) & ChrW(1576) & ChrW(1607))
        Case 4: GetPersianWeekdayName = (ChrW(1587) & ChrW(1607) & ChrW(8204) & ChrW(1588) & ChrW(1606) & ChrW(1576) & ChrW(1607))
        Case 5: GetPersianWeekdayName = (ChrW(1670) & ChrW(1607) & ChrW(1575) & ChrW(1585) & ChrW(1588) & ChrW(1606) & ChrW(1576) & ChrW(1607))
        Case 6: GetPersianWeekdayName = (ChrW(1662) & ChrW(1606) & ChrW(1580) & ChrW(1588) & ChrW(1606) & ChrW(1576) & ChrW(1607))
        Case Else: GetPersianWeekdayName = (ChrW(1580) & ChrW(1605) & ChrW(1593) & ChrW(1607))
    End Select
End Function

Public Function GetGermanMonthName(ByVal gm As Long) As String
    Select Case gm
        Case 1: GetGermanMonthName = "Januar"
        Case 2: GetGermanMonthName = "Februar"
        Case 3: GetGermanMonthName = ("M" & ChrW(228) & "rz")
        Case 4: GetGermanMonthName = "April"
        Case 5: GetGermanMonthName = "Mai"
        Case 6: GetGermanMonthName = "Juni"
        Case 7: GetGermanMonthName = "Juli"
        Case 8: GetGermanMonthName = "August"
        Case 9: GetGermanMonthName = "September"
        Case 10: GetGermanMonthName = "Oktober"
        Case 11: GetGermanMonthName = "November"
        Case 12: GetGermanMonthName = "Dezember"
        Case Else: GetGermanMonthName = ""
    End Select
End Function

' German weekday name of a Date (week starts on Monday).
Public Function GetGermanWeekdayName(ByVal d As Date) As String
    Select Case Weekday(d, vbMonday)
        Case 1: GetGermanWeekdayName = "Montag"
        Case 2: GetGermanWeekdayName = "Dienstag"
        Case 3: GetGermanWeekdayName = "Mittwoch"
        Case 4: GetGermanWeekdayName = "Donnerstag"
        Case 5: GetGermanWeekdayName = "Freitag"
        Case 6: GetGermanWeekdayName = "Samstag"
        Case Else: GetGermanWeekdayName = "Sonntag"
    End Select
End Function

'-------------------------------------------------------------------------------
' Digits
'-------------------------------------------------------------------------------

' Replace ASCII digits 0-9 by Persian digits (U+06F0..U+06F9).
Public Function PersianDigits(ByVal text As String) As String
    Dim i As Long, c As Long
    Dim res As String
    For i = 1 To Len(text)
        c = AscW(Mid$(text, i, 1))
        If c >= 48 And c <= 57 Then
            res = res & ChrW(&H6F0 + (c - 48))
        Else
            res = res & Mid$(text, i, 1)
        End If
    Next i
    PersianDigits = res
End Function

' Replace Persian (U+06F0..) and Arabic-Indic (U+0660..) digits by ASCII digits.
' Also maps the Arabic decimal/thousands separators to "." and ",".
Public Function EnglishDigits(ByVal text As String) As String
    Dim i As Long, c As Long
    Dim res As String
    For i = 1 To Len(text)
        c = AscW(Mid$(text, i, 1))
        If c < 0 Then c = c + 65536
        If c >= &H6F0 And c <= &H6F9 Then
            res = res & Chr$(48 + (c - &H6F0))
        ElseIf c >= &H660 And c <= &H669 Then
            res = res & Chr$(48 + (c - &H660))
        ElseIf c = &H66B Then
            res = res & "."
        ElseIf c = &H66C Then
            res = res & ","
        Else
            res = res & Mid$(text, i, 1)
        End If
    Next i
    EnglishDigits = res
End Function

'-------------------------------------------------------------------------------
' Formatting and parsing
'-------------------------------------------------------------------------------

' Formats a Jalali date.  Returns "" for an invalid date.
Public Function FormatJalaliDate(ByVal jy As Long, ByVal jm As Long, _
                                 ByVal jd As Long, _
                                 Optional ByVal fmt As String = "YYYY/MM/DD", _
                                 Optional ByVal usePersianDigits As Boolean = False) As String
    Dim gy As Long, gm As Long, gd As Long
    Dim wd As String, res As String
    FormatJalaliDate = ""
    If Not JalaliToGregorian(jy, jm, jd, gy, gm, gd) Then Exit Function
    If gy >= 100 And gy <= 9999 Then wd = GetPersianWeekdayName(DateSerial(gy, gm, gd))
    res = ApplyDateFormat(fmt, jy, jm, jd, GetPersianMonthName(jm), wd)
    If usePersianDigits Then res = PersianDigits(res)
    FormatJalaliDate = res
End Function

' Formats a Gregorian date (German names).  Returns "" for an invalid date.
Public Function FormatGregorianDate(ByVal gy As Long, ByVal gm As Long, _
                                    ByVal gd As Long, _
                                    Optional ByVal fmt As String = "DD.MM.YYYY", _
                                    Optional ByVal usePersianDigits As Boolean = False) As String
    Dim wd As String, res As String
    FormatGregorianDate = ""
    If Not IsValidGregorianDate(gy, gm, gd) Then Exit Function
    If gy >= 100 And gy <= 9999 Then wd = GetGermanWeekdayName(DateSerial(gy, gm, gd))
    res = ApplyDateFormat(fmt, gy, gm, gd, GetGermanMonthName(gm), wd)
    If usePersianDigits Then res = PersianDigits(res)
    FormatGregorianDate = res
End Function

' Jalali text of a Date value ("" if outside the supported range).
Public Function FormatJalaliFromDate(ByVal d As Date, _
                                     Optional ByVal fmt As String = "YYYY/MM/DD", _
                                     Optional ByVal usePersianDigits As Boolean = False) As String
    Dim jy As Long, jm As Long, jd As Long
    FormatJalaliFromDate = ""
    If DateToJalali(d, jy, jm, jd) Then
        FormatJalaliFromDate = FormatJalaliDate(jy, jm, jd, fmt, usePersianDigits)
    End If
End Function

' Gregorian text of a Date value.
Public Function FormatGregorianFromDate(ByVal d As Date, _
                                        Optional ByVal fmt As String = "DD.MM.YYYY", _
                                        Optional ByVal usePersianDigits As Boolean = False) As String
    FormatGregorianFromDate = FormatGregorianDate(Year(d), Month(d), Day(d), fmt, usePersianDigits)
End Function

' Parses "YYYY/MM/DD" (separators / - . \ ; Persian or ASCII digits).
' Year must have 4 digits.  Returns True only for an existing Jalali date.
Public Function ParseJalaliDate(ByVal text As String, ByRef jy As Long, _
                                ByRef jm As Long, ByRef jd As Long) As Boolean
    Dim s As String
    Dim parts() As String
    Dim i As Long, j As Long

    ParseJalaliDate = False
    jy = 0: jm = 0: jd = 0
    s = Trim$(EnglishDigits(text))
    s = Replace(s, "-", "/")
    s = Replace(s, ".", "/")
    s = Replace(s, "\", "/")
    parts = Split(s, "/")
    If UBound(parts) - LBound(parts) <> 2 Then Exit Function
    For i = 0 To 2
        parts(i) = Trim$(parts(i))
        If Len(parts(i)) = 0 Or Len(parts(i)) > 4 Then Exit Function
        For j = 1 To Len(parts(i))
            If Mid$(parts(i), j, 1) < "0" Or Mid$(parts(i), j, 1) > "9" Then Exit Function
        Next j
    Next i
    If Len(parts(0)) <> 4 Then Exit Function
    If Len(parts(1)) > 2 Or Len(parts(2)) > 2 Then Exit Function
    jy = CLng(parts(0)): jm = CLng(parts(1)): jd = CLng(parts(2))
    If Not IsValidJalaliDate(jy, jm, jd) Then
        jy = 0: jm = 0: jd = 0
        Exit Function
    End If
    ParseJalaliDate = True
End Function

'-------------------------------------------------------------------------------
' Self test
'-------------------------------------------------------------------------------

Private Sub SelfCheck(ByRef failures As String, ByRef total As Long, _
                      ByVal ok As Boolean, ByVal description As String)
    total = total + 1
    If Not ok Then
        If Len(failures) < 1500 Then failures = failures & "  - " & description & vbLf
    End If
End Sub

Private Function ExpectG2J(ByVal gy As Long, ByVal gm As Long, ByVal gd As Long, _
                           ByVal ey As Long, ByVal em As Long, ByVal ed As Long) As Boolean
    Dim jy As Long, jm As Long, jd As Long
    ExpectG2J = GregorianToJalali(gy, gm, gd, jy, jm, jd) _
                And jy = ey And jm = em And jd = ed
End Function

Private Function ExpectJ2G(ByVal jy As Long, ByVal jm As Long, ByVal jd As Long, _
                           ByVal ey As Long, ByVal em As Long, ByVal ed As Long) As Boolean
    Dim gy As Long, gm As Long, gd As Long
    ExpectJ2G = JalaliToGregorian(jy, jm, jd, gy, gm, gd) _
                And gy = ey And gm = em And gd = ed
End Function

' Runs all calendar checks and returns a report.  First word is PASS or FAIL.
Public Function CalendarSelfTestReport() As String
    Dim failures As String
    Dim total As Long
    Dim d As Date, d0 As Date, d1 As Date
    Dim jy As Long, jm As Long, jd As Long
    Dim py As Long, pm As Long, pd As Long
    Dim gy As Long, gm As Long, gd As Long
    Dim y As Long, m As Long, k As Long

    ' --- required reference dates (both directions) -------------------------
    Dim tbl As Variant
    tbl = Array(Array(2026, 3, 21, 1405, 1, 1), Array(2026, 12, 7, 1405, 9, 16), _
                Array(2026, 12, 21, 1405, 9, 30), Array(2027, 1, 4, 1405, 10, 14), _
                Array(2021, 3, 20, 1399, 12, 30), Array(2024, 3, 20, 1403, 1, 1), _
                Array(2024, 2, 29, 1402, 12, 10), Array(2025, 3, 20, 1403, 12, 30), _
                Array(2026, 3, 20, 1404, 12, 29))
    For k = 0 To UBound(tbl)
        SelfCheck failures, total, ExpectG2J(tbl(k)(0), tbl(k)(1), tbl(k)(2), tbl(k)(3), tbl(k)(4), tbl(k)(5)), _
            "G2J " & tbl(k)(0) & "-" & tbl(k)(1) & "-" & tbl(k)(2)
        SelfCheck failures, total, ExpectJ2G(tbl(k)(3), tbl(k)(4), tbl(k)(5), tbl(k)(0), tbl(k)(1), tbl(k)(2)), _
            "J2G " & tbl(k)(3) & "/" & tbl(k)(4) & "/" & tbl(k)(5)
    Next k

    ' --- leap years and month lengths ----------------------------------------
    SelfCheck failures, total, IsJalaliLeapYear(1399), "1399 leap"
    SelfCheck failures, total, IsJalaliLeapYear(1403), "1403 leap"
    SelfCheck failures, total, IsJalaliLeapYear(1408), "1408 leap"
    SelfCheck failures, total, Not IsJalaliLeapYear(1404), "1404 not leap"
    SelfCheck failures, total, Not IsJalaliLeapYear(1405), "1405 not leap"
    SelfCheck failures, total, Not IsJalaliLeapYear(1402), "1402 not leap"
    SelfCheck failures, total, Not IsJalaliLeapYear(5000), "5000 unsupported -> False"
    SelfCheck failures, total, JalaliMonthLength(1403, 12) = 30, "Esfand 1403 = 30"
    SelfCheck failures, total, JalaliMonthLength(1404, 12) = 29, "Esfand 1404 = 29"
    SelfCheck failures, total, JalaliMonthLength(1404, 6) = 31, "Shahrivar = 31"
    SelfCheck failures, total, JalaliMonthLength(1404, 7) = 30, "Mehr = 30"
    SelfCheck failures, total, JalaliMonthLength(1404, 13) = 0, "month 13 -> 0"
    SelfCheck failures, total, IsValidJalaliDate(1403, 12, 30), "1403/12/30 valid"
    SelfCheck failures, total, Not IsValidJalaliDate(1404, 12, 30), "1404/12/30 invalid"
    SelfCheck failures, total, Not IsValidJalaliDate(1404, 0, 1), "month 0 invalid"
    SelfCheck failures, total, Not IsValidJalaliDate(1404, 7, 31), "Mehr 31 invalid"
    SelfCheck failures, total, Not IsValidJalaliDate(1404, 1, 32), "day 32 invalid"
    SelfCheck failures, total, Not IsValidJalaliDate(1404, 1, 0), "day 0 invalid"

    ' --- Gregorian validation -------------------------------------------------
    SelfCheck failures, total, IsValidGregorianDate(2024, 2, 29), "2024-02-29 valid"
    SelfCheck failures, total, Not IsValidGregorianDate(2025, 2, 29), "2025-02-29 invalid"
    SelfCheck failures, total, Not IsValidGregorianDate(1900, 2, 29), "1900-02-29 invalid"
    SelfCheck failures, total, IsValidGregorianDate(2000, 2, 29), "2000-02-29 valid"
    SelfCheck failures, total, Not IsValidGregorianDate(2026, 4, 31), "04-31 invalid"
    SelfCheck failures, total, Not IsValidGregorianDate(2026, 13, 1), "month 13 invalid"
    SelfCheck failures, total, Not GregorianToJalali(2026, 2, 30, jy, jm, jd), "G2J rejects 2026-02-30"
    SelfCheck failures, total, Not JalaliToGregorian(1404, 12, 30, gy, gm, gd), "J2G rejects 1404/12/30"

    ' --- Nowruz boundaries and Esfand ends, 1300..1500 ------------------------
    For y = 1300 To 1500
        If Not JalaliToGregorian(y, 1, 1, gy, gm, gd) Then
            SelfCheck failures, total, False, "Nowruz " & y & " unconvertible"
        Else
            d = DateSerial(gy, gm, gd)
            SelfCheck failures, total, (gm = 3 And gd >= 19 And gd <= 22), "Nowruz " & y & " in March 19-22"
            ' day before Nowruz must be the last Esfand day of y-1
            d0 = d - 1
            If DateToJalali(d0, py, pm, pd) Then
                SelfCheck failures, total, (py = y - 1 And pm = 12 And pd = JalaliMonthLength(y - 1, 12)), _
                    "day before Nowruz " & y
            Else
                SelfCheck failures, total, False, "day before Nowruz " & y & " unconvertible"
            End If
            ' next year's Nowruz is exactly 365/366 days later
            If JalaliToGregorian(y + 1, 1, 1, gy, gm, gd) Then
                k = IIf(IsJalaliLeapYear(y), 366, 365)
                SelfCheck failures, total, (DateSerial(gy, gm, gd) - d = k), "year length " & y
            End If
        End If
    Next y

    ' --- every Jalali day 1300..1500: J->G->J and continuity ------------------
    d0 = 0
    For y = 1300 To 1500
        For m = 1 To 12
            For k = 1 To JalaliMonthLength(y, m)
                If Not JalaliToGregorian(y, m, k, gy, gm, gd) Then
                    SelfCheck failures, total, False, "J2G " & y & "/" & m & "/" & k
                ElseIf Not GregorianToJalali(gy, gm, gd, jy, jm, jd) Then
                    SelfCheck failures, total, False, "G2J back " & y & "/" & m & "/" & k
                ElseIf jy <> y Or jm <> m Or jd <> k Then
                    SelfCheck failures, total, False, "roundtrip J " & y & "/" & m & "/" & k
                Else
                    d = DateSerial(gy, gm, gd)
                    If d0 <> 0 And d - d0 <> 1 Then
                        SelfCheck failures, total, False, "gap before " & y & "/" & m & "/" & k
                    End If
                    d0 = d
                    total = total + 1
                End If
            Next k
        Next m
    Next y

    ' --- every Gregorian day 1990-01-01 .. 2060-12-31: G->J->G and continuity --
    d0 = 0: py = 0: pm = 0: pd = 0
    d1 = DateSerial(2060, 12, 31)
    d = DateSerial(1990, 1, 1)
    Do While d <= d1
        If Not GregorianToJalali(Year(d), Month(d), Day(d), jy, jm, jd) Then
            SelfCheck failures, total, False, "G2J " & Format$(d, "yyyy-mm-dd")
        ElseIf Not JalaliToGregorian(jy, jm, jd, gy, gm, gd) Then
            SelfCheck failures, total, False, "J2G back " & Format$(d, "yyyy-mm-dd")
        ElseIf gy <> Year(d) Or gm <> Month(d) Or gd <> Day(d) Then
            SelfCheck failures, total, False, "roundtrip G " & Format$(d, "yyyy-mm-dd")
        Else
            If py <> 0 Then
                ' successor must be day+1 in same month, or day 1 of next month/year
                If Not ((jy = py And jm = pm And jd = pd + 1) _
                     Or (jy = py And jm = pm + 1 And jd = 1 And pd = JalaliMonthLength(py, pm)) _
                     Or (jy = py + 1 And jm = 1 And jd = 1 And pm = 12 And pd = JalaliMonthLength(py, 12))) Then
                    SelfCheck failures, total, False, "discontinuity at " & Format$(d, "yyyy-mm-dd")
                End If
            End If
            py = jy: pm = jm: pd = jd
            total = total + 1
        End If
        d = d + 1
    Loop

    ' --- names, digits, formatting, parsing -----------------------------------
    SelfCheck failures, total, GetPersianMonthName(1) = ChrW(1601) & ChrW(1585) & ChrW(1608) _
        & ChrW(1585) & ChrW(1583) & ChrW(1740) & ChrW(1606), "month name 1"
    SelfCheck failures, total, Len(GetPersianMonthName(12)) = 5, "month name 12 length"
    SelfCheck failures, total, GetPersianMonthName(0) = "" And GetPersianMonthName(13) = "", "month name range"
    SelfCheck failures, total, GetGermanMonthName(3) = "M" & ChrW(228) & "rz", "German month 3"
    ' 2026-12-07 is a Monday (Persian: doshanbe)
    SelfCheck failures, total, GetGermanWeekdayName(DateSerial(2026, 12, 7)) = "Montag", "German weekday"
    SelfCheck failures, total, GetPersianWeekdayName(DateSerial(2026, 12, 7)) = ChrW(1583) _
        & ChrW(1608) & ChrW(1588) & ChrW(1606) & ChrW(1576) & ChrW(1607), "Persian weekday Monday"
    SelfCheck failures, total, Len(GetPersianWeekdayName(DateSerial(2026, 12, 5))) = 4, "Persian weekday Saturday"
    SelfCheck failures, total, PersianDigits("1405/09/16") = ChrW(&H6F1) & ChrW(&H6F4) & ChrW(&H6F0) _
        & ChrW(&H6F5) & "/" & ChrW(&H6F0) & ChrW(&H6F9) & "/" & ChrW(&H6F1) & ChrW(&H6F6), "PersianDigits"
    SelfCheck failures, total, EnglishDigits(PersianDigits("0123456789")) = "0123456789", "digits roundtrip"
    SelfCheck failures, total, EnglishDigits(ChrW(&H661) & ChrW(&H662) & "x") = "12x", "Arabic-Indic digits"
    SelfCheck failures, total, FormatJalaliDate(1405, 9, 16) = "1405/09/16", "FormatJalaliDate default"
    SelfCheck failures, total, FormatJalaliDate(1405, 9, 6, "YY-M-D") = "05-9-6", "FormatJalaliDate short"
    SelfCheck failures, total, FormatJalaliDate(1404, 12, 30) = "", "FormatJalaliDate invalid"
    SelfCheck failures, total, FormatJalaliDate(1405, 9, 16, "YYYY/MM/DD", True) = PersianDigits("1405/09/16"), "FormatJalaliDate Persian digits"
    SelfCheck failures, total, FormatJalaliDate(1405, 9, 16, "D MMMM YYYY") = "16 " & GetPersianMonthName(9) & " 1405", "FormatJalaliDate month name"
    SelfCheck failures, total, FormatGregorianDate(2026, 12, 7) = "07.12.2026", "FormatGregorianDate default"
    SelfCheck failures, total, FormatGregorianDate(2026, 12, 7, "DDDD, D. MMMM YYYY") = "Montag, 7. Dezember 2026", "FormatGregorianDate long"
    SelfCheck failures, total, FormatGregorianDate(2026, 2, 30) = "", "FormatGregorianDate invalid"
    SelfCheck failures, total, FormatJalaliFromDate(DateSerial(2026, 3, 21)) = "1405/01/01", "FormatJalaliFromDate"
    SelfCheck failures, total, FormatGregorianFromDate(DateSerial(2026, 3, 21), "YYYY-MM-DD") = "2026-03-21", "FormatGregorianFromDate"
    SelfCheck failures, total, JalaliToDate(1405, 9, 16) = DateSerial(2026, 12, 7), "JalaliToDate"
    SelfCheck failures, total, JalaliNewYearDate(1405) = DateSerial(2026, 3, 21), "JalaliNewYearDate"
    SelfCheck failures, total, Not TryJalaliToDate(1404, 12, 30, d), "TryJalaliToDate invalid"
    SelfCheck failures, total, ParseJalaliDate("1405/9/16", jy, jm, jd) And jy = 1405 And jm = 9 And jd = 16, "Parse 1405/9/16"
    SelfCheck failures, total, ParseJalaliDate(PersianDigits("1405-09-16"), jy, jm, jd) And jd = 16, "Parse Persian digits"
    SelfCheck failures, total, Not ParseJalaliDate("1404/12/30", jy, jm, jd), "Parse invalid leap day"
    SelfCheck failures, total, Not ParseJalaliDate("05/09/16", jy, jm, jd), "Parse 2-digit year rejected"
    SelfCheck failures, total, Not ParseJalaliDate("1405/09", jy, jm, jd), "Parse missing part"
    SelfCheck failures, total, Not ParseJalaliDate("abcd/09/16", jy, jm, jd), "Parse non-numeric"

    If Len(failures) = 0 Then
        CalendarSelfTestReport = "PASS: " & total & " checks"
    Else
        CalendarSelfTestReport = "FAIL: first failures:" & vbLf & failures
    End If
End Function

' Menu macro: runs the self test and shows the result.
Public Sub RunCalendarSelfTest()
    Dim report As String
    report = CalendarSelfTestReport()
    Debug.Print report
    MsgBox report, IIf(Left$(report, 4) = "PASS", vbInformation, vbExclamation), _
           "Kalender-Selbsttest"
End Sub
