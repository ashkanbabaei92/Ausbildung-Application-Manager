Attribute VB_Name = "modValidation"
Option Explicit
'===============================================================================
' modValidation - input validation (pure functions, no worksheet access except
'                 where a function says so)
'
' All Is* functions return False for invalid input and never raise.
' Messages are German because they are shown to the user.
'===============================================================================

'-------------------------------------------------------------------------------
' Character helpers
'-------------------------------------------------------------------------------

Private Function IsAsciiLetter(ByVal ch As String) As Boolean
    IsAsciiLetter = (ch >= "a" And ch <= "z") Or (ch >= "A" And ch <= "Z")
End Function

Private Function IsAsciiDigit(ByVal ch As String) As Boolean
    IsAsciiDigit = (ch >= "0" And ch <= "9")
End Function

Private Function IsAllDigits(ByVal s As String) As Boolean
    Dim i As Long
    IsAllDigits = False
    If Len(s) = 0 Then Exit Function
    For i = 1 To Len(s)
        If Not IsAsciiDigit(Mid$(s, i, 1)) Then Exit Function
    Next i
    IsAllDigits = True
End Function

Private Function HasOnlyAscii(ByVal s As String) As Boolean
    Dim i As Long, c As Long
    HasOnlyAscii = False
    For i = 1 To Len(s)
        c = AscW(Mid$(s, i, 1))
        If c < 33 Or c > 126 Then Exit Function    ' also rejects spaces
    Next i
    HasOnlyAscii = True
End Function

' True if s is a valid DNS-style host name with at least two labels.
Private Function IsValidHostName(ByVal host As String) As Boolean
    Dim labels() As String
    Dim i As Long, j As Long, n As Long
    Dim lab As String, ch As String
    Dim tld As String
    IsValidHostName = False
    If Len(host) < 3 Or Len(host) > 253 Then Exit Function
    labels = Split(host, ".")
    n = UBound(labels) - LBound(labels) + 1
    If n < 2 Then Exit Function
    For i = LBound(labels) To UBound(labels)
        lab = labels(i)
        If Len(lab) < 1 Or Len(lab) > 63 Then Exit Function
        If Left$(lab, 1) = "-" Or Right$(lab, 1) = "-" Then Exit Function
        For j = 1 To Len(lab)
            ch = Mid$(lab, j, 1)
            If Not (IsAsciiLetter(ch) Or IsAsciiDigit(ch) Or ch = "-") Then Exit Function
        Next j
    Next i
    tld = labels(UBound(labels))
    If Len(tld) < 2 Then Exit Function
    For j = 1 To Len(tld)
        If Not IsAsciiLetter(Mid$(tld, j, 1)) Then Exit Function
    Next j
    IsValidHostName = True
End Function

'-------------------------------------------------------------------------------
' Required fields, e-mail, URL, phone
'-------------------------------------------------------------------------------

Public Function IsRequiredFilled(ByVal v As Variant) As Boolean
    IsRequiredFilled = (Len(modUtilities.CellText(v)) > 0)
End Function

' Practical e-mail check (ASCII addresses).  Not a full RFC 5322 parser.
Public Function IsValidEmail(ByVal text As String) As Boolean
    Dim s As String, localPart As String, domain As String
    Dim at As Long, i As Long
    Dim ch As String
    IsValidEmail = False
    s = Trim$(text)
    If Len(s) < 6 Or Len(s) > 254 Then Exit Function
    If Not HasOnlyAscii(s) Then Exit Function
    at = InStr(s, "@")
    If at < 2 Then Exit Function
    If InStr(at + 1, s, "@") > 0 Then Exit Function
    localPart = Left$(s, at - 1)
    domain = Mid$(s, at + 1)
    If Len(localPart) > 64 Then Exit Function
    If Left$(localPart, 1) = "." Or Right$(localPart, 1) = "." Then Exit Function
    If InStr(localPart, "..") > 0 Then Exit Function
    For i = 1 To Len(localPart)
        ch = Mid$(localPart, i, 1)
        If Not (IsAsciiLetter(ch) Or IsAsciiDigit(ch)) Then
            If InStr("._%+-'", ch) = 0 Then Exit Function
        End If
    Next i
    If Not IsValidHostName(domain) Then Exit Function
    IsValidEmail = True
End Function

' http(s) URL with a valid host name (optionally port, path, query, fragment).
Public Function IsValidUrl(ByVal text As String) As Boolean
    Dim s As String, rest As String, host As String
    Dim p As Long, q As Long
    IsValidUrl = False
    s = Trim$(text)
    If Len(s) < 10 Or Len(s) > 2000 Then Exit Function
    If Not HasOnlyAscii(s) Then Exit Function
    If LCase$(Left$(s, 8)) = "https://" Then
        rest = Mid$(s, 9)
    ElseIf LCase$(Left$(s, 7)) = "http://" Then
        rest = Mid$(s, 8)
    Else
        Exit Function
    End If
    p = Len(rest) + 1
    q = InStr(rest, "/"): If q > 0 And q < p Then p = q
    q = InStr(rest, "?"): If q > 0 And q < p Then p = q
    q = InStr(rest, "#"): If q > 0 And q < p Then p = q
    host = Left$(rest, p - 1)
    If InStr(host, "@") > 0 Then Exit Function
    q = InStr(host, ":")
    If q > 0 Then
        If Not IsAllDigits(Mid$(host, q + 1)) Then Exit Function
        If Len(Mid$(host, q + 1)) > 5 Then Exit Function
        host = Left$(host, q - 1)
    End If
    If Not IsValidHostName(host) Then Exit Function
    IsValidUrl = True
End Function

' Phone numbers: digits with + ( ) - / . and spaces, 5..20 digits.
Public Function IsValidPhone(ByVal text As String) As Boolean
    Dim s As String, ch As String
    Dim i As Long, digits As Long
    IsValidPhone = False
    s = Trim$(text)
    If Len(s) < 5 Or Len(s) > 30 Then Exit Function
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If IsAsciiDigit(ch) Then
            digits = digits + 1
        ElseIf ch = "+" Then
            If i <> 1 Then Exit Function
        ElseIf InStr("()-/. ", ch) = 0 Then
            Exit Function
        End If
    Next i
    If digits < 5 Or digits > 20 Then Exit Function
    IsValidPhone = True
End Function

'-------------------------------------------------------------------------------
' Dates
'-------------------------------------------------------------------------------

' True if v is a usable Gregorian date (Date, serial number or German text).
Public Function IsValidGregorianValue(ByVal v As Variant) As Boolean
    Dim d As Date
    IsValidGregorianValue = modUtilities.ToDate(v, d)
End Function

' True if text is a valid Jalali date (YYYY/MM/DD, Persian or ASCII digits).
Public Function IsValidJalaliText(ByVal text As String) As Boolean
    Dim y As Long, m As Long, d As Long
    IsValidJalaliText = modCalendar.ParseJalaliDate(text, y, m, d)
End Function

' Flexible date input.  Accepts Date values, serial numbers and text:
'   Gregorian  DD.MM.YYYY, DD.MM.YY, YYYY-MM-DD
'   Jalali     YYYY/MM/DD with a year 1200..1600 (Persian digits allowed)
' wasJalali tells which calendar the text was interpreted in.
Public Function ParseDateFlexible(ByVal v As Variant, ByRef d As Date, _
                                  ByRef wasJalali As Boolean) As Boolean
    Dim s As String, firstPart As String
    Dim jy As Long, jm As Long, jd As Long
    Dim p As Long, fy As Long
    ParseDateFlexible = False
    wasJalali = False
    d = 0
    If VarType(v) <> vbString Then
        ParseDateFlexible = modUtilities.ToDate(v, d)
        Exit Function
    End If
    s = Trim$(modCalendar.EnglishDigits(CStr(v)))
    If Len(s) = 0 Then Exit Function
    p = 1
    Do While p <= Len(s)
        If Not IsAsciiDigit(Mid$(s, p, 1)) Then Exit Do
        p = p + 1
    Loop
    firstPart = Left$(s, p - 1)
    If Len(firstPart) = 4 Then
        fy = CLng(firstPart)
        If fy >= 1200 And fy <= 1600 Then
            If modCalendar.ParseJalaliDate(s, jy, jm, jd) Then
                If modCalendar.TryJalaliToDate(jy, jm, jd, d) Then
                    wasJalali = True
                    ParseDateFlexible = True
                End If
            End If
            Exit Function
        End If
    End If
    ParseDateFlexible = modUtilities.ParseGermanDate(s, d)
End Function

'-------------------------------------------------------------------------------
' Numbers (German notation)
'-------------------------------------------------------------------------------

' Parses "1.234,56", "1234,5", "12.5", "1.500" (= 1500), "850 EUR", "850 " & euro.
' A single dot followed by exactly three digits is a thousands separator.
Public Function ParseGermanNumber(ByVal v As Variant, ByRef result As Double) As Boolean
    Dim s As String, neg As Boolean
    Dim intPart As String, fracPart As String
    Dim nDot As Long, nComma As Long, i As Long, cp As Long
    Dim ch As String

    ParseGermanNumber = False
    result = 0
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Or IsArray(v) Then Exit Function
    Select Case VarType(v)
        Case vbDouble, vbSingle, vbLong, vbInteger, vbCurrency, vbByte
            result = CDbl(v)
            ParseGermanNumber = True
            Exit Function
        Case vbString
            ' continue below
        Case Else
            Exit Function
    End Select

    s = Trim$(CStr(v))
    s = Replace(s, ChrW(8364), "")
    s = Replace(s, ChrW(160), "")
    s = Replace(s, "EUR", "", 1, -1, vbTextCompare)
    s = Replace(s, " ", "")
    If Len(s) = 0 Then Exit Function
    If Left$(s, 1) = "-" Then
        neg = True
        s = Mid$(s, 2)
    ElseIf Left$(s, 1) = "+" Then
        s = Mid$(s, 2)
    End If
    If Len(s) = 0 Or Len(s) > 20 Then Exit Function
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If Not IsAsciiDigit(ch) Then
            If ch = "." Then
                nDot = nDot + 1
            ElseIf ch = "," Then
                nComma = nComma + 1
            Else
                Exit Function
            End If
        End If
    Next i
    If nComma > 1 Then Exit Function

    If nComma = 1 Then
        cp = InStr(s, ",")
        intPart = Left$(s, cp - 1)
        fracPart = Mid$(s, cp + 1)
        If InStr(fracPart, ".") > 0 Then Exit Function
        If Len(intPart) = 0 Then Exit Function
        If nDot > 0 Then
            If Not ValidThousandsGroups(intPart) Then Exit Function
            intPart = Replace(intPart, ".", "")
        End If
    ElseIf nDot > 0 Then
        If nDot = 1 Then
            cp = InStr(s, ".")
            intPart = Left$(s, cp - 1)
            fracPart = Mid$(s, cp + 1)
            If Len(intPart) = 0 Or Len(fracPart) = 0 Then Exit Function
            If Len(fracPart) = 3 And Len(intPart) <= 3 And intPart <> "0" Then
                intPart = intPart & fracPart       ' thousands separator
                fracPart = ""
            End If
        Else
            If Not ValidThousandsGroups(s) Then Exit Function
            intPart = Replace(s, ".", "")
        End If
    Else
        intPart = s
    End If
    If Not IsAllDigits(intPart) Then Exit Function
    If Len(fracPart) > 0 Then
        If Not IsAllDigits(fracPart) Then Exit Function
        result = Val(intPart & "." & fracPart)
    Else
        result = Val(intPart)
    End If
    If neg Then result = -result
    ParseGermanNumber = True
End Function

' "1.234.567": first group 1-3 digits, all others exactly 3 digits.
Private Function ValidThousandsGroups(ByVal s As String) As Boolean
    Dim groups() As String
    Dim i As Long
    ValidThousandsGroups = False
    groups = Split(s, ".")
    If UBound(groups) < 1 Then Exit Function
    For i = LBound(groups) To UBound(groups)
        If Not IsAllDigits(groups(i)) Then Exit Function
        If i = LBound(groups) Then
            If Len(groups(i)) < 1 Or Len(groups(i)) > 3 Then Exit Function
        Else
            If Len(groups(i)) <> 3 Then Exit Function
        End If
    Next i
    ValidThousandsGroups = True
End Function

' True if v is a number (German notation allowed) within [minValue, maxValue].
Public Function IsValidAmount(ByVal v As Variant, ByVal minValue As Double, _
                              ByVal maxValue As Double) As Boolean
    Dim x As Double
    IsValidAmount = False
    If Not ParseGermanNumber(v, x) Then Exit Function
    If x < minValue Or x > maxValue Then Exit Function
    IsValidAmount = True
End Function

'-------------------------------------------------------------------------------
' Dropdown values
'-------------------------------------------------------------------------------

' Case-insensitive membership; an empty value is valid only if allowEmpty.
Public Function IsValidDropdownValue(ByVal v As Variant, ByVal list As Variant, _
                                     Optional ByVal allowEmpty As Boolean = True) As Boolean
    If Len(modUtilities.CellText(v)) = 0 Then
        IsValidDropdownValue = allowEmpty
    Else
        IsValidDropdownValue = modUtilities.InList(v, list)
    End If
End Function

' Returns the list entry in its official spelling ("absage" -> "Absage"), or "".
Public Function CanonicalListValue(ByVal v As Variant, ByVal list As Variant) As String
    Dim item As Variant
    Dim t As String
    t = modUtilities.CellText(v)
    If Len(t) = 0 Or Not IsArray(list) Then Exit Function
    For Each item In list
        If StrComp(modUtilities.CellText(item), t, vbTextCompare) = 0 Then
            CanonicalListValue = modUtilities.CellText(item)
            Exit Function
        End If
    Next item
End Function

'-------------------------------------------------------------------------------
' Duplicates
'-------------------------------------------------------------------------------

' Key used to detect duplicate applications: company | profession | place.
Public Function DuplicateKey(ByVal company As String, ByVal profession As String, _
                             ByVal place As String) As String
    DuplicateKey = modUtilities.NormalizeKey(company) & "|" & _
                   modUtilities.NormalizeKey(profession) & "|" & _
                   modUtilities.NormalizeKey(place)
End Function

'-------------------------------------------------------------------------------
' Record validation
'-------------------------------------------------------------------------------

' Adds one line to a message (LF separated).
Private Sub AddProblem(ByRef problems As String, ByVal text As String)
    If Len(problems) > 0 Then problems = problems & vbLf
    problems = problems & "- " & text
End Sub

' Validates one application record (1-based Variant array, see modApplications
' column constants).  Dates may be Date/serial/text.  Returns "" if valid, else
' a list of problems (German).
Public Function ValidateApplicationRecord(ByVal rec As Variant, ByVal statuses As Variant, _
                                          ByVal sources As Variant, ByVal priorities As Variant) As String
    Dim p As String
    Dim t As String, st As String
    Dim dApp As Date, dX As Date, dResp As Date
    Dim hasApp As Boolean, wasJ As Boolean

    t = modUtilities.CellText(rec(modApplications.APP_COL_COMPANY))
    If Len(t) = 0 Then AddProblem p, "Firma fehlt."
    If Len(t) > 120 Then AddProblem p, "Firma ist zu lang (max. 120 Zeichen)."
    t = modUtilities.CellText(rec(modApplications.APP_COL_PROFESSION))
    If Len(t) = 0 Then AddProblem p, "Ausbildungsberuf fehlt."
    If Len(t) > 120 Then AddProblem p, "Ausbildungsberuf ist zu lang (max. 120 Zeichen)."

    t = modUtilities.CellText(rec(modApplications.APP_COL_EMAIL))
    If Len(t) > 0 Then
        If Not IsValidEmail(t) Then AddProblem p, "E-Mail-Adresse ist ung" & ChrW(252) & "ltig: " & t
    End If
    t = modUtilities.CellText(rec(modApplications.APP_COL_PHONE))
    If Len(t) > 0 Then
        If Not IsValidPhone(t) Then AddProblem p, "Telefonnummer ist ung" & ChrW(252) & "ltig: " & t
    End If
    t = modUtilities.CellText(rec(modApplications.APP_COL_URL))
    If Len(t) > 0 Then
        If Not IsValidUrl(t) Then AddProblem p, "Stellenlink ist ung" & ChrW(252) & "ltig (http:// oder https:// erforderlich): " & t
    End If

    st = modUtilities.CellText(rec(modApplications.APP_COL_STATUS))
    If Len(st) = 0 Then
        AddProblem p, "Status fehlt."
    ElseIf Not modUtilities.InList(st, statuses) Then
        AddProblem p, "Status ist nicht in der Liste: " & st
    End If
    If Not IsValidDropdownValue(rec(modApplications.APP_COL_SOURCE), sources, True) Then
        AddProblem p, "Quelle ist nicht in der Liste: " & modUtilities.CellText(rec(modApplications.APP_COL_SOURCE))
    End If
    If Not IsValidDropdownValue(rec(modApplications.APP_COL_PRIORITY), priorities, True) Then
        AddProblem p, "Priorit" & ChrW(228) & "t ist nicht in der Liste: " & modUtilities.CellText(rec(modApplications.APP_COL_PRIORITY))
    End If

    t = modUtilities.CellText(rec(modApplications.APP_COL_SALARY))
    If Len(t) > 0 Then
        If Not IsValidAmount(rec(modApplications.APP_COL_SALARY), 0, 100000) Then
            AddProblem p, "Verg" & ChrW(252) & "tung ist keine g" & ChrW(252) & "ltige Zahl (0 bis 100000): " & t
        End If
    End If

    ' dates
    If Len(modUtilities.CellText(rec(modApplications.APP_COL_APPDATE))) > 0 Then
        If ParseDateFlexible(rec(modApplications.APP_COL_APPDATE), dApp, wasJ) Then
            hasApp = True
        Else
            AddProblem p, "Bewerbungsdatum ist ung" & ChrW(252) & "ltig."
        End If
    ElseIf Len(st) > 0 And Not modStatus.IsDraftStatus(st) Then
        AddProblem p, "Bewerbungsdatum fehlt (nur beim Status """ & modStatus.STATUS_DRAFT & """ optional)."
    End If
    If Len(modUtilities.CellText(rec(modApplications.APP_COL_DEADLINE))) > 0 Then
        If Not ParseDateFlexible(rec(modApplications.APP_COL_DEADLINE), dX, wasJ) Then
            AddProblem p, "Bewerbungsfrist ist ung" & ChrW(252) & "ltig."
        End If
    End If
    If Len(modUtilities.CellText(rec(modApplications.APP_COL_INTERVIEW))) > 0 Then
        If Not ParseDateFlexible(rec(modApplications.APP_COL_INTERVIEW), dX, wasJ) Then
            AddProblem p, "Datum des Vorstellungsgespr" & ChrW(228) & "chs ist ung" & ChrW(252) & "ltig."
        End If
    End If
    If Len(modUtilities.CellText(rec(modApplications.APP_COL_RESPONSE))) > 0 Then
        If Not ParseDateFlexible(rec(modApplications.APP_COL_RESPONSE), dResp, wasJ) Then
            AddProblem p, "Datum der Antwort ist ung" & ChrW(252) & "ltig."
        ElseIf hasApp Then
            If dResp < dApp Then AddProblem p, "Antwortdatum liegt vor dem Bewerbungsdatum."
        End If
    End If
    ValidateApplicationRecord = p
End Function
