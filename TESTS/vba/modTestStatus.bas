Attribute VB_Name = "modTestStatus"
Option Explicit
'===============================================================================
' Tests for modStatus and its integration (modApplications defaults,
' modValidation.ValidateApplicationRecord).  No worksheets needed.
' Run through TESTS/lo_vba_runner.py (LibreOffice) or manually in Excel:
'   ?modTestStatus.TestStatusReport()
'
' The expected spellings below are written out literally on purpose (they are
' NOT taken from modStatus), so a wrong spelling in modStatus is detected.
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

' The ten official statuses in the required order, independent of modStatus.
Private Function Expected() As Variant
    Expected = Array("Entwurf", "Beworben", "Eingangsbest" & ChrW(228) & "tigung", _
        "R" & ChrW(252) & "ckfrage", "Vorstellungsgespr" & ChrW(228) & "ch", "Probearbeit", _
        "Zusage", "Absage", "Zur" & ChrW(252) & "ckgezogen", "Keine Antwort")
End Function

Private Function ExpectedClosed() As Variant
    ExpectedClosed = Array("Zusage", "Absage", "Zur" & ChrW(252) & "ckgezogen", "Keine Antwort")
End Function

Private Function ExpectedOpen() As Variant
    ExpectedOpen = Array("Entwurf", "Beworben", "Eingangsbest" & ChrW(228) & "tigung", _
        "R" & ChrW(252) & "ckfrage", "Vorstellungsgespr" & ChrW(228) & "ch", "Probearbeit")
End Function

Private Function SameList(ByVal a As Variant, ByVal b As Variant) As Boolean
    Dim i As Long
    SameList = False
    If Not IsArray(a) Or Not IsArray(b) Then Exit Function
    If LBound(a) <> LBound(b) Or UBound(a) <> UBound(b) Then Exit Function
    For i = LBound(a) To UBound(a)
        If StrComp(CStr(a(i)), CStr(b(i)), vbBinaryCompare) <> 0 Then Exit Function
    Next i
    SameList = True
End Function

' A record that is valid except for what the caller changes.
Private Function BaseRecord() As Variant
    Dim r As Variant
    r = modApplications.NewRecord()
    r(modApplications.APP_COL_COMPANY) = "Siemens AG"
    r(modApplications.APP_COL_PROFESSION) = "Mechatroniker"
    BaseRecord = r
End Function

Private Function Problems(ByVal rec As Variant) As String
    Problems = modValidation.ValidateApplicationRecord(rec, modApplications.DefaultStatuses(), _
        modApplications.DefaultSources(), modApplications.DefaultPriorities())
End Function

Public Function TestStatusReport() As String
    Dim exp As Variant, st As Variant, lst As Variant
    Dim i As Long
    Dim rec As Variant
    Dim umlautA As String, umlautU As String
    m_Fails = "": m_Total = 0
    umlautA = ChrW(228)
    umlautU = ChrW(252)

    ' --- official lists ------------------------------------------------------------
    exp = Expected()
    Check UBound(exp) = 9, "expected list has 10 entries"
    Check SameList(modStatus.OfficialStatuses(), exp), "OfficialStatuses = expected spelling and order"
    Check SameList(modStatus.OfficialClosedStatuses(), ExpectedClosed()), "OfficialClosedStatuses"
    Check SameList(modStatus.OfficialOpenStatuses(), ExpectedOpen()), "OfficialOpenStatuses"
    Check UBound(modStatus.OfficialStatuses()) = 9, "10 official statuses"
    Check UBound(modStatus.OfficialClosedStatuses()) = 3, "4 closed statuses"
    Check UBound(modStatus.OfficialOpenStatuses()) = 5, "6 open statuses"
    ' open + closed = all, no overlap
    For Each st In modStatus.OfficialStatuses()
        Check modStatus.IsOfficialClosedStatus(st) Xor modStatus.IsOfficialOpenStatus(st), _
              "exactly one of open/closed: " & st
    Next st
    ' lists are returned as fresh copies: changing one does not change the next
    lst = modStatus.OfficialStatuses()
    lst(0) = "Changed"
    Check modStatus.OfficialStatuses()(0) = "Entwurf", "OfficialStatuses returns a fresh copy"

    ' --- constants and umlaut functions ---------------------------------------------
    Check modStatus.STATUS_DRAFT = "Entwurf", "STATUS_DRAFT"
    Check modStatus.STATUS_APPLIED = "Beworben", "STATUS_APPLIED"
    Check modStatus.STATUS_TRIAL_WORK = "Probearbeit", "STATUS_TRIAL_WORK"
    Check modStatus.STATUS_OFFER = "Zusage", "STATUS_OFFER"
    Check modStatus.STATUS_REJECTED = "Absage", "STATUS_REJECTED"
    Check modStatus.STATUS_NO_RESPONSE = "Keine Antwort", "STATUS_NO_RESPONSE"
    Check modStatus.StatusConfirmation() = "Eingangsbest" & umlautA & "tigung", "StatusConfirmation"
    Check modStatus.StatusInquiry() = "R" & umlautU & "ckfrage", "StatusInquiry"
    Check modStatus.StatusInterview() = "Vorstellungsgespr" & umlautA & "ch", "StatusInterview"
    Check modStatus.StatusWithdrawn() = "Zur" & umlautU & "ckgezogen", "StatusWithdrawn"

    ' --- every official status: recognised, canonical, open/closed correct ---------
    For i = LBound(exp) To UBound(exp)
        Check modStatus.IsOfficialStatus(exp(i)), "IsOfficialStatus " & exp(i)
        Check modStatus.CanonicalStatus(exp(i)) = exp(i), "CanonicalStatus identity " & exp(i)
        Check modStatus.IsOfficialStatus(UCase$(exp(i))), "IsOfficialStatus upper " & exp(i)
        Check modStatus.IsOfficialStatus(LCase$(exp(i))), "IsOfficialStatus lower " & exp(i)
        Check modStatus.CanonicalStatus(LCase$(exp(i))) = exp(i), "CanonicalStatus lower " & exp(i)
        Check modStatus.CanonicalStatus(UCase$(exp(i))) = exp(i), "CanonicalStatus upper " & exp(i)
        Check modStatus.IsOfficialStatus("  " & exp(i) & "  "), "IsOfficialStatus trimmed " & exp(i)
        Check modStatus.CanonicalStatus("  " & exp(i) & " ") = exp(i), "CanonicalStatus trimmed " & exp(i)
    Next i
    For Each st In ExpectedClosed()
        Check modStatus.IsOfficialClosedStatus(st), "closed: " & st
        Check Not modStatus.IsOfficialOpenStatus(st), "closed is not open: " & st
        Check modStatus.IsOfficialClosedStatus(LCase$(st)), "closed lower: " & st
        Check modStatus.IsOfficialClosedStatus(UCase$(st)), "closed upper: " & st
    Next st
    For Each st In ExpectedOpen()
        Check modStatus.IsOfficialOpenStatus(st), "open: " & st
        Check Not modStatus.IsOfficialClosedStatus(st), "open is not closed: " & st
        Check modStatus.IsOfficialOpenStatus(LCase$(st)), "open lower: " & st
        Check modStatus.IsOfficialOpenStatus(UCase$(st)), "open upper: " & st
    Next st
    Check modStatus.CanonicalStatus("absage") = "Absage", "CanonicalStatus absage"
    Check modStatus.CanonicalStatus("KEINE ANTWORT") = "Keine Antwort", "CanonicalStatus two words"
    Check modStatus.CanonicalStatus("zur" & umlautU & "ckgezogen") = "Zur" & umlautU & "ckgezogen", "CanonicalStatus umlaut"
    Check modStatus.CanonicalStatus("ZUR" & ChrW(220) & "CKGEZOGEN") = "Zur" & umlautU & "ckgezogen", "CanonicalStatus umlaut upper"

    ' trimming is done by modUtilities.CellText (Trim$): blanks only, not tabs
    Check Not modStatus.IsOfficialStatus("Entwurf" & vbTab), "trailing tab is not trimmed (blanks only)"

    ' --- invalid values ----------------------------------------------------------------
    Check Not modStatus.IsOfficialStatus("Unbekannt"), "unknown status rejected"
    Check Not modStatus.IsOfficialStatus("Entwurf2"), "near miss rejected"
    Check Not modStatus.IsOfficialStatus("Entwur"), "prefix rejected"
    Check Not modStatus.IsOfficialStatus("Keine  Antwort"), "double blank inside rejected"
    Check Not modStatus.IsOfficialStatus("Zuruckgezogen"), "umlaut missing rejected"
    Check Not modStatus.IsOfficialStatus(""), "empty string rejected"
    Check Not modStatus.IsOfficialStatus("   "), "blank rejected"
    Check Not modStatus.IsOfficialStatus(Empty), "Empty rejected"
    Check Not modStatus.IsOfficialStatus(Null), "Null rejected"
    Check Not modStatus.IsOfficialStatus(42), "number rejected"
    Check Not modStatus.IsOfficialStatus(Array("Entwurf")), "array rejected"
    Check Not modStatus.IsOfficialStatus(CVErr(2042)), "error value rejected"
    Check modStatus.CanonicalStatus("Unbekannt") = "", "CanonicalStatus unknown -> empty"
    Check modStatus.CanonicalStatus("") = "", "CanonicalStatus empty"
    Check modStatus.CanonicalStatus(Null) = "", "CanonicalStatus Null"
    Check modStatus.CanonicalStatus(Empty) = "", "CanonicalStatus Empty"
    Check modStatus.CanonicalStatus(Array("Entwurf")) = "", "CanonicalStatus array"
    ' unknown status is neither open nor closed
    Check Not modStatus.IsOfficialClosedStatus("Unbekannt"), "unknown is not closed"
    Check Not modStatus.IsOfficialOpenStatus("Unbekannt"), "unknown is not open"
    Check Not modStatus.IsOfficialClosedStatus(""), "empty is not closed"
    Check Not modStatus.IsOfficialOpenStatus(""), "empty is not open"
    Check Not modStatus.IsOfficialClosedStatus(Null), "Null is not closed"
    Check Not modStatus.IsOfficialOpenStatus(Null), "Null is not open"

    ' --- Entwurf and the decision statuses -------------------------------------------
    Check modStatus.IsDraftStatus("Entwurf"), "IsDraftStatus"
    Check modStatus.IsDraftStatus("ENTWURF"), "IsDraftStatus upper"
    Check modStatus.IsDraftStatus(" entwurf "), "IsDraftStatus trimmed lower"
    Check Not modStatus.IsDraftStatus("Beworben"), "Beworben is not draft"
    Check Not modStatus.IsDraftStatus(""), "empty is not draft"
    Check Not modStatus.IsDraftStatus(Null), "Null is not draft"
    Check Not modStatus.IsDraftStatus("Entwurf2"), "Entwurf2 is not draft"
    Check modStatus.IsOfficialOpenStatus("Entwurf"), "Entwurf is open"
    Check Not modStatus.IsOfficialClosedStatus("Entwurf"), "Entwurf is not closed"
    Check modStatus.IsDecisionStatus("Zusage"), "Zusage is decision"
    Check modStatus.IsDecisionStatus("absage"), "absage is decision"
    Check Not modStatus.IsDecisionStatus("Zur" & umlautU & "ckgezogen"), "Zurueckgezogen is not decision"
    Check Not modStatus.IsDecisionStatus("Keine Antwort"), "Keine Antwort is not decision"
    Check Not modStatus.IsDecisionStatus("Beworben"), "Beworben is not decision"
    Check Not modStatus.IsDecisionStatus(""), "empty is not decision"
    Check modStatus.InitialStatusFor(True) = "Beworben", "initial status with date"
    Check modStatus.InitialStatusFor(False) = "Entwurf", "initial status without date"

    ' --- modApplications keeps its behaviour, now fed by modStatus -----------------------
    Check SameList(modApplications.DefaultStatuses(), exp), "DefaultStatuses = expected list and order"
    Check SameList(modApplications.DefaultStatuses(), modStatus.OfficialStatuses()), "DefaultStatuses = OfficialStatuses"
    Check SameList(modApplications.DefaultClosedStatuses(), ExpectedClosed()), "DefaultClosedStatuses = expected"
    Check SameList(modApplications.DefaultClosedStatuses(), modStatus.OfficialClosedStatuses()), _
          "DefaultClosedStatuses = OfficialClosedStatuses"
    Check modApplications.APP_DEFAULT_STATUS = "Beworben", "APP_DEFAULT_STATUS unchanged"
    Check modApplications.IsClosedStatusIn("absage", modApplications.DefaultClosedStatuses()), "IsClosedStatusIn Absage"
    Check Not modApplications.IsClosedStatusIn("Beworben", modApplications.DefaultClosedStatuses()), "IsClosedStatusIn Beworben"
    Check Not modApplications.IsClosedStatusIn("Entwurf", modApplications.DefaultClosedStatuses()), "IsClosedStatusIn Entwurf"
    For Each st In exp
        Check modApplications.IsClosedStatusIn(CStr(st), modApplications.DefaultClosedStatuses()) = _
              modStatus.IsOfficialClosedStatus(st), "closed lists agree: " & st
    Next st

    ' --- modValidation: status checks behave as before ---------------------------------------
    ' draft without application date is valid
    rec = BaseRecord()
    rec(modApplications.APP_COL_STATUS) = "Entwurf"
    Check Problems(rec) = "", "valid: Entwurf without date: " & Problems(rec)
    rec(modApplications.APP_COL_STATUS) = "entwurf"
    Check Problems(rec) = "", "valid: entwurf (lower case) without date"
    ' every non-draft status needs an application date
    For Each st In exp
        If Not modStatus.IsDraftStatus(st) Then
            rec = BaseRecord()
            rec(modApplications.APP_COL_STATUS) = st
            Check InStr(Problems(rec), "Bewerbungsdatum fehlt") > 0, "date required for " & st
            rec(modApplications.APP_COL_APPDATE) = DateSerial(2026, 12, 7)
            Check Problems(rec) = "", "valid with date: " & st & " " & Problems(rec)
        End If
    Next st
    ' the message still names the draft status
    rec = BaseRecord()
    rec(modApplications.APP_COL_STATUS) = "Beworben"
    Check InStr(Problems(rec), "Entwurf") > 0, "message names Entwurf"
    ' unknown or missing status
    rec = BaseRecord()
    rec(modApplications.APP_COL_STATUS) = "Unbekannt"
    rec(modApplications.APP_COL_APPDATE) = DateSerial(2026, 12, 7)
    Check InStr(Problems(rec), "Status ist nicht in der Liste: Unbekannt") > 0, "unknown status rejected by validation"
    rec = BaseRecord()
    Check InStr(Problems(rec), "Status fehlt") > 0, "missing status rejected by validation"
    ' a custom list from the sheet "Listen" is still honoured by the validation
    rec = BaseRecord()
    rec(modApplications.APP_COL_STATUS) = "Eigener Status"
    rec(modApplications.APP_COL_APPDATE) = DateSerial(2026, 12, 7)
    Check modValidation.ValidateApplicationRecord(rec, Array("Eigener Status", "Entwurf"), _
          modApplications.DefaultSources(), modApplications.DefaultPriorities()) = "", _
          "custom status list still accepted"
    ' validation with an explicit list keeps draft semantics
    rec = BaseRecord()
    rec(modApplications.APP_COL_STATUS) = "Entwurf"
    Check modValidation.ValidateApplicationRecord(rec, Array("Entwurf"), _
          modApplications.DefaultSources(), modApplications.DefaultPriorities()) = "", _
          "draft in custom list needs no date"
    Check modValidation.CanonicalListValue("zusage", modStatus.OfficialStatuses()) = "Zusage", _
          "CanonicalListValue with official list"

    TestStatusReport = Report()
End Function

' Worksheet-level checks of the status handling in modApplications.  Needs the
' sheets "Bewerbungen" and "Listen" (created by TESTS/test_status.py).  Not in
' CALLS.txt because it changes the workbook.
Public Function TestStatusSheetReport() As String
    Dim rec As Variant
    Dim id1 As String, id2 As String, id3 As String, id4 As String, msg As String
    Dim ws As Worksheet
    Dim rowNumber As Long
    m_Fails = "": m_Total = 0

    Check modUtilities.SheetExists("Bewerbungen"), "sheet Bewerbungen exists"
    Set ws = modUtilities.GetSheet("Bewerbungen")

    ' no status, no date -> Entwurf
    rec = modApplications.NewRecord()
    rec(modApplications.APP_COL_COMPANY) = "Firma A"
    rec(modApplications.APP_COL_PROFESSION) = "Beruf A"
    Check modApplications.AddApplication(rec, id1, msg), "add without status/date: " & msg
    rowNumber = modApplications.FindApplicationRow(ws, id1)
    Check rowNumber > 0, "row of draft found"
    Check modUtilities.CellText(ws.Cells(rowNumber, modApplications.APP_COL_STATUS).Value) = "Entwurf", _
          "no status, no date -> Entwurf"

    ' no status, with date -> Beworben
    rec = modApplications.NewRecord()
    rec(modApplications.APP_COL_COMPANY) = "Firma B"
    rec(modApplications.APP_COL_PROFESSION) = "Beruf B"
    rec(modApplications.APP_COL_APPDATE) = DateSerial(2026, 12, 7)
    Check modApplications.AddApplication(rec, id2, msg), "add with date: " & msg
    rowNumber = modApplications.FindApplicationRow(ws, id2)
    Check modUtilities.CellText(ws.Cells(rowNumber, modApplications.APP_COL_STATUS).Value) = "Beworben", _
          "no status, with date -> Beworben"

    ' status in lower case is stored in the official spelling
    rec = modApplications.NewRecord()
    rec(modApplications.APP_COL_COMPANY) = "Firma C"
    rec(modApplications.APP_COL_PROFESSION) = "Beruf C"
    rec(modApplications.APP_COL_APPDATE) = DateSerial(2026, 12, 7)
    rec(modApplications.APP_COL_STATUS) = "zur" & ChrW(252) & "ckgezogen"
    Check modApplications.AddApplication(rec, id3, msg), "add with lower-case status: " & msg
    rowNumber = modApplications.FindApplicationRow(ws, id3)
    Check modUtilities.CellText(ws.Cells(rowNumber, modApplications.APP_COL_STATUS).Value) = _
          "Zur" & ChrW(252) & "ckgezogen", "status stored canonical"

    ' unknown status is rejected and nothing is written
    rec = modApplications.NewRecord()
    rec(modApplications.APP_COL_COMPANY) = "Firma D"
    rec(modApplications.APP_COL_PROFESSION) = "Beruf D"
    rec(modApplications.APP_COL_APPDATE) = DateSerial(2026, 12, 7)
    rec(modApplications.APP_COL_STATUS) = "Unbekannt"
    Check Not modApplications.AddApplication(rec, id4, msg), "unknown status rejected"
    Check Len(id4) = 0, "no ID allocated for rejected status"
    Check InStr(msg, "Status ist nicht in der Liste") > 0, "message for rejected status: " & msg
    Check modApplications.FindApplicationRow(ws, "B-0004") = 0, "nothing written for unknown status"

    ' SetApplicationStatus: draft cannot become Beworben without a date, Entwurf can stay
    Check Not modApplications.SetApplicationStatus(id1, "Beworben", msg), "draft -> Beworben needs a date"
    Check InStr(msg, "Entwurf") > 0, "message names Entwurf: " & msg
    Check modApplications.SetApplicationStatus(id1, "ENTWURF", msg), "draft -> ENTWURF allowed: " & msg
    Check Not modApplications.SetApplicationStatus(id1, "Unbekannt", msg), "unknown status rejected"
    Check InStr(msg, "nicht in der Liste") > 0, "message for unknown status: " & msg

    ' Zusage / Absage fill an empty response date, other statuses do not
    modUtilities.g_TodayOverride = DateSerial(2026, 12, 9)
    rowNumber = modApplications.FindApplicationRow(ws, id2)
    Check modApplications.SetApplicationStatus(id2, "probearbeit", msg), "-> Probearbeit: " & msg
    Check modUtilities.CellText(ws.Cells(rowNumber, modApplications.APP_COL_RESPONSE).Value) = "", _
          "Probearbeit leaves the response date empty"
    Check modUtilities.CellText(ws.Cells(rowNumber, modApplications.APP_COL_STATUS).Value) = "Probearbeit", _
          "status Probearbeit stored"
    Check modApplications.SetApplicationStatus(id2, "absage", msg), "-> absage: " & msg
    Check modUtilities.CellText(ws.Cells(rowNumber, modApplications.APP_COL_STATUS).Value) = "Absage", _
          "status Absage stored canonical"
    Check CLng(ws.Cells(rowNumber, modApplications.APP_COL_RESPONSE).Value) = CLng(DateSerial(2026, 12, 9)), _
          "Absage sets the response date to today"
    modUtilities.g_TodayOverride = 0

    ' PrepareNewApplicationRow writes the draft status
    rowNumber = modApplications.PrepareNewApplicationRow()
    Check rowNumber > 0, "PrepareNewApplicationRow"
    Check modUtilities.CellText(ws.Cells(rowNumber, modApplications.APP_COL_STATUS).Value) = "Entwurf", _
          "prepared row has status Entwurf"

    TestStatusSheetReport = Report()
End Function
