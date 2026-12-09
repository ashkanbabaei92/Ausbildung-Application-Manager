Attribute VB_Name = "modApplications"
Option Explicit
'===============================================================================
' modApplications - the applications database (sheet "Bewerbungen")
'
' Core functions (AddApplication, UpdateApplication, SetApplicationStatus,
' SearchApplications, ...) never show dialogs: they return True/False and a
' German message.  User-facing wrappers with dialogs are in modMain.
'
' Records are 1-based Variant arrays indexed with the APP_COL_* constants:
'   Empty  = "not specified"  (UpdateApplication keeps the stored value)
'   ""     = clear the field
' Dates may be Date values, serial numbers, German text (DD.MM.YYYY) or Jalali
' text (YYYY/MM/DD with year 1200-1600); they are always STORED as serial
' numbers so that sorting and date arithmetic work.
'===============================================================================

Public Const APP_COL_ID As Long = 1
Public Const APP_COL_COMPANY As Long = 2
Public Const APP_COL_PROFESSION As Long = 3
Public Const APP_COL_PLACE As Long = 4
Public Const APP_COL_SOURCE As Long = 5
Public Const APP_COL_URL As Long = 6
Public Const APP_COL_CONTACT As Long = 7
Public Const APP_COL_EMAIL As Long = 8
Public Const APP_COL_PHONE As Long = 9
Public Const APP_COL_STATUS As Long = 10
Public Const APP_COL_PRIORITY As Long = 11
Public Const APP_COL_DEADLINE As Long = 12
Public Const APP_COL_APPDATE As Long = 13
Public Const APP_COL_APPDATE_J As Long = 14      ' formula (Jalali text)
Public Const APP_COL_INTERVIEW As Long = 15
Public Const APP_COL_RESPONSE As Long = 16
Public Const APP_COL_SALARY As Long = 17
Public Const APP_COL_START As Long = 18
Public Const APP_COL_NOTES As Long = 19
Public Const APP_COL_CREATED As Long = 20
Public Const APP_COL_MODIFIED As Long = 21
Public Const APP_COL_COUNT As Long = 21

Public Const APP_ID_PREFIX As String = "B"

'-------------------------------------------------------------------------------
' Static definitions
'-------------------------------------------------------------------------------

Public Function AppHeaders() As Variant
    AppHeaders = Array("ID", "Firma", "Ausbildungsberuf", "Ort", "Quelle", "Stellenlink", _
        "Ansprechpartner", "E-Mail", "Telefon", "Status", "Priorit" & ChrW(228) & "t", _
        "Bewerbungsfrist", "Bewerbungsdatum", "Bewerbungsdatum (persisch)", _
        "Vorstellungsgespr" & ChrW(228) & "ch", "Antwortdatum", _
        "Verg" & ChrW(252) & "tung (" & ChrW(8364) & "/Monat)", "Ausbildungsbeginn", _
        "Notizen", "Erstellt am", "Ge" & ChrW(228) & "ndert am")
End Function

' Status of a new application that has an application date.  A function instead of
' a Const: a Const that refers to another module's constant does not compile in
' LibreOffice Basic.  Callers write APP_DEFAULT_STATUS exactly as before.
Public Function APP_DEFAULT_STATUS() As String
    APP_DEFAULT_STATUS = modStatus.STATUS_APPLIED
End Function

' The built-in status lists are owned by modStatus (official spelling and order).
Public Function DefaultStatuses() As Variant
    DefaultStatuses = modStatus.OfficialStatuses()
End Function

Public Function DefaultClosedStatuses() As Variant
    DefaultClosedStatuses = modStatus.OfficialClosedStatuses()
End Function

Public Function DefaultSources() As Variant
    DefaultSources = Array("Jobb" & ChrW(246) & "rse", "Bundesagentur f" & ChrW(252) & "r Arbeit", _
        "Firmenwebsite", "Ausbildungsmesse", "Empfehlung", "Praktikum", "Initiativbewerbung", "Sonstiges")
End Function

Public Function DefaultPriorities() As Variant
    DefaultPriorities = Array("Hoch", "Mittel", "Niedrig")
End Function

Public Function GetStatuses() As Variant
    GetStatuses = modUtilities.GetListValues(modUtilities.LIST_COL_STATUS, DefaultStatuses())
End Function

Public Function GetClosedStatuses() As Variant
    GetClosedStatuses = modUtilities.GetListValues(modUtilities.LIST_COL_CLOSED, DefaultClosedStatuses())
End Function

Public Function GetSources() As Variant
    GetSources = modUtilities.GetListValues(modUtilities.LIST_COL_SOURCE, DefaultSources())
End Function

Public Function GetPriorities() As Variant
    GetPriorities = modUtilities.GetListValues(modUtilities.LIST_COL_PRIORITY, DefaultPriorities())
End Function

' True if the status closes an application (no follow-ups, no open tasks).
Public Function IsClosedStatus(ByVal status As String) As Boolean
    IsClosedStatus = modUtilities.InList(status, GetClosedStatuses())
End Function

' Same, with a pre-loaded list (fast for loops over many rows).
Public Function IsClosedStatusIn(ByVal status As String, ByVal closedList As Variant) As Boolean
    IsClosedStatusIn = modUtilities.InList(status, closedList)
End Function

'-------------------------------------------------------------------------------
' Records
'-------------------------------------------------------------------------------

Public Function NewRecord() As Variant
    Dim r() As Variant
    ReDim r(1 To APP_COL_COUNT)
    NewRecord = r
End Function

Public Function ReadApplicationRecord(ByVal ws As Worksheet, ByVal rowNumber As Long) As Variant
    Dim r() As Variant
    Dim c As Long
    ReDim r(1 To APP_COL_COUNT)
    For c = 1 To APP_COL_COUNT
        r(c) = ws.Cells(rowNumber, c).Value
    Next c
    ReadApplicationRecord = r
End Function

' Row number of an application ID (0 if not found).
Public Function FindApplicationRow(ByVal ws As Worksheet, ByVal id As String) As Long
    Dim v As Variant
    Dim lastRow As Long, i As Long
    FindApplicationRow = 0
    lastRow = modUtilities.LastDataRow(ws)
    If lastRow < modUtilities.DATA_FIRST_ROW Then Exit Function
    v = modUtilities.ReadRows(ws, modUtilities.DATA_FIRST_ROW, lastRow, 1)
    If Not IsArray(v) Then Exit Function
    For i = 1 To UBound(v, 1)
        If StrComp(modUtilities.CellText(v(i, 1)), Trim$(id), vbTextCompare) = 0 Then
            FindApplicationRow = modUtilities.DATA_FIRST_ROW + i - 1
            Exit Function
        End If
    Next i
End Function

' Number of stored applications (rows with an ID).
Public Function CountApplications(ByVal ws As Worksheet) As Long
    Dim v As Variant
    Dim lastRow As Long, i As Long, n As Long
    lastRow = modUtilities.LastDataRow(ws)
    If lastRow < modUtilities.DATA_FIRST_ROW Then Exit Function
    v = modUtilities.ReadRows(ws, modUtilities.DATA_FIRST_ROW, lastRow, 1)
    If Not IsArray(v) Then Exit Function
    For i = 1 To UBound(v, 1)
        If Len(modUtilities.CellText(v(i, 1))) > 0 Then n = n + 1
    Next i
    CountApplications = n
End Function

' Row of an application with the same company/profession/place (0 if none).
' exceptRow: this row is ignored (used when editing).
Public Function FindDuplicateRow(ByVal ws As Worksheet, ByVal company As String, _
                                 ByVal profession As String, ByVal place As String, _
                                 Optional ByVal exceptRow As Long = 0) As Long
    Dim v As Variant
    Dim lastRow As Long, i As Long
    Dim key As String
    FindDuplicateRow = 0
    key = modValidation.DuplicateKey(company, profession, place)
    lastRow = modUtilities.LastDataRow(ws)
    If lastRow < modUtilities.DATA_FIRST_ROW Then Exit Function
    v = modUtilities.ReadRows(ws, modUtilities.DATA_FIRST_ROW, lastRow, APP_COL_PLACE)
    If Not IsArray(v) Then Exit Function
    For i = 1 To UBound(v, 1)
        If modUtilities.DATA_FIRST_ROW + i - 1 <> exceptRow Then
            If Len(modUtilities.CellText(v(i, 1))) > 0 Then
                If modValidation.DuplicateKey(modUtilities.CellText(v(i, APP_COL_COMPANY)), _
                        modUtilities.CellText(v(i, APP_COL_PROFESSION)), _
                        modUtilities.CellText(v(i, APP_COL_PLACE))) = key Then
                    FindDuplicateRow = modUtilities.DATA_FIRST_ROW + i - 1
                    Exit Function
                End If
            End If
        End If
    Next i
End Function

'-------------------------------------------------------------------------------
' Writing
'-------------------------------------------------------------------------------

Private Function StampNow() As Date
    If modUtilities.g_TodayOverride <> 0 Then
        StampNow = modUtilities.g_TodayOverride + TimeSerial(12, 0, 0)
    Else
        StampNow = Now
    End If
End Function

Private Function IsDateColumn(ByVal col As Long) As Boolean
    IsDateColumn = (col = APP_COL_DEADLINE Or col = APP_COL_APPDATE Or _
                    col = APP_COL_INTERVIEW Or col = APP_COL_RESPONSE Or col = APP_COL_START)
End Function

' Writes the user fields of rec into the row (ID, formula and stamps excluded).
' Fields that are Empty in rec are skipped.
Private Sub WriteFields(ByVal ws As Worksheet, ByVal rowNumber As Long, ByVal rec As Variant)
    Dim c As Long
    Dim d As Date, wasJ As Boolean
    Dim x As Double
    Dim t As String
    For c = APP_COL_COMPANY To APP_COL_START
        If c <> APP_COL_APPDATE_J Then
            If Not IsEmpty(rec(c)) Then
                t = modUtilities.CellText(rec(c))
                If Len(t) = 0 Then
                    ws.Cells(rowNumber, c).ClearContents
                ElseIf IsDateColumn(c) Then
                    If modValidation.ParseDateFlexible(rec(c), d, wasJ) Then
                        ws.Cells(rowNumber, c).NumberFormat = "DD.MM.YYYY"
                        ws.Cells(rowNumber, c).Value = CDbl(d)
                    End If
                ElseIf c = APP_COL_SALARY Then
                    If modValidation.ParseGermanNumber(rec(c), x) Then
                        ws.Cells(rowNumber, c).Value = x
                    End If
                ElseIf c = APP_COL_PHONE Then
                    ws.Cells(rowNumber, c).NumberFormat = "@"
                    ws.Cells(rowNumber, c).Value = t
                Else
                    ws.Cells(rowNumber, c).Value = modUtilities.SafeText(t)
                End If
            End If
        End If
    Next c
    If Not IsEmpty(rec(APP_COL_NOTES)) Then
        t = CStr(rec(APP_COL_NOTES))
        If Len(Trim$(t)) > 0 Then ws.Cells(rowNumber, APP_COL_NOTES).Value = modUtilities.SafeText(t)
    End If
End Sub

' Calculated column "Bewerbungsdatum (persisch)" - uses the worksheet function
' JalaliText (module modCalendarSheet).  FormulaR1C1 always takes English
' function names and "," separators, whatever the Excel language is.
' The formula text is a function so that tests can check exactly what is written.
Public Function JalaliFormulaR1C1() As String
    JalaliFormulaR1C1 = "=IF(RC[-1]="""","""",JalaliText(RC[-1]))"
End Function

Private Sub WriteJalaliFormula(ByVal ws As Worksheet, ByVal rowNumber As Long)
    ws.Cells(rowNumber, APP_COL_APPDATE_J).FormulaR1C1 = JalaliFormulaR1C1()
End Sub

' Replaces list values by their official spelling.
Private Sub Canonicalize(ByRef rec As Variant, ByVal statuses As Variant, _
                         ByVal sources As Variant, ByVal priorities As Variant)
    Dim s As String
    If Not IsEmpty(rec(APP_COL_STATUS)) Then
        s = modValidation.CanonicalListValue(rec(APP_COL_STATUS), statuses)
        If Len(s) > 0 Then rec(APP_COL_STATUS) = s
    End If
    If Not IsEmpty(rec(APP_COL_SOURCE)) Then
        s = modValidation.CanonicalListValue(rec(APP_COL_SOURCE), sources)
        If Len(s) > 0 Then rec(APP_COL_SOURCE) = s
    End If
    If Not IsEmpty(rec(APP_COL_PRIORITY)) Then
        s = modValidation.CanonicalListValue(rec(APP_COL_PRIORITY), priorities)
        If Len(s) > 0 Then rec(APP_COL_PRIORITY) = s
    End If
End Sub

' Allocates a new ID, taking all existing IDs and the stored counter into account.
Private Function ReserveApplicationId(ByVal ws As Worksheet) As String
    Dim v As Variant
    Dim lastRow As Long
    lastRow = modUtilities.LastDataRow(ws)
    If lastRow >= modUtilities.DATA_FIRST_ROW Then
        v = modUtilities.ReadRows(ws, modUtilities.DATA_FIRST_ROW, lastRow, 1)
    End If
    ReserveApplicationId = modUtilities.ReserveId(APP_ID_PREFIX, modUtilities.LIST_COUNTER_APP_ROW, v)
End Function

' Adds an application.  Returns True and the new ID on success; otherwise False
' and a German message (nothing is written).
Public Function AddApplication(ByVal rec As Variant, ByRef newId As String, _
                               ByRef message As String, _
                               Optional ByVal allowDuplicate As Boolean = False) As Boolean
    Dim ws As Worksheet
    Dim r As Variant
    Dim statuses As Variant, sources As Variant, priorities As Variant
    Dim problems As String
    Dim dupRow As Long, rowNumber As Long
    Dim c As Long

    AddApplication = False
    newId = ""
    message = ""
    Set ws = modUtilities.GetSheet(modUtilities.SH_APPLICATIONS)
    If ws Is Nothing Then
        message = "Das Tabellenblatt """ & modUtilities.SH_APPLICATIONS & """ fehlt. Bitte zuerst das Setup ausf" & ChrW(252) & "hren."
        Exit Function
    End If
    If Not IsArray(rec) Then
        message = "Interner Fehler: kein Datensatz " & ChrW(252) & "bergeben."
        Exit Function
    End If

    r = NewRecord()
    For c = 1 To APP_COL_COUNT
        r(c) = rec(c)
    Next c
    statuses = GetStatuses()
    sources = GetSources()
    priorities = GetPriorities()
    If Len(modUtilities.CellText(r(APP_COL_STATUS))) = 0 Then
        r(APP_COL_STATUS) = modStatus.InitialStatusFor(Len(modUtilities.CellText(r(APP_COL_APPDATE))) > 0)
    End If
    Canonicalize r, statuses, sources, priorities

    problems = modValidation.ValidateApplicationRecord(r, statuses, sources, priorities)
    If Len(problems) > 0 Then
        message = "Die Bewerbung wurde nicht gespeichert:" & vbLf & problems
        Exit Function
    End If

    If Not allowDuplicate Then
        dupRow = FindDuplicateRow(ws, modUtilities.CellText(r(APP_COL_COMPANY)), _
                                  modUtilities.CellText(r(APP_COL_PROFESSION)), _
                                  modUtilities.CellText(r(APP_COL_PLACE)))
        If dupRow > 0 Then
            message = "Doppelter Eintrag: " & modUtilities.CellText(ws.Cells(dupRow, APP_COL_ID).Value) & _
                      " (" & modUtilities.CellText(ws.Cells(dupRow, APP_COL_COMPANY).Value) & ", " & _
                      modUtilities.CellText(ws.Cells(dupRow, APP_COL_PROFESSION).Value) & ", " & _
                      modUtilities.CellText(ws.Cells(dupRow, APP_COL_PLACE).Value) & _
                      ") existiert bereits in Zeile " & dupRow & "."
            Exit Function
        End If
    End If

    newId = ReserveApplicationId(ws)
    rowNumber = modUtilities.AppendRow(ws, modUtilities.TBL_APPLICATIONS, APP_COL_COUNT)
    ws.Cells(rowNumber, APP_COL_ID).NumberFormat = "@"
    ws.Cells(rowNumber, APP_COL_ID).Value = newId
    WriteFields ws, rowNumber, r
    WriteJalaliFormula ws, rowNumber
    ws.Cells(rowNumber, APP_COL_CREATED).NumberFormat = "DD.MM.YYYY HH:MM"
    ws.Cells(rowNumber, APP_COL_CREATED).Value = CDbl(StampNow())
    ws.Cells(rowNumber, APP_COL_MODIFIED).NumberFormat = "DD.MM.YYYY HH:MM"
    ws.Cells(rowNumber, APP_COL_MODIFIED).Value = CDbl(StampNow())
    message = "Bewerbung " & newId & " wurde gespeichert (Zeile " & rowNumber & ")."
    AddApplication = True
End Function

' Changes fields of an existing application.  Fields that are Empty in rec stay
' unchanged.  The resulting record is validated completely before writing.
Public Function UpdateApplication(ByVal id As String, ByVal rec As Variant, _
                                  ByRef message As String, _
                                  Optional ByVal allowDuplicate As Boolean = False) As Boolean
    Dim ws As Worksheet
    Dim rowNumber As Long, dupRow As Long, c As Long
    Dim merged As Variant
    Dim statuses As Variant, sources As Variant, priorities As Variant
    Dim problems As String

    UpdateApplication = False
    message = ""
    Set ws = modUtilities.GetSheet(modUtilities.SH_APPLICATIONS)
    If ws Is Nothing Then
        message = "Das Tabellenblatt """ & modUtilities.SH_APPLICATIONS & """ fehlt."
        Exit Function
    End If
    rowNumber = FindApplicationRow(ws, id)
    If rowNumber = 0 Then
        message = "Bewerbung " & id & " wurde nicht gefunden."
        Exit Function
    End If

    merged = ReadApplicationRecord(ws, rowNumber)
    For c = APP_COL_COMPANY To APP_COL_START
        If c <> APP_COL_APPDATE_J Then
            If Not IsEmpty(rec(c)) Then merged(c) = rec(c)
        End If
    Next c
    If Not IsEmpty(rec(APP_COL_NOTES)) Then merged(APP_COL_NOTES) = rec(APP_COL_NOTES)

    statuses = GetStatuses()
    sources = GetSources()
    priorities = GetPriorities()
    Canonicalize merged, statuses, sources, priorities
    problems = modValidation.ValidateApplicationRecord(merged, statuses, sources, priorities)
    If Len(problems) > 0 Then
        message = "Die " & ChrW(196) & "nderung an " & id & " wurde nicht gespeichert:" & vbLf & problems
        Exit Function
    End If
    If Not allowDuplicate Then
        dupRow = FindDuplicateRow(ws, modUtilities.CellText(merged(APP_COL_COMPANY)), _
                                  modUtilities.CellText(merged(APP_COL_PROFESSION)), _
                                  modUtilities.CellText(merged(APP_COL_PLACE)), rowNumber)
        If dupRow > 0 Then
            message = "Doppelter Eintrag: Firma, Beruf und Ort entsprechen " & _
                      modUtilities.CellText(ws.Cells(dupRow, APP_COL_ID).Value) & " (Zeile " & dupRow & ")."
            Exit Function
        End If
    End If

    Canonicalize rec, statuses, sources, priorities
    WriteFields ws, rowNumber, rec
    WriteJalaliFormula ws, rowNumber
    ws.Cells(rowNumber, APP_COL_MODIFIED).NumberFormat = "DD.MM.YYYY HH:MM"
    ws.Cells(rowNumber, APP_COL_MODIFIED).Value = CDbl(StampNow())
    message = "Bewerbung " & id & " wurde aktualisiert."
    UpdateApplication = True
End Function

' Sets the status.  For "Zusage"/"Absage" an empty response date is set to today.
Public Function SetApplicationStatus(ByVal id As String, ByVal newStatus As String, _
                                     ByRef message As String) As Boolean
    Dim ws As Worksheet
    Dim rowNumber As Long
    Dim canon As String
    Dim rec As Variant
    Dim ok As Boolean

    SetApplicationStatus = False
    message = ""
    Set ws = modUtilities.GetSheet(modUtilities.SH_APPLICATIONS)
    If ws Is Nothing Then
        message = "Das Tabellenblatt """ & modUtilities.SH_APPLICATIONS & """ fehlt."
        Exit Function
    End If
    rowNumber = FindApplicationRow(ws, id)
    If rowNumber = 0 Then
        message = "Bewerbung " & id & " wurde nicht gefunden."
        Exit Function
    End If
    canon = modValidation.CanonicalListValue(newStatus, GetStatuses())
    If Len(canon) = 0 Then
        message = "Der Status """ & newStatus & """ ist nicht in der Liste."
        Exit Function
    End If
    If Len(modUtilities.CellText(ws.Cells(rowNumber, APP_COL_APPDATE).Value)) = 0 _
       And Not modStatus.IsDraftStatus(canon) Then
        message = "Bitte zuerst ein Bewerbungsdatum eintragen (nur der Status """ & modStatus.STATUS_DRAFT & """ geht ohne)."
        Exit Function
    End If
    rec = NewRecord()
    rec(APP_COL_STATUS) = canon
    If modStatus.IsDecisionStatus(canon) Then
        If Len(modUtilities.CellText(ws.Cells(rowNumber, APP_COL_RESPONSE).Value)) = 0 Then
            rec(APP_COL_RESPONSE) = CDbl(modUtilities.TodayDate())
        End If
    End If
    ok = UpdateApplication(id, rec, message, True)
    If ok Then message = "Status von " & id & " ist jetzt """ & canon & """."
    SetApplicationStatus = ok
End Function

'-------------------------------------------------------------------------------
' Search
'-------------------------------------------------------------------------------

' Returns the sheet row numbers (Variant array of Long) of all applications whose
' ID, company, profession, place, contact, e-mail, source or notes contain the
' text (case-insensitive).  statusFilter "" = any status.  Empty if none.
Public Function SearchApplications(ByVal ws As Worksheet, ByVal searchText As String, _
                                   Optional ByVal statusFilter As String = "") As Variant
    Dim v As Variant
    Dim lastRow As Long, i As Long, n As Long
    Dim hits() As Long
    Dim needle As String, hay As String
    SearchApplications = Empty
    lastRow = modUtilities.LastDataRow(ws)
    If lastRow < modUtilities.DATA_FIRST_ROW Then Exit Function
    v = modUtilities.ReadRows(ws, modUtilities.DATA_FIRST_ROW, lastRow, APP_COL_COUNT)
    If Not IsArray(v) Then Exit Function
    needle = LCase$(Trim$(searchText))
    ReDim hits(1 To UBound(v, 1))
    For i = 1 To UBound(v, 1)
        If Len(modUtilities.CellText(v(i, APP_COL_ID))) > 0 Then
            If Len(statusFilter) = 0 Or _
               StrComp(modUtilities.CellText(v(i, APP_COL_STATUS)), statusFilter, vbTextCompare) = 0 Then
                hay = LCase$(modUtilities.CellText(v(i, APP_COL_ID)) & "|" & _
                    modUtilities.CellText(v(i, APP_COL_COMPANY)) & "|" & _
                    modUtilities.CellText(v(i, APP_COL_PROFESSION)) & "|" & _
                    modUtilities.CellText(v(i, APP_COL_PLACE)) & "|" & _
                    modUtilities.CellText(v(i, APP_COL_CONTACT)) & "|" & _
                    modUtilities.CellText(v(i, APP_COL_EMAIL)) & "|" & _
                    modUtilities.CellText(v(i, APP_COL_SOURCE)) & "|" & _
                    modUtilities.CellText(v(i, APP_COL_NOTES)))
                If Len(needle) = 0 Or InStr(1, hay, needle, vbBinaryCompare) > 0 Then
                    n = n + 1
                    hits(n) = modUtilities.DATA_FIRST_ROW + i - 1
                End If
            End If
        End If
    Next i
    If n = 0 Then Exit Function
    ReDim Preserve hits(1 To n)
    SearchApplications = hits
End Function

'-------------------------------------------------------------------------------
' Preparing a new row (used by PrepareNewApplication)
'-------------------------------------------------------------------------------

' Appends a row with a reserved ID, the draft status (modStatus) and the stamps.  Returns the
' row number, or 0 if the sheet is missing.
Public Function PrepareNewApplicationRow() As Long
    Dim ws As Worksheet
    Dim rowNumber As Long
    Dim id As String
    Set ws = modUtilities.GetSheet(modUtilities.SH_APPLICATIONS)
    If ws Is Nothing Then Exit Function
    id = ReserveApplicationId(ws)
    rowNumber = modUtilities.AppendRow(ws, modUtilities.TBL_APPLICATIONS, APP_COL_COUNT)
    ws.Cells(rowNumber, APP_COL_ID).NumberFormat = "@"
    ws.Cells(rowNumber, APP_COL_ID).Value = id
    ws.Cells(rowNumber, APP_COL_STATUS).Value = modStatus.STATUS_DRAFT
    ws.Cells(rowNumber, APP_COL_PHONE).NumberFormat = "@"
    WriteJalaliFormula ws, rowNumber
    ws.Cells(rowNumber, APP_COL_CREATED).NumberFormat = "DD.MM.YYYY HH:MM"
    ws.Cells(rowNumber, APP_COL_CREATED).Value = CDbl(StampNow())
    ws.Cells(rowNumber, APP_COL_MODIFIED).NumberFormat = "DD.MM.YYYY HH:MM"
    ws.Cells(rowNumber, APP_COL_MODIFIED).Value = CDbl(StampNow())
    PrepareNewApplicationRow = rowNumber
End Function
