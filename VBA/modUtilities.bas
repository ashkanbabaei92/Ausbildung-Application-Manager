Attribute VB_Name = "modUtilities"
Option Explicit
'===============================================================================
' modUtilities - shared helpers (sheets, headers, IDs, dates, formatting, UI)
'
' Design rules used by all modules of this project:
'   * Logic that can be expressed on plain values/arrays is kept free of
'     worksheet access ("pure") so that it can be unit-tested.
'   * Excel-only features (ListObjects, Names, Validation, ...) are wrapped in
'     functions that return False instead of raising, so setup can report
'     problems instead of crashing.
'   * User dialogs go through ShowMessage/AskYesNo so that tests can run
'     silently (g_Silent = True).
'   * Data sheets use: title in row 1, hint in row 2, header row 4, data from
'     row 5 (see DATA_HDR_ROW).
'===============================================================================

Public Const APP_VERSION As String = "0.2.0"
Public Const APP_TITLE As String = "Ausbildungs-Bewerbungsmanager"

' Worksheet names (ASCII only, fixed)
Public Const SH_DASHBOARD As String = "Dashboard"
Public Const SH_APPLICATIONS As String = "Bewerbungen"
Public Const SH_FOLLOWUPS As String = "Follow-ups"
Public Const SH_DOCUMENTS As String = "Dokumente"
Public Const SH_ARCHIVE As String = "Dokumentenarchiv"
Public Const SH_REPORTS As String = "Auswertung"
Public Const SH_LISTS As String = "Listen"
Public Const SH_CALENDAR As String = "Kalender"

' Table (ListObject) names
Public Const TBL_APPLICATIONS As String = "tblBewerbungen"
Public Const TBL_FOLLOWUPS As String = "tblFollowUps"
Public Const TBL_DOCUMENTS As String = "tblDokumente"
Public Const TBL_ARCHIVE As String = "tblArchiv"

' Layout of data sheets
Public Const DATA_HDR_ROW As Long = 4
Public Const DATA_FIRST_ROW As Long = 5
Public Const DATA_MAX_ROWS As Long = 3000     ' validation / formatting range

' Layout of the sheet "Listen" (row 4 = headers, values from row 5)
Public Const LIST_FIRST_ROW As Long = 5
Public Const LIST_MAX_ITEMS As Long = 50
Public Const LIST_COL_STATUS As Long = 1
Public Const LIST_COL_CLOSED As Long = 2
Public Const LIST_COL_SOURCE As Long = 3
Public Const LIST_COL_PRIORITY As Long = 4
Public Const LIST_COL_DOCTYPE As Long = 5
Public Const LIST_COL_DOCSTATUS As Long = 6
Public Const LIST_COL_YESNO As Long = 7
Public Const LIST_COL_CHANNEL As Long = 8
' Technical counters (never re-use an ID, even after rows were deleted)
Public Const LIST_COUNTER_COL As Long = 12     ' column L
Public Const LIST_COUNTER_APP_ROW As Long = 5
Public Const LIST_COUNTER_DOC_ROW As Long = 6

' Test hooks -------------------------------------------------------------------
Public g_Silent As Boolean            ' True = no dialogs (used by tests)
Public g_SilentAnswer As Boolean      ' answer returned by AskYesNo when silent
Public g_LastMessage As String        ' last text passed to ShowMessage
Public g_TodayOverride As Date        ' 0 = use the system date

Private m_FastDepth As Long
Private m_PrevScreen As Boolean
Private m_PrevCalc As Long
Private m_PrevEvents As Boolean

'-------------------------------------------------------------------------------
' Messages and error handling
'-------------------------------------------------------------------------------

' Shows a message box (or records the text when g_Silent is True).
Public Function ShowMessage(ByVal text As String, _
                            Optional ByVal style As Long = 64, _
                            Optional ByVal title As String = "") As Long
    ' style default 64 = vbInformation (a literal keeps LibreOffice's compiler happy)
    g_LastMessage = text
    If g_Silent Then
        ShowMessage = vbOK
        Exit Function
    End If
    If Len(title) = 0 Then title = APP_TITLE
    ShowMessage = MsgBox(text, style, title)
End Function

' Yes/No question.  Returns g_SilentAnswer in silent mode.
Public Function AskYesNo(ByVal text As String, Optional ByVal title As String = "") As Boolean
    g_LastMessage = text
    If g_Silent Then
        AskYesNo = g_SilentAnswer
        Exit Function
    End If
    If Len(title) = 0 Then title = APP_TITLE
    AskYesNo = (MsgBox(text, vbYesNo + vbQuestion, title) = vbYes)
End Function

' Central error reporter.  Call as: ReportError "modX.Proc", Err.Number, Err.Description
Public Sub ReportError(ByVal procName As String, ByVal errNumber As Long, _
                       ByVal errDescription As String)
    Dim msg As String
    msg = "Fehler in " & procName & " (Nr. " & errNumber & "):" & vbLf & errDescription
    Debug.Print msg
    Call ShowMessage(msg, vbExclamation, APP_TITLE & " - Fehler")
End Sub

'-------------------------------------------------------------------------------
' Time
'-------------------------------------------------------------------------------

' Today's date (can be overridden for tests with g_TodayOverride).
Public Function TodayDate() As Date
    If g_TodayOverride <> 0 Then
        TodayDate = g_TodayOverride
    Else
        TodayDate = Date
    End If
End Function

'-------------------------------------------------------------------------------
' Fast mode (screen updating / calculation)
'-------------------------------------------------------------------------------

Public Sub BeginFastMode()
    On Error Resume Next
    If m_FastDepth = 0 Then
        m_PrevScreen = Application.ScreenUpdating
        m_PrevCalc = Application.Calculation
        m_PrevEvents = Application.EnableEvents
        Application.ScreenUpdating = False
        Application.Calculation = xlCalculationManual
        Application.EnableEvents = False
    End If
    m_FastDepth = m_FastDepth + 1
    If Err.Number <> 0 Then Err.Clear
    On Error GoTo 0
End Sub

Public Sub EndFastMode()
    On Error Resume Next
    If m_FastDepth > 0 Then m_FastDepth = m_FastDepth - 1
    If m_FastDepth = 0 Then
        Application.Calculation = m_PrevCalc
        Application.EnableEvents = m_PrevEvents
        Application.ScreenUpdating = m_PrevScreen
    End If
    If Err.Number <> 0 Then Err.Clear
    On Error GoTo 0
End Sub

'-------------------------------------------------------------------------------
' Worksheets
'-------------------------------------------------------------------------------

' Returns the worksheet with the given name or Nothing.
Public Function GetSheet(ByVal sheetName As String) As Worksheet
    Dim ws As Worksheet
    Set GetSheet = Nothing
    For Each ws In ThisWorkbook.Worksheets
        If StrComp(ws.Name, sheetName, vbTextCompare) = 0 Then
            Set GetSheet = ws
            Exit Function
        End If
    Next ws
End Function

Public Function SheetExists(ByVal sheetName As String) As Boolean
    SheetExists = Not (GetSheet(sheetName) Is Nothing)
End Function

' Returns an existing sheet or creates it at the end of the workbook.
Public Function GetOrCreateSheet(ByVal sheetName As String, ByRef created As Boolean) As Worksheet
    Dim ws As Worksheet
    created = False
    Set ws = GetSheet(sheetName)
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = sheetName
        created = True
    End If
    Set GetOrCreateSheet = ws
End Function

' Returns the table (ListObject) or Nothing.  Always late bound.
Public Function FindTable(ByVal ws As Worksheet, ByVal tableName As String) As Object
    Set FindTable = Nothing
    On Error Resume Next
    Set FindTable = ws.ListObjects(tableName)
    If Err.Number <> 0 Then
        Err.Clear
        Set FindTable = Nothing
    End If
    On Error GoTo 0
End Function

'-------------------------------------------------------------------------------
' Cells, rows, headers
'-------------------------------------------------------------------------------

' Safe text of a cell value (errors, Null, Empty -> "").  Result is trimmed.
Public Function CellText(ByVal v As Variant) As String
    If IsError(v) Then Exit Function
    If IsNull(v) Then Exit Function
    If IsEmpty(v) Then Exit Function
    If IsArray(v) Then Exit Function
    CellText = Trim$(CStr(v))
End Function

' Text that is safe to write into a cell: a leading = or @ would be
' interpreted as a formula, so an apostrophe is prepended.
Public Function SafeText(ByVal text As String) As String
    Dim t As String
    t = Trim$(text)
    If Len(t) > 0 Then
        Select Case Left$(t, 1)
            Case "=", "@"
                t = "'" & t
        End Select
    End If
    SafeText = t
End Function

' Column letter(s) of a column number (1 = A).
Public Function ColLetter(ByVal colNumber As Long) As String
    Dim n As Long, r As Long, s As String
    n = colNumber
    Do While n > 0
        r = (n - 1) Mod 26
        s = Chr$(65 + r) & s
        n = (n - 1) \ 26
    Loop
    ColLetter = s
End Function

' Quoted sheet reference for formulas, e.g. 'Follow-ups'!
Public Function SheetRef(ByVal sheetName As String) As String
    SheetRef = "'" & Replace(sheetName, "'", "''") & "'!"
End Function

' Last used row of a column (works with and without End(xlUp)).
Public Function LastUsedRow(ByVal ws As Worksheet, ByVal col As Long) As Long
    Dim r As Long, first As Long, lastR As Long
    Dim ur As Range
    r = 0
    On Error Resume Next
    r = ws.Cells(ws.Rows.Count, col).End(xlUp).Row
    If Err.Number <> 0 Then
        Err.Clear
        r = 0
    End If
    On Error GoTo 0
    If r = 0 Then
        Set ur = ws.UsedRange
        first = ur.Row
        lastR = ur.Row + ur.Rows.Count - 1
        r = lastR
        Do While r >= first
            If Len(CellText(ws.Cells(r, col).Value)) > 0 Then Exit Do
            r = r - 1
        Loop
        If r < first Then r = 0
    End If
    LastUsedRow = r
End Function

' Last row of a data sheet that contains an ID in column 1 (header row if none).
Public Function LastDataRow(ByVal ws As Worksheet) As Long
    Dim r As Long
    r = LastUsedRow(ws, 1)
    If r < DATA_HDR_ROW Then r = DATA_HDR_ROW
    LastDataRow = r
End Function

' True if the first colCount cells of the row are all empty (formulas that
' return "" count as empty).
Public Function RowIsEmpty(ByVal ws As Worksheet, ByVal rowNumber As Long, _
                           ByVal colCount As Long) As Boolean
    Dim c As Long
    RowIsEmpty = True
    For c = 1 To colCount
        If Len(CellText(ws.Cells(rowNumber, c).Value)) > 0 Then
            RowIsEmpty = False
            Exit Function
        End If
    Next c
End Function

' Reads the data rows firstRow..lastRow (columns 1..colCount) as a 2-D array.
' Returns Empty if there are no rows.  Result is always 1-based [row, col].
Public Function ReadRows(ByVal ws As Worksheet, ByVal firstRow As Long, _
                         ByVal lastRow As Long, ByVal colCount As Long) As Variant
    Dim v As Variant
    ReadRows = Empty
    If lastRow < firstRow Then Exit Function
    v = ws.Range(ws.Cells(firstRow, 1), ws.Cells(lastRow, colCount)).Value
    If Not IsArray(v) Then
        ' a single cell returns a scalar: wrap it into a 1x1 array
        Dim one(1 To 1, 1 To 1) As Variant
        one(1, 1) = v
        ReadRows = one
        Exit Function
    End If
    ReadRows = v
End Function

' Writes the header texts.  Return codes:
'   0 = headers written (row was empty)      1 = headers already identical
'   2 = row contains different texts -> nothing was changed (user data safe)
Public Function WriteHeadersIfEmpty(ByVal ws As Worksheet, ByVal hdrRow As Long, _
                                    ByVal headers As Variant) As Long
    Dim i As Long, n As Long, nonEmpty As Long, same As Long
    Dim lb As Long
    lb = LBound(headers)
    n = UBound(headers) - lb + 1
    For i = 1 To n
        If Len(CellText(ws.Cells(hdrRow, i).Value)) > 0 Then
            nonEmpty = nonEmpty + 1
            If StrComp(CellText(ws.Cells(hdrRow, i).Value), CStr(headers(lb + i - 1)), vbTextCompare) = 0 Then
                same = same + 1
            End If
        End If
    Next i
    If nonEmpty = 0 Then
        For i = 1 To n
            ws.Cells(hdrRow, i).Value = CStr(headers(lb + i - 1))
        Next i
        WriteHeadersIfEmpty = 0
    ElseIf same = n Then
        WriteHeadersIfEmpty = 1
    Else
        WriteHeadersIfEmpty = 2
    End If
End Function

'-------------------------------------------------------------------------------
' Tables, validation, names (Excel features that must never crash setup)
'-------------------------------------------------------------------------------

' Creates the table over header row + data if it does not exist yet.
Public Function EnsureTable(ByVal ws As Worksheet, ByVal tableName As String, _
                            ByVal colCount As Long) As Boolean
    Dim lo As Object
    Dim rng As Range
    Dim lastRow As Long
    EnsureTable = False
    Set lo = FindTable(ws, tableName)
    If Not lo Is Nothing Then
        EnsureTable = True
        Exit Function
    End If
    On Error GoTo Fail
    lastRow = LastUsedRow(ws, 1)
    If lastRow < DATA_FIRST_ROW Then lastRow = DATA_FIRST_ROW
    Set rng = ws.Range(ws.Cells(DATA_HDR_ROW, 1), ws.Cells(lastRow, colCount))
    Set lo = ws.ListObjects.Add(1, rng, , 1)      ' xlSrcRange, xlYes
    lo.Name = tableName
    lo.TableStyle = "TableStyleMedium2"
    EnsureTable = True
    Exit Function
Fail:
    EnsureTable = False
End Function

' Adds or replaces a workbook-level name.  False if not possible.
Public Function TryAddName(ByVal nameText As String, ByVal refersTo As String) As Boolean
    On Error GoTo Fail
    ThisWorkbook.Names.Add Name:=nameText, RefersTo:=refersTo
    TryAddName = True
    Exit Function
Fail:
    TryAddName = False
End Function

' Dropdown list validation.  source is "=lstName" or "a,b,c".
Public Function SetListValidation(ByVal rng As Range, ByVal source As String) As Boolean
    On Error GoTo Fail
    rng.Validation.Delete
    rng.Validation.Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, _
                       Operator:=xlBetween, Formula1:=source
    rng.Validation.IgnoreBlank = True
    rng.Validation.InCellDropdown = True
    rng.Validation.ErrorTitle = "Ung" & ChrW(252) & "ltiger Wert"
    rng.Validation.ErrorMessage = "Bitte einen Wert aus der Liste w" & ChrW(228) & "hlen."
    SetListValidation = True
    Exit Function
Fail:
    SetListValidation = False
End Function

' Date validation (serial numbers, year 2000-2100).
Public Function SetDateValidation(ByVal rng As Range) As Boolean
    On Error GoTo Fail
    rng.Validation.Delete
    rng.Validation.Add Type:=xlValidateDate, AlertStyle:=xlValidAlertStop, _
                       Operator:=xlBetween, Formula1:="36526", Formula2:="73415"
    rng.Validation.IgnoreBlank = True
    rng.Validation.ErrorTitle = "Ung" & ChrW(252) & "ltiges Datum"
    rng.Validation.ErrorMessage = "Bitte ein g" & ChrW(252) & "ltiges Datum eingeben (TT.MM.JJJJ)."
    SetDateValidation = True
    Exit Function
Fail:
    SetDateValidation = False
End Function

' Decimal validation between minValue and maxValue.
Public Function SetDecimalValidation(ByVal rng As Range, ByVal minValue As Double, _
                                     ByVal maxValue As Double) As Boolean
    On Error GoTo Fail
    rng.Validation.Delete
    rng.Validation.Add Type:=xlValidateDecimal, AlertStyle:=xlValidAlertStop, _
                       Operator:=xlBetween, Formula1:=Trim$(Str$(minValue)), _
                       Formula2:=Trim$(Str$(maxValue))
    rng.Validation.IgnoreBlank = True
    rng.Validation.ErrorTitle = "Ung" & ChrW(252) & "ltiger Betrag"
    rng.Validation.ErrorMessage = "Bitte eine Zahl zwischen " & Trim$(Str$(minValue)) & _
                                  " und " & Trim$(Str$(maxValue)) & " eingeben."
    SetDecimalValidation = True
    Exit Function
Fail:
    SetDecimalValidation = False
End Function

' Appends a row to a data sheet and returns the sheet row number.
' Re-uses the single empty row of a freshly created table.
Public Function AppendRow(ByVal ws As Worksheet, ByVal tableName As String, _
                          ByVal colCount As Long) As Long
    Dim lo As Object, lr As Object
    Dim r As Long
    Set lo = FindTable(ws, tableName)
    If Not lo Is Nothing Then
        On Error GoTo Fallback
        If lo.ListRows.Count = 1 Then
            If RowIsEmpty(ws, lo.DataBodyRange.Row, colCount) Then
                AppendRow = lo.DataBodyRange.Row
                Exit Function
            End If
        End If
        Set lr = lo.ListRows.Add
        AppendRow = lr.Range.Row
        Exit Function
    End If
Fallback:
    Err.Clear
    On Error GoTo 0
    r = LastDataRow(ws) + 1
    If r < DATA_FIRST_ROW Then r = DATA_FIRST_ROW
    AppendRow = r
End Function

' Removes all data rows below the header (table is kept, reduced to one row).
Public Sub ClearDataRows(ByVal ws As Worksheet, ByVal tableName As String, _
                         ByVal colCount As Long)
    Dim lo As Object
    Dim lastRow As Long
    lastRow = LastDataRow(ws)
    Set lo = FindTable(ws, tableName)
    If Not lo Is Nothing Then
        On Error Resume Next
        If lo.ListRows.Count > 1 Then
            ws.Range(ws.Cells(DATA_FIRST_ROW + 1, 1), ws.Cells(DATA_FIRST_ROW + lo.ListRows.Count - 1, colCount)).Delete Shift:=xlUp
        End If
        If Err.Number <> 0 Then Err.Clear
        On Error GoTo 0
    End If
    If lastRow >= DATA_FIRST_ROW Then
        ws.Range(ws.Cells(DATA_FIRST_ROW, 1), ws.Cells(lastRow, colCount)).ClearContents
    End If
End Sub

' Makes a table exactly nRows data rows tall (at least 1).  No-op without table.
Public Sub ResizeTable(ByVal ws As Worksheet, ByVal tableName As String, _
                       ByVal nRows As Long, ByVal colCount As Long)
    Dim lo As Object
    If nRows < 1 Then nRows = 1
    Set lo = FindTable(ws, tableName)
    If lo Is Nothing Then Exit Sub
    On Error Resume Next
    lo.Resize ws.Range(ws.Cells(DATA_HDR_ROW, 1), ws.Cells(DATA_HDR_ROW + nRows, colCount))
    If Err.Number <> 0 Then Err.Clear
    On Error GoTo 0
End Sub

'-------------------------------------------------------------------------------
' Lists (sheet "Listen")
'-------------------------------------------------------------------------------

' Values of a list column on the sheet "Listen" (blank cell ends the list).
' Falls back to defaults if the sheet or the list is missing.
Public Function GetListValues(ByVal listCol As Long, ByVal defaults As Variant) As Variant
    Dim ws As Worksheet
    Dim res() As String
    Dim r As Long, n As Long
    Dim t As String
    Set ws = GetSheet(SH_LISTS)
    If ws Is Nothing Then
        GetListValues = defaults
        Exit Function
    End If
    ReDim res(0 To LIST_MAX_ITEMS - 1)
    For r = LIST_FIRST_ROW To LIST_FIRST_ROW + LIST_MAX_ITEMS - 1
        t = CellText(ws.Cells(r, listCol).Value)
        If Len(t) = 0 Then Exit For
        res(n) = t
        n = n + 1
    Next r
    If n = 0 Then
        GetListValues = defaults
    Else
        ReDim Preserve res(0 To n - 1)
        GetListValues = res
    End If
End Function

' Case-insensitive membership test.  list may be an array or a range value.
Public Function InList(ByVal value As Variant, ByVal list As Variant) As Boolean
    Dim v As Variant
    Dim t As String
    t = CellText(value)
    InList = False
    If Len(t) = 0 Then Exit Function
    If Not IsArray(list) Then Exit Function
    For Each v In list
        If StrComp(CellText(v), t, vbTextCompare) = 0 Then
            InList = True
            Exit Function
        End If
    Next v
End Function

' Lower-case, trimmed, inner whitespace collapsed - used for duplicate checks.
Public Function NormalizeKey(ByVal text As String) As String
    Dim s As String
    s = LCase$(Trim$(text))
    s = Replace(s, vbTab, " ")
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    NormalizeKey = s
End Function

' True if the key exists in the collection.
Public Function CollHas(ByVal c As Collection, ByVal key As String) As Boolean
    Dim v As Variant
    On Error Resume Next
    v = c.Item(key)
    CollHas = (Err.Number = 0)
    Err.Clear
    On Error GoTo 0
End Function

'-------------------------------------------------------------------------------
' IDs
'-------------------------------------------------------------------------------

' FormatId("B", 7, 4) = "B-0007"
Public Function FormatId(ByVal prefix As String, ByVal n As Long, _
                         Optional ByVal width As Long = 4) As String
    Dim s As String
    s = Trim$(Str$(n))
    Do While Len(s) < width
        s = "0" & s
    Loop
    FormatId = prefix & "-" & s
End Function

' Number part of an ID with the given prefix, or -1 if it does not match.
Public Function ParseIdNumber(ByVal id As String, ByVal prefix As String) As Long
    Dim s As String, rest As String
    Dim i As Long
    ParseIdNumber = -1
    s = Trim$(id)
    If Len(s) <= Len(prefix) + 1 Then Exit Function
    If StrComp(Left$(s, Len(prefix) + 1), prefix & "-", vbTextCompare) <> 0 Then Exit Function
    rest = Mid$(s, Len(prefix) + 2)
    If Len(rest) > 9 Then Exit Function
    For i = 1 To Len(rest)
        If Mid$(rest, i, 1) < "0" Or Mid$(rest, i, 1) > "9" Then Exit Function
    Next i
    ParseIdNumber = CLng(rest)
End Function

' Highest numeric part among the IDs (0 if none).  values: scalar or array.
Public Function MaxIdNumber(ByVal prefix As String, ByVal values As Variant) As Long
    Dim v As Variant
    Dim n As Long, best As Long
    If Not IsArray(values) Then
        n = ParseIdNumber(CellText(values), prefix)
        If n > 0 Then MaxIdNumber = n
        Exit Function
    End If
    For Each v In values
        n = ParseIdNumber(CellText(v), prefix)
        If n > best Then best = n
    Next v
    MaxIdNumber = best
End Function

' Next free ID, e.g. NextId("B", ids) -> "B-0013".
Public Function NextId(ByVal prefix As String, ByVal values As Variant) As String
    NextId = FormatId(prefix, MaxIdNumber(prefix, values) + 1)
End Function

' Reserves the next ID: max(counter stored on sheet "Listen", highest existing
' number) + 1.  The counter is written back, so IDs of deleted rows are never
' issued again.  Works without the sheet "Listen" (then: highest existing + 1).
Public Function ReserveId(ByVal prefix As String, ByVal counterRow As Long, _
                          ByVal existingIds As Variant) As String
    Dim ws As Worksheet
    Dim cur As Long, mx As Long
    Dim cv As Variant
    mx = MaxIdNumber(prefix, existingIds)
    Set ws = GetSheet(SH_LISTS)
    If Not ws Is Nothing Then
        cv = ws.Cells(counterRow, LIST_COUNTER_COL).Value
        If Not IsEmpty(cv) And Not IsError(cv) Then
            If IsNumeric(cv) Then cur = CLng(cv)
        End If
    End If
    If mx > cur Then cur = mx
    cur = cur + 1
    If Not ws Is Nothing Then ws.Cells(counterRow, LIST_COUNTER_COL).Value = cur
    ReserveId = FormatId(prefix, cur)
End Function

'-------------------------------------------------------------------------------
' Dates
'-------------------------------------------------------------------------------

' Parses German date text: D.M.YYYY, DD.MM.YY, YYYY-MM-DD (also "/" and Persian
' digits).  Years 1900-2200.  Locale independent.
Public Function ParseGermanDate(ByVal text As String, ByRef d As Date) As Boolean
    Dim s As String
    Dim parts() As String
    Dim i As Long, j As Long
    Dim y As Long, m As Long, dd As Long
    ParseGermanDate = False
    d = 0
    s = Trim$(modCalendar.EnglishDigits(text))
    If Len(s) = 0 Then Exit Function
    s = Replace(s, "/", ".")
    s = Replace(s, "-", ".")
    s = Replace(s, " ", "")
    parts = Split(s, ".")
    If UBound(parts) - LBound(parts) <> 2 Then Exit Function
    For i = 0 To 2
        If Len(parts(i)) = 0 Or Len(parts(i)) > 4 Then Exit Function
        For j = 1 To Len(parts(i))
            If Mid$(parts(i), j, 1) < "0" Or Mid$(parts(i), j, 1) > "9" Then Exit Function
        Next j
    Next i
    If Len(parts(0)) = 4 Then
        If Len(parts(1)) > 2 Or Len(parts(2)) > 2 Then Exit Function
        y = CLng(parts(0)): m = CLng(parts(1)): dd = CLng(parts(2))
    Else
        If Len(parts(0)) > 2 Or Len(parts(1)) > 2 Then Exit Function
        dd = CLng(parts(0)): m = CLng(parts(1))
        If Len(parts(2)) = 2 Then
            y = 2000 + CLng(parts(2))
        ElseIf Len(parts(2)) = 4 Then
            y = CLng(parts(2))
        Else
            Exit Function
        End If
    End If
    If y < 1900 Or y > 2200 Then Exit Function
    If Not modCalendar.IsValidGregorianDate(y, m, dd) Then Exit Function
    d = DateSerial(y, m, dd)
    ParseGermanDate = True
End Function

' Converts a cell value (Date, serial number or German text) to a Date.
' Returns False for empty/invalid values.  Time parts are dropped.
Public Function ToDate(ByVal v As Variant, ByRef d As Date) As Boolean
    Dim dbl As Double
    ToDate = False
    d = 0
    If IsError(v) Then Exit Function
    If IsNull(v) Then Exit Function
    If IsEmpty(v) Then Exit Function
    If IsArray(v) Then Exit Function
    Select Case VarType(v)
        Case vbDate, vbDouble, vbSingle, vbLong, vbInteger, vbCurrency
            dbl = CDbl(v)
        Case vbString
            ToDate = ParseGermanDate(CStr(v), d)
            Exit Function
        Case Else
            Exit Function
    End Select
    If dbl < 1 Or dbl > 2958465# Then Exit Function
    d = CDate(Int(dbl))
    ToDate = True
End Function

' "07.12.2026" (locale independent).
Public Function FormatGermanDate(ByVal d As Date) As String
    FormatGermanDate = modCalendar.FormatGregorianFromDate(d, "DD.MM.YYYY")
End Function

' "07.12.2026 (1405/09/16)" - Gregorian with Jalali in brackets.
Public Function FormatDualDate(ByVal d As Date) As String
    Dim j As String
    j = modCalendar.FormatJalaliFromDate(d, "YYYY/MM/DD")
    If Len(j) = 0 Then
        FormatDualDate = FormatGermanDate(d)
    Else
        FormatDualDate = FormatGermanDate(d) & " (" & j & ")"
    End If
End Function

' Timestamp "2026-12-07 14:05" without locale dependence.
Public Function FormatTimestamp(ByVal t As Date) As String
    FormatTimestamp = modCalendar.FormatGregorianFromDate(t, "YYYY-MM-DD") & " " & _
                      Right$("0" & Trim$(Str$(Hour(t))), 2) & ":" & _
                      Right$("0" & Trim$(Str$(Minute(t))), 2)
End Function

'-------------------------------------------------------------------------------
' Formatting
'-------------------------------------------------------------------------------

' Named colour palette (RGB values).
Public Function PaletteColor(ByVal colorName As String) As Long
    Select Case LCase$(colorName)
        Case "primary":   PaletteColor = RGB(31, 78, 121)
        Case "primarylight": PaletteColor = RGB(221, 235, 247)
        Case "white":     PaletteColor = RGB(255, 255, 255)
        Case "red":       PaletteColor = RGB(255, 199, 206)
        Case "reddark":   PaletteColor = RGB(156, 0, 6)
        Case "yellow":    PaletteColor = RGB(255, 235, 156)
        Case "yellowdark": PaletteColor = RGB(156, 87, 0)
        Case "green":     PaletteColor = RGB(198, 239, 206)
        Case "greendark": PaletteColor = RGB(0, 97, 0)
        Case "grey":      PaletteColor = RGB(217, 217, 217)
        Case "greydark":  PaletteColor = RGB(89, 89, 89)
        Case "blue":      PaletteColor = RGB(189, 215, 238)
        Case Else:        PaletteColor = RGB(0, 0, 0)
    End Select
End Function

' Sheet title (row 1) and hint (row 2).
Public Sub WriteSheetTitle(ByVal ws As Worksheet, ByVal title As String, ByVal hint As String)
    With ws.Range("A1")
        .Value = title
        .Font.Size = 16
        .Font.Bold = True
        .Font.Color = PaletteColor("primary")
    End With
    With ws.Range("A2")
        .Value = hint
        .Font.Italic = True
        .Font.Color = PaletteColor("greydark")
    End With
End Sub

' Header row style.
Public Sub StyleHeaderRow(ByVal rng As Range)
    On Error Resume Next
    rng.Font.Bold = True
    rng.Font.Color = PaletteColor("white")
    rng.Interior.Color = PaletteColor("primary")
    rng.HorizontalAlignment = xlCenter
    rng.VerticalAlignment = xlCenter
    rng.WrapText = True
    If Err.Number <> 0 Then Err.Clear
    On Error GoTo 0
End Sub

' Sets column widths from an array (index 0 = column A).
Public Sub SetColumnWidths(ByVal ws As Worksheet, ByVal widths As Variant)
    Dim i As Long
    For i = LBound(widths) To UBound(widths)
        ws.Columns(i - LBound(widths) + 1).ColumnWidth = CDbl(widths(i))
    Next i
End Sub

' Applies a number format to rows DATA_FIRST_ROW.. of a column.
Public Sub FormatColumn(ByVal ws As Worksheet, ByVal col As Long, ByVal numberFormat As String)
    ws.Range(ws.Cells(DATA_FIRST_ROW, col), ws.Cells(DATA_FIRST_ROW + DATA_MAX_ROWS, col)).NumberFormat = numberFormat
End Sub

' Freezes the rows above DATA_FIRST_ROW (and optionally columns left of freezeCol).
Public Function FreezeDataHeader(ByVal ws As Worksheet, Optional ByVal freezeCol As Long = 1) As Boolean
    On Error GoTo Fail
    ws.Activate
    ActiveWindow.FreezePanes = False
    ws.Cells(DATA_FIRST_ROW, freezeCol).Select
    ActiveWindow.FreezePanes = True
    FreezeDataHeader = True
    Exit Function
Fail:
    FreezeDataHeader = False
End Function

' Sets the sheet tab colour (not supported everywhere -> never raises).
Public Sub SetTabColor(ByVal ws As Worksheet, ByVal colorName As String)
    On Error Resume Next
    ws.Tab.Color = PaletteColor(colorName)
    If Err.Number <> 0 Then Err.Clear
    On Error GoTo 0
End Sub
