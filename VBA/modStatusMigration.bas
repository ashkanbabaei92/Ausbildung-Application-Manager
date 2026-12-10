Attribute VB_Name = "modStatusMigration"
Option Explicit
'===============================================================================
' modStatusMigration - READ-ONLY dry run for the migration of old status values
'
' PHASE 4: this module only LOOKS at the status column of the sheet
' "Bewerbungen", classifies every value and reports what a later migration
' could change.  It never changes anything:
'   * no cell value, formula, format or stamp is written,
'   * no row/sheet is added, removed or renamed,
'   * no backup, file or report sheet is created (the report is a String),
'   * modUtilities.BeginFastMode (application settings) is not used.
' The real migration does NOT exist yet.  (TESTS/test_status_migration.py checks
' this source for write statements and compares the whole workbook before/after.)
'
' Classification (one class per examined row; the classes add up to the total):
'   Unchanged          exactly (binary compare) an official spelling
'   Normalizable       differs from EXACTLY ONE official status only in letter case,
'                      leading/trailing/inner/repeated whitespace (blank, tab, line
'                      break, non-breaking blank ...) or ASCII umlauts (ae/oe/ue/ss
'                      for the umlauts / sharp s); the target is in Listen column A
'   Explicit Mapping   listed in a confirmed mapping table (pairs old -> new); the
'                      built-in table is EMPTY (ApprovedStatusMap): nothing is guessed
'   Custom             an entry of Listen column A that is not official; kept as it is
'   Unknown            nothing matches (also: formula, number, error, Boolean, date)
'   Empty              no status (also: only whitespace); no default is assigned
'   Ambiguous          more than one possible target (two official statuses with the
'                      same normalised spelling, an official AND a custom status, two
'                      custom statuses, a mapping with two targets); nothing is proposed
'   Target Not In List the (unique) target is not in Listen column A; nothing is proposed
'
' Rules: similarity is never used - a value is Normalizable only when its normalised
' key equals the key of exactly one official status.  Custom statuses are never
' converted.  A formula is only reported.  The original value is never modified
' (all comparisons work on copies).
'
' Dependencies: modStatus (official list), modUtilities (sheets, lists, CellText),
' modApplications (column numbers, headers).  No module depends on this one.
'===============================================================================

' Classes
Public Const MIG_UNCHANGED As String = "Unchanged"
Public Const MIG_NORMALIZABLE As String = "Normalizable"
Public Const MIG_EXPLICIT As String = "Explicit Mapping"
Public Const MIG_CUSTOM As String = "Custom"
Public Const MIG_UNKNOWN As String = "Unknown"
Public Const MIG_EMPTY As String = "Empty"
Public Const MIG_AMBIGUOUS As String = "Ambiguous"
Public Const MIG_TARGET_MISSING As String = "Target Not In List"

' Kind of the cell content
Public Const MIG_KIND_TEXT As String = "Text"
Public Const MIG_KIND_EMPTY As String = "Empty"
Public Const MIG_KIND_NUMBER As String = "Number"
Public Const MIG_KIND_DATE As String = "Date"
Public Const MIG_KIND_BOOLEAN As String = "Boolean"
Public Const MIG_KIND_ERROR As String = "Error"
Public Const MIG_KIND_FORMULA As String = "Formula"
Public Const MIG_KIND_OTHER As String = "Other"

' Fields of one result row (result array: 1..rows, 1..MIG_F_COUNT)
Public Const MIG_F_ROW As Long = 1            ' Long: worksheet row
Public Const MIG_F_ID As Long = 2             ' String: application ID ("" if none)
Public Const MIG_F_CURRENT As Long = 3        ' String: current content (formula text for formulas)
Public Const MIG_F_CLASS As Long = 4          ' String: one of the MIG_* classes
Public Const MIG_F_PROPOSED As Long = 5       ' String: proposed new value ("" = none)
Public Const MIG_F_REASON As Long = 6         ' String: why
Public Const MIG_F_CONVERTIBLE As Long = 7    ' Boolean: a conversion is proposed
Public Const MIG_F_KIND As Long = 8           ' String: one of the MIG_KIND_* values
Public Const MIG_F_COUNT As Long = 8

'-------------------------------------------------------------------------------
' Mapping table
'-------------------------------------------------------------------------------

' The CONFIRMED explicit mapping old -> new.  Nothing has been confirmed yet, so
' this is Empty.  A table is an array of pairs: Array(Array("old", "new"), ...).
Public Function ApprovedStatusMap() As Variant
    ApprovedStatusMap = Empty
End Function

' Number of entries of a mapping table (0 for Empty / no array).
Public Function StatusMapEntryCount(ByVal mapping As Variant) As Long
    Dim item As Variant
    Dim n As Long
    If Not IsArray(mapping) Then Exit Function
    For Each item In mapping
        n = n + 1
    Next item
    StatusMapEntryCount = n
End Function

' True if the table is Empty or a well-formed array of non-empty pairs whose
' sources are not official statuses (or spelling variants of them - those are
' handled by normalisation).  problem describes the first fault.
Public Function ValidateStatusMap(ByVal mapping As Variant, ByRef problem As String) As Boolean
    Dim item As Variant
    Dim pair As Variant
    Dim idx As Long
    Dim oldText As String, newText As String
    Dim dummy As String, hit As Boolean
    ValidateStatusMap = False
    problem = ""
    If IsEmpty(mapping) Then
        ValidateStatusMap = True
        Exit Function
    End If
    If Not IsArray(mapping) Then
        problem = "the explicit mapping must be Empty or an array of pairs Array(old, new)"
        Exit Function
    End If
    For Each item In mapping
        idx = idx + 1
        If Not IsArray(item) Then
            problem = "mapping entry " & idx & " is not a pair Array(old, new)"
            Exit Function
        End If
        pair = item
        If UBound(pair) - LBound(pair) <> 1 Then
            problem = "mapping entry " & idx & " must have exactly two elements (old, new)"
            Exit Function
        End If
        oldText = modUtilities.CellText(pair(LBound(pair)))
        newText = modUtilities.CellText(pair(LBound(pair) + 1))
        If Len(oldText) = 0 Or Len(newText) = 0 Then
            problem = "mapping entry " & idx & " has an empty old or new value"
            Exit Function
        End If
        If CountKeyMatches(modStatus.OfficialStatuses(), StatusComparisonKey(oldText), False, Empty, oldText, dummy, hit) > 0 Then
            problem = "mapping entry " & idx & ": the old value """ & oldText & _
                      """ is an official status (or a spelling variant of one)"
            Exit Function
        End If
    Next item
    ValidateStatusMap = True
End Function

'-------------------------------------------------------------------------------
' Text normalisation (pure functions, never change their input)
'-------------------------------------------------------------------------------

Private Function IsSpaceCode(ByVal code As Long) As Boolean
    Select Case code
        Case 9 To 13, 32, 160, 8192 To 8202, 8239, 12288
            IsSpaceCode = True
        Case Else
            IsSpaceCode = False
    End Select
End Function

' Trims all whitespace (blank, tab, line breaks, non-breaking blank, other
' Unicode blanks) and collapses every run of whitespace into ONE blank.
Public Function CollapseWhitespace(ByVal text As String) As String
    Dim i As Long, code As Long
    Dim res As String
    Dim pending As Boolean
    Dim ch As String
    For i = 1 To Len(text)
        ch = Mid$(text, i, 1)
        code = (AscW(ch) + 65536) Mod 65536
        If IsSpaceCode(code) Then
            If Len(res) > 0 Then pending = True
        Else
            If pending Then
                res = res & " "
                pending = False
            End If
            res = res & ch
        End If
    Next i
    CollapseWhitespace = res
End Function

' Umlauts and sharp s -> ASCII (ae, oe, ue, ss); case is kept.  Also handles the
' decomposed form (letter + combining diaeresis).
Private Function FoldUmlauts(ByVal text As String) As String
    Dim s As String
    s = text
    s = Replace(s, "a" & ChrW(776), "ae")
    s = Replace(s, "A" & ChrW(776), "Ae")
    s = Replace(s, "o" & ChrW(776), "oe")
    s = Replace(s, "O" & ChrW(776), "Oe")
    s = Replace(s, "u" & ChrW(776), "ue")
    s = Replace(s, "U" & ChrW(776), "Ue")
    s = Replace(s, ChrW(228), "ae")
    s = Replace(s, ChrW(196), "Ae")
    s = Replace(s, ChrW(246), "oe")
    s = Replace(s, ChrW(214), "Oe")
    s = Replace(s, ChrW(252), "ue")
    s = Replace(s, ChrW(220), "Ue")
    s = Replace(s, ChrW(223), "ss")
    s = Replace(s, ChrW(7838), "SS")
    FoldUmlauts = s
End Function

' The comparison key: whitespace collapsed, umlauts folded, lower case.  Two texts
' that differ only in case / whitespace / umlaut spelling have the same key.
Public Function StatusComparisonKey(ByVal text As String) As String
    StatusComparisonKey = LCase$(FoldUmlauts(CollapseWhitespace(text)))
End Function

' Describes how the text differs from the target spelling (for the report).
Private Function DescribeDifference(ByVal original As String, ByVal target As String) As String
    Dim w As String, parts As String
    w = CollapseWhitespace(original)
    If StrComp(w, original, vbBinaryCompare) <> 0 Then parts = "whitespace"
    If StrComp(w, target, vbBinaryCompare) <> 0 Then
        If parts <> "" Then parts = parts & " and "
        If StrComp(w, target, vbTextCompare) = 0 Then
            parts = parts & "letter case"
        ElseIf StrComp(FoldUmlauts(w), FoldUmlauts(target), vbBinaryCompare) = 0 Then
            parts = parts & "umlaut transliteration"
        Else
            parts = parts & "umlaut transliteration and letter case"
        End If
    End If
    DescribeDifference = parts
End Function

'-------------------------------------------------------------------------------
' Classification of ONE value (pure: no worksheet access)
'-------------------------------------------------------------------------------

' True only for the exact (binary) official spelling.  A list entry such as "ABSAGE"
' is NOT official in this sense: it is a custom entry that collides with the official
' status "Absage" after normalisation (-> Ambiguous), so it must not be skipped.
Private Function IsExactOfficial(ByVal text As String, ByVal officialList As Variant) As Boolean
    Dim item As Variant
    For Each item In officialList
        If StrComp(text, CStr(item), vbBinaryCompare) = 0 Then
            IsExactOfficial = True
            Exit Function
        End If
    Next item
End Function

' Number of DISTINCT entries of lst whose comparison key equals key.
' onlyCustom: entries with the exact official spelling are skipped.  first = first matching entry;
' exactHit = an entry is binary identical to rawText.
Private Function CountKeyMatches(ByVal lst As Variant, ByVal key As String, ByVal onlyCustom As Boolean, _
                                 ByVal officialList As Variant, ByVal rawText As String, _
                                 ByRef first As String, ByRef exactHit As Boolean) As Long
    Dim item As Variant
    Dim e As String
    Dim seen As String
    Dim skip As Boolean
    Dim n As Long
    first = ""
    exactHit = False
    If Not IsArray(lst) Then Exit Function
    For Each item In lst
        e = modUtilities.CellText(item)
        If Len(e) > 0 Then
            skip = False
            If onlyCustom Then skip = IsExactOfficial(e, officialList)
            If Not skip Then
                If StrComp(StatusComparisonKey(e), key, vbBinaryCompare) = 0 Then
                    If InStr(1, seen, ChrW(1) & e & ChrW(1), vbBinaryCompare) = 0 Then
                        seen = seen & ChrW(1) & e & ChrW(1)
                        n = n + 1
                        If n = 1 Then first = e
                        If StrComp(e, rawText, vbBinaryCompare) = 0 Then exactHit = True
                    End If
                End If
            End If
        End If
    Next item
    CountKeyMatches = n
End Function

' Number of DISTINCT targets the mapping table has for this key (target = the first).
Private Function LookupExplicit(ByVal mapping As Variant, ByVal key As String, _
                                ByRef target As String) As Long
    Dim item As Variant
    Dim pair As Variant
    Dim nt As String
    Dim seen As String
    Dim n As Long
    target = ""
    If Not IsArray(mapping) Then Exit Function
    For Each item In mapping
        If IsArray(item) Then
            pair = item
            If UBound(pair) - LBound(pair) = 1 Then
                If StrComp(StatusComparisonKey(CStr(pair(LBound(pair)))), key, vbBinaryCompare) = 0 Then
                    nt = modUtilities.CellText(pair(LBound(pair) + 1))
                    If InStr(1, seen, ChrW(1) & nt & ChrW(1), vbBinaryCompare) = 0 Then
                        seen = seen & ChrW(1) & nt & ChrW(1)
                        n = n + 1
                        If n = 1 Then target = nt
                    End If
                End If
            End If
        End If
    Next item
    LookupExplicit = n
End Function

' A conversion is only allowed if the target is in the status list (Listen column A).
Private Function TargetAllowed(ByVal target As String, ByVal listStatuses As Variant) As Boolean
    TargetAllowed = modUtilities.InList(target, listStatuses)
End Function

' Classifies one status cell.
'   v            the cell value (any Variant, e.g. Range.Value)
'   hasFormula   True if the cell contains a formula
'   listStatuses entries of Listen column A (array)
'   explicitMap  mapping table (Empty = none)
' Returns one of the MIG_* classes; proposed = new value ("" = no conversion),
' reason = explanation, kind = MIG_KIND_*.
Public Function ClassifyStatus(ByVal v As Variant, ByVal hasFormula As Boolean, _
                               ByVal listStatuses As Variant, ByVal explicitMap As Variant, _
                               ByRef proposed As String, ByRef reason As String, _
                               ByRef kind As String) As String
    ClassifyStatus = ClassifyStatusWith(modStatus.OfficialStatuses(), v, hasFormula, listStatuses, _
                                        explicitMap, proposed, reason, kind)
End Function

' Same as ClassifyStatus, but the list of official spellings is a parameter.  Production code
' always passes modStatus.OfficialStatuses() (through ClassifyStatus); the parameter exists so
' that the rule "two official statuses with the same normalised key are Ambiguous" - which
' cannot happen with the real list - can be tested.
Public Function ClassifyStatusWith(ByVal official As Variant, ByVal v As Variant, _
                                   ByVal hasFormula As Boolean, _
                                   ByVal listStatuses As Variant, ByVal explicitMap As Variant, _
                                   ByRef proposed As String, ByRef reason As String, _
                                   ByRef kind As String) As String
    Dim t As String, w As String, key As String
    Dim item As Variant
    Dim nOff As Long, nCus As Long, nMap As Long
    Dim offFirst As String, cusFirst As String, mapTarget As String
    Dim offExact As Boolean, cusExact As Boolean
    Dim diff As String

    proposed = ""
    reason = ""
    kind = MIG_KIND_TEXT

    If hasFormula Then
        kind = MIG_KIND_FORMULA
        reason = "the cell contains a formula; formulas are only reported, never proposed for conversion"
        ClassifyStatusWith = MIG_UNKNOWN
        Exit Function
    End If
    If IsArray(v) Then
        kind = MIG_KIND_OTHER
        reason = "the cell value is an array"
        ClassifyStatusWith = MIG_UNKNOWN
        Exit Function
    End If
    If IsError(v) Then
        kind = MIG_KIND_ERROR
        reason = "the cell contains an error value"
        ClassifyStatusWith = MIG_UNKNOWN
        Exit Function
    End If
    If IsNull(v) Or IsEmpty(v) Then
        kind = MIG_KIND_EMPTY
        reason = "the cell is empty; no default status is assigned"
        ClassifyStatusWith = MIG_EMPTY
        Exit Function
    End If
    Select Case VarType(v)
        Case 8
            kind = MIG_KIND_TEXT
        Case 2, 3, 4, 5, 6, 14
            kind = MIG_KIND_NUMBER
        Case 7
            kind = MIG_KIND_DATE
        Case 11
            kind = MIG_KIND_BOOLEAN
        Case Else
            kind = MIG_KIND_OTHER
    End Select
    If kind <> MIG_KIND_TEXT Then
        reason = "the cell holds a " & LCase$(kind) & " value, not text; it is not treated as a status name"
        ClassifyStatusWith = MIG_UNKNOWN
        Exit Function
    End If

    t = CStr(v)
    w = CollapseWhitespace(t)
    If Len(w) = 0 Then
        If Len(t) = 0 Then
            reason = "the cell contains an empty text; no default status is assigned"
        Else
            reason = "the cell contains only whitespace; no default status is assigned"
        End If
        ClassifyStatusWith = MIG_EMPTY
        Exit Function
    End If

    ' A. exact official spelling (binary compare, no trimming)
    For Each item In official
        If StrComp(t, CStr(item), vbBinaryCompare) = 0 Then
            reason = "exact official spelling"
            If Not modUtilities.InList(t, listStatuses) Then
                reason = reason & " (note: not in column A of the status list)"
            End If
            ClassifyStatusWith = MIG_UNCHANGED
            Exit Function
        End If
    Next item

    key = StatusComparisonKey(t)
    nOff = CountKeyMatches(official, key, False, official, t, offFirst, offExact)
    nCus = CountKeyMatches(listStatuses, key, True, official, t, cusFirst, cusExact)

    If nOff > 1 Then
        reason = "after normalisation the text matches " & nOff & " different official statuses (e.g. """ & _
                 offFirst & """); no conversion is proposed"
        ClassifyStatusWith = MIG_AMBIGUOUS
    ElseIf nOff >= 1 And nCus >= 1 Then
        reason = "after normalisation the text matches the official status """ & offFirst & _
                 """ and also the custom status """ & cusFirst & """ of the list; no conversion is proposed"
        ClassifyStatusWith = MIG_AMBIGUOUS
    ElseIf nCus > 1 Then
        reason = "after normalisation the text matches " & nCus & " different custom statuses of the list " & _
                 "(e.g. """ & cusFirst & """); no conversion is proposed"
        ClassifyStatusWith = MIG_AMBIGUOUS
    ElseIf nOff = 1 Then
        diff = DescribeDifference(t, offFirst)
        If TargetAllowed(offFirst, listStatuses) Then
            proposed = offFirst
            reason = "differs from the official status """ & offFirst & """ only in " & diff
            ClassifyStatusWith = MIG_NORMALIZABLE
        Else
            reason = "would be normalised to """ & offFirst & """ (differs only in " & diff & _
                     ") but that status is not in column A of the status list; no conversion is proposed"
            ClassifyStatusWith = MIG_TARGET_MISSING
        End If
    ElseIf nCus = 1 Then
        If cusExact Then
            reason = "custom status of the list (column A); kept as it is"
        Else
            reason = "equals the custom status """ & cusFirst & """ of the list only after normalisation; kept as it is"
        End If
        ClassifyStatusWith = MIG_CUSTOM
    Else
        nMap = LookupExplicit(explicitMap, key, mapTarget)
        If nMap > 1 Then
            reason = "the mapping table has " & nMap & " different targets for this value; no conversion is proposed"
            ClassifyStatusWith = MIG_AMBIGUOUS
        ElseIf nMap = 1 Then
            If TargetAllowed(mapTarget, listStatuses) Then
                proposed = mapTarget
                reason = "confirmed explicit mapping to """ & mapTarget & """"
                ClassifyStatusWith = MIG_EXPLICIT
            Else
                reason = "the mapping table maps this value to """ & mapTarget & _
                         """ but that status is not in column A of the status list; no conversion is proposed"
                ClassifyStatusWith = MIG_TARGET_MISSING
            End If
        Else
            reason = "the text matches no official, custom or explicitly mapped status"
            ClassifyStatusWith = MIG_UNKNOWN
        End If
    End If
End Function

'-------------------------------------------------------------------------------
' Scan of the workbook (READ-ONLY)
'-------------------------------------------------------------------------------

Private Function MigrationHeadersOk(ByVal wsApp As Worksheet, ByRef problem As String) As Boolean
    Dim h As Variant
    Dim cur As String
    h = modApplications.AppHeaders()
    MigrationHeadersOk = False
    cur = modUtilities.CellText(wsApp.Cells(modUtilities.DATA_HDR_ROW, modApplications.APP_COL_ID).Value)
    If StrComp(cur, CStr(h(modApplications.APP_COL_ID - 1)), vbTextCompare) <> 0 Then
        problem = "the sheet """ & modUtilities.SH_APPLICATIONS & """ has no ID column: header cell " & _
                  modUtilities.ColLetter(modApplications.APP_COL_ID) & modUtilities.DATA_HDR_ROW & _
                  " is """ & cur & """, expected """ & CStr(h(modApplications.APP_COL_ID - 1)) & """"
        Exit Function
    End If
    cur = modUtilities.CellText(wsApp.Cells(modUtilities.DATA_HDR_ROW, modApplications.APP_COL_STATUS).Value)
    If StrComp(cur, CStr(h(modApplications.APP_COL_STATUS - 1)), vbTextCompare) <> 0 Then
        problem = "the sheet """ & modUtilities.SH_APPLICATIONS & """ has no status column: header cell " & _
                  modUtilities.ColLetter(modApplications.APP_COL_STATUS) & modUtilities.DATA_HDR_ROW & _
                  " is """ & cur & """, expected """ & CStr(h(modApplications.APP_COL_STATUS - 1)) & """"
        Exit Function
    End If
    MigrationHeadersOk = True
End Function

' True if the value is empty or only whitespace (Empty, Null, "" or blanks).
Private Function IsBlankValue(ByVal v As Variant) As Boolean
    IsBlankValue = False
    If IsArray(v) Then Exit Function
    If IsError(v) Then Exit Function
    If IsNull(v) Or IsEmpty(v) Then
        IsBlankValue = True
    ElseIf VarType(v) = 8 Then
        IsBlankValue = (Len(CollapseWhitespace(CStr(v))) = 0)
    End If
End Function

' Reads the sheets and classifies every examined row.  NOTHING IS WRITTEN.
'   res        result array (1..rows, 1..MIG_F_COUNT) or Empty when no row was examined
'   errorText  filled when the function returns False (res stays Empty)
'   scope      short description of what was examined
'   explicitMap mapping table (Empty = none)
' A row is examined if it has an ID, a formula in the status cell or a non-blank
' status; completely blank rows between data rows are skipped.
Public Function StatusMigrationScan(ByRef res As Variant, ByRef errorText As String, _
                                    ByRef scope As String, ByVal explicitMap As Variant) As Boolean
    Dim wsApp As Worksheet
    Dim wsList As Worksheet
    Dim lst As Variant
    Dim vals As Variant
    Dim out() As Variant
    Dim fml() As Boolean
    Dim take() As Boolean
    Dim problem As String
    Dim lastRow As Long, firstRow As Long, r As Long, i As Long, n As Long, k As Long
    Dim nOfficial As Long, nCustom As Long
    Dim item As Variant
    Dim v As Variant
    Dim idText As String
    Dim cur As String
    Dim cls As String, proposed As String, reason As String, kind As String

    StatusMigrationScan = False
    res = Empty
    errorText = ""
    scope = ""

    Set wsApp = modUtilities.GetSheet(modUtilities.SH_APPLICATIONS)
    If wsApp Is Nothing Then
        errorText = "the sheet """ & modUtilities.SH_APPLICATIONS & """ does not exist"
        Exit Function
    End If
    Set wsList = modUtilities.GetSheet(modUtilities.SH_LISTS)
    If wsList Is Nothing Then
        errorText = "the sheet """ & modUtilities.SH_LISTS & """ does not exist"
        Exit Function
    End If
    If Not MigrationHeadersOk(wsApp, problem) Then
        errorText = problem
        Exit Function
    End If
    lst = modUtilities.GetListValues(modUtilities.LIST_COL_STATUS, Empty)
    If Not IsArray(lst) Then
        errorText = "column " & modUtilities.ColLetter(modUtilities.LIST_COL_STATUS) & " of the sheet """ & _
                    modUtilities.SH_LISTS & """ (status list, from row " & modUtilities.LIST_FIRST_ROW & _
                    ") contains no statuses"
        Exit Function
    End If
    If Not ValidateStatusMap(explicitMap, problem) Then
        errorText = "invalid mapping table: " & problem
        Exit Function
    End If

    For Each item In lst
        If IsExactOfficial(CStr(item), modStatus.OfficialStatuses()) Then
            nOfficial = nOfficial + 1
        Else
            nCustom = nCustom + 1
        End If
    Next item

    firstRow = modUtilities.DATA_FIRST_ROW
    lastRow = modUtilities.LastDataRow(wsApp)
    r = modUtilities.LastUsedRow(wsApp, modApplications.APP_COL_STATUS)
    If r > lastRow Then lastRow = r
    If lastRow >= firstRow Then
        vals = modUtilities.ReadRows(wsApp, firstRow, lastRow, modApplications.APP_COL_STATUS)
    End If

    If IsArray(vals) Then
        ReDim fml(1 To UBound(vals, 1))
        ReDim take(1 To UBound(vals, 1))
        For i = 1 To UBound(vals, 1)
            v = vals(i, modApplications.APP_COL_STATUS)
            idText = modUtilities.CellText(vals(i, modApplications.APP_COL_ID))
            fml(i) = False
            If Len(idText) > 0 Or Not IsBlankValue(v) Or Not IsEmpty(v) Then
                fml(i) = (wsApp.Cells(firstRow + i - 1, modApplications.APP_COL_STATUS).HasFormula = True)
            End If
            take(i) = (Len(idText) > 0) Or fml(i) Or Not IsBlankValue(v)
            If take(i) Then n = n + 1
        Next i
    End If

    If n > 0 Then
        ReDim out(1 To n, 1 To MIG_F_COUNT)
        k = 0
        For i = 1 To UBound(vals, 1)
            If take(i) Then
                k = k + 1
                r = firstRow + i - 1
                v = vals(i, modApplications.APP_COL_STATUS)
                idText = modUtilities.CellText(vals(i, modApplications.APP_COL_ID))
                cls = ClassifyStatus(v, fml(i), lst, explicitMap, proposed, reason, kind)
                If fml(i) Then
                    cur = CStr(wsApp.Cells(r, modApplications.APP_COL_STATUS).Formula)
                ElseIf IsError(v) Then
                    cur = "(error value)"
                ElseIf IsNull(v) Or IsEmpty(v) Then
                    cur = ""
                ElseIf IsArray(v) Then
                    cur = "(array)"
                Else
                    cur = CStr(v)
                End If
                out(k, MIG_F_ROW) = r
                out(k, MIG_F_ID) = idText
                out(k, MIG_F_CURRENT) = cur
                out(k, MIG_F_CLASS) = cls
                out(k, MIG_F_PROPOSED) = proposed
                out(k, MIG_F_REASON) = reason
                out(k, MIG_F_CONVERTIBLE) = (Len(proposed) > 0)
                out(k, MIG_F_KIND) = kind
            End If
        Next i
        res = out
    End If

    scope = "Sheet """ & modUtilities.SH_APPLICATIONS & """: " & n & " row(s) examined (rows " & firstRow & "-" & _
            lastRow & "), status column " & modUtilities.ColLetter(modApplications.APP_COL_STATUS) & _
            " (" & modApplications.APP_COL_STATUS & ")." & vbLf & _
            "Status list: sheet """ & modUtilities.SH_LISTS & """ column " & _
            modUtilities.ColLetter(modUtilities.LIST_COL_STATUS) & ": " & (nOfficial + nCustom) & _
            " entries (" & nOfficial & " official, " & nCustom & " custom)." & vbLf & _
            "Explicit mapping entries: " & StatusMapEntryCount(explicitMap) & "."
    StatusMigrationScan = True
End Function

' Number of rows in a result array of StatusMigrationScan (0 for Empty).
Public Function StatusMigrationRowCount(ByVal res As Variant) As Long
    If IsArray(res) Then StatusMigrationRowCount = UBound(res, 1)
End Function

' Number of result rows of the given class.
Public Function StatusMigrationCount(ByVal res As Variant, ByVal cls As String) As Long
    Dim i As Long, n As Long
    If Not IsArray(res) Then Exit Function
    For i = 1 To UBound(res, 1)
        If StrComp(CStr(res(i, MIG_F_CLASS)), cls, vbBinaryCompare) = 0 Then n = n + 1
    Next i
    StatusMigrationCount = n
End Function

'-------------------------------------------------------------------------------
' Report (a String; nothing is written anywhere)
'-------------------------------------------------------------------------------

Private Function VisibleText(ByVal text As String) As String
    Dim s As String
    s = text
    s = Replace(s, vbTab, "[TAB]")
    s = Replace(s, ChrW(160), "[NBSP]")
    s = Replace(s, vbCr, "[CR]")
    s = Replace(s, vbLf, "[LF]")
    VisibleText = s
End Function

Private Function Quoted(ByVal text As String) As String
    Quoted = """" & VisibleText(text) & """"
End Function

Private Function PadLeft(ByVal text As String, ByVal width As Long) As String
    If Len(text) >= width Then
        PadLeft = text
    Else
        PadLeft = Space$(width - Len(text)) & text
    End If
End Function

Private Function RowLine(ByVal res As Variant, ByVal i As Long) As String
    Dim s As String
    s = "  row " & res(i, MIG_F_ROW) & " | ID " & IIf(Len(CStr(res(i, MIG_F_ID))) = 0, "(none)", CStr(res(i, MIG_F_ID))) & _
        " | " & Quoted(CStr(res(i, MIG_F_CURRENT)))
    If Len(CStr(res(i, MIG_F_PROPOSED))) > 0 Then s = s & " -> " & Quoted(CStr(res(i, MIG_F_PROPOSED)))
    s = s & " | " & CStr(res(i, MIG_F_CLASS)) & " | " & CStr(res(i, MIG_F_KIND)) & " | " & CStr(res(i, MIG_F_REASON))
    RowLine = s
End Function

' Detail section: every row of the class (heading with the count).
Private Function DetailSection(ByVal res As Variant, ByVal cls As String, ByVal title As String) As String
    Dim i As Long, n As Long
    Dim body As String
    For i = 1 To UBound(res, 1)
        If StrComp(CStr(res(i, MIG_F_CLASS)), cls, vbBinaryCompare) = 0 Then
            n = n + 1
            body = body & RowLine(res, i) & vbLf
        End If
    Next i
    If n > 0 Then DetailSection = vbLf & title & " (" & n & ")" & vbLf & body
End Function

' Distinct custom values with their frequency.
Private Function CustomSection(ByVal res As Variant) As String
    Dim vals() As String
    Dim cnt() As Long
    Dim i As Long, j As Long, n As Long, total As Long
    Dim found As Boolean
    Dim body As String
    ReDim vals(1 To UBound(res, 1))
    ReDim cnt(1 To UBound(res, 1))
    For i = 1 To UBound(res, 1)
        If StrComp(CStr(res(i, MIG_F_CLASS)), MIG_CUSTOM, vbBinaryCompare) = 0 Then
            total = total + 1
            found = False
            For j = 1 To n
                If StrComp(vals(j), CStr(res(i, MIG_F_CURRENT)), vbBinaryCompare) = 0 Then
                    cnt(j) = cnt(j) + 1
                    found = True
                    Exit For
                End If
            Next j
            If Not found Then
                n = n + 1
                vals(n) = CStr(res(i, MIG_F_CURRENT))
                cnt(n) = 1
            End If
        End If
    Next i
    If total = 0 Then Exit Function
    For j = 1 To n
        body = body & "  " & Quoted(vals(j)) & " x " & cnt(j) & vbLf
    Next j
    CustomSection = vbLf & "CUSTOM STATUSES - kept as they are (" & total & " row(s), " & n & " distinct value(s))" & vbLf & body
End Function

Private Function BuildReport(ByVal res As Variant, ByVal scope As String) As String
    Dim total As Long, sumClasses As Long, proposedCount As Long
    Dim nUnch As Long, nNorm As Long, nExp As Long, nCus As Long, nUnk As Long
    Dim nEmp As Long, nAmb As Long, nMiss As Long
    Dim nForm As Long, nErr As Long, nNum As Long, nBool As Long, nDate As Long, nTxt As Long, nOth As Long
    Dim i As Long
    Dim s As String

    total = StatusMigrationRowCount(res)
    nUnch = StatusMigrationCount(res, MIG_UNCHANGED)
    nNorm = StatusMigrationCount(res, MIG_NORMALIZABLE)
    nExp = StatusMigrationCount(res, MIG_EXPLICIT)
    nCus = StatusMigrationCount(res, MIG_CUSTOM)
    nUnk = StatusMigrationCount(res, MIG_UNKNOWN)
    nEmp = StatusMigrationCount(res, MIG_EMPTY)
    nAmb = StatusMigrationCount(res, MIG_AMBIGUOUS)
    nMiss = StatusMigrationCount(res, MIG_TARGET_MISSING)
    sumClasses = nUnch + nNorm + nExp + nCus + nUnk + nEmp + nAmb + nMiss
    If total > 0 Then
        For i = 1 To total
            If CBool(res(i, MIG_F_CONVERTIBLE)) Then proposedCount = proposedCount + 1
            If StrComp(CStr(res(i, MIG_F_CLASS)), MIG_UNKNOWN, vbBinaryCompare) = 0 Then
                Select Case CStr(res(i, MIG_F_KIND))
                    Case MIG_KIND_FORMULA: nForm = nForm + 1
                    Case MIG_KIND_ERROR: nErr = nErr + 1
                    Case MIG_KIND_NUMBER: nNum = nNum + 1
                    Case MIG_KIND_BOOLEAN: nBool = nBool + 1
                    Case MIG_KIND_DATE: nDate = nDate + 1
                    Case MIG_KIND_TEXT: nTxt = nTxt + 1
                    Case Else: nOth = nOth + 1
                End Select
            End If
        Next i
    End If

    s = "STATUS MIGRATION - DRY RUN (read-only: no cell, sheet or file was changed)" & vbLf & scope & vbLf & vbLf
    s = s & "SUMMARY" & vbLf
    s = s & "  Total               : " & PadLeft(CStr(total), 5) & "   rows examined" & vbLf
    s = s & "  Unchanged           : " & PadLeft(CStr(nUnch), 5) & "   official spelling, nothing to do" & vbLf
    s = s & "  Normalizable        : " & PadLeft(CStr(nNorm), 5) & "   deterministic normalisation to one official status" & vbLf
    s = s & "  Explicit Mapping    : " & PadLeft(CStr(nExp), 5) & "   confirmed mapping table" & vbLf
    s = s & "  Custom              : " & PadLeft(CStr(nCus), 5) & "   custom status of the list, kept" & vbLf
    s = s & "  Unknown             : " & PadLeft(CStr(nUnk), 5) & "   no match, kept, manual review" & vbLf
    s = s & "  Empty               : " & PadLeft(CStr(nEmp), 5) & "   no status, kept" & vbLf
    s = s & "  Ambiguous           : " & PadLeft(CStr(nAmb), 5) & "   several possible targets, not converted" & vbLf
    s = s & "  Target Not In List  : " & PadLeft(CStr(nMiss), 5) & "   target not in the status list, not converted" & vbLf
    s = s & "  Proposed Changes    : " & PadLeft(CStr(proposedCount), 5) & "   = Normalizable + Explicit Mapping" & vbLf
    If sumClasses = total And proposedCount = nNorm + nExp Then
        s = s & "  Consistency         : OK (the eight classes add up to Total)" & vbLf
    Else
        s = s & "  Consistency         : MISMATCH (classes add up to " & sumClasses & ", Total " & total & ")" & vbLf
    End If
    s = s & "  Unknown by kind     : text " & nTxt & ", number " & nNum & ", formula " & nForm & ", error " & nErr & _
            ", Boolean " & nBool & ", date " & nDate & ", other " & nOth & vbLf

    If total > 0 Then
        s = s & DetailSection(res, MIG_NORMALIZABLE, "PROPOSED CHANGES - normalisation")
        s = s & DetailSection(res, MIG_EXPLICIT, "PROPOSED CHANGES - explicit mapping")
        s = s & DetailSection(res, MIG_AMBIGUOUS, "AMBIGUOUS - not converted, manual review")
        s = s & DetailSection(res, MIG_TARGET_MISSING, "TARGET NOT IN LIST - not converted")
        s = s & DetailSection(res, MIG_UNKNOWN, "UNKNOWN - kept, manual review")
        s = s & DetailSection(res, MIG_EMPTY, "EMPTY - kept")
        s = s & CustomSection(res)
    End If
    s = s & vbLf & "End of dry run. The migration itself is NOT implemented in this phase; the workbook was not modified."
    BuildReport = s
End Function

'-------------------------------------------------------------------------------
' Public entry point
'-------------------------------------------------------------------------------

' Runs the dry run and returns the report as text (e.g. ?modStatusMigration.StatusMigrationDryRunReport()
' in the Immediate window).  Without an argument the confirmed table (ApprovedStatusMap,
' currently empty) is used.  Errors (missing sheet/column, empty list, invalid mapping)
' return a text that starts with "DRY RUN ABORTED".  The workbook is never modified.
Public Function StatusMigrationDryRunReport(Optional ByVal explicitMap As Variant) As String
    Dim res As Variant
    Dim errText As String, scope As String
    Dim mapping As Variant
    If IsMissing(explicitMap) Then
        mapping = ApprovedStatusMap()
    Else
        mapping = explicitMap
    End If
    If Not StatusMigrationScan(res, errText, scope, mapping) Then
        StatusMigrationDryRunReport = "DRY RUN ABORTED: " & errText & vbLf & "Nothing was changed."
        Exit Function
    End If
    StatusMigrationDryRunReport = BuildReport(res, scope)
End Function
