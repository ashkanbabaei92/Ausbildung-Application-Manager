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
' PHASE 5 (still read-only): PREFLIGHT.  Before/while classifying, the dry run also INSPECTS (never
' changes) the state of the sheet and reports it: AutoFilter / filter applied / table filter,
' hidden rows (they are still read and classified), worksheet protection, workbook structure
' protection, Locked state of the status cells, the three row ranges (expected / actual data /
' really read) and the row counts.  A property that the host application does not support is
' reported as "Unknown" - it is never guessed.  Data outside the expected range or a row-count
' mismatch ABORTS the dry run (a partial classification must not look complete).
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

' Preflight states (Strings so that reports and tests read naturally)
Public Const PF_YES As String = "Yes"
Public Const PF_NO As String = "No"
Public Const PF_UNKNOWN As String = "Unknown"
Public Const PF_NA As String = "Not applicable"
Public Const PF_LOCK_ALL As String = "All Locked"
Public Const PF_LOCK_NONE As String = "All Unlocked"
Public Const PF_LOCK_MIXED As String = "Mixed"
Public Const PF_CAUSE_NONE As String = "None"
Public Const PF_CAUSE_MANUAL As String = "Manual"
Public Const PF_CAUSE_FILTER As String = "Filter and/or manual"
Public Const PF_CAUSE_UNKNOWN As String = "Unknown"

' Fields of the preflight record (Variant array 1..PF_COUNT, see NewPreflight)
Public Const PF_AUTOFILTER As Long = 1        ' worksheet AutoFilter present (state)
Public Const PF_FILTER_MODE As Long = 2       ' worksheet FilterMode: a filter is applied (state)
Public Const PF_TABLE_FILTER As Long = 3      ' filter of Excel tables on the sheet (state, or Not applicable)
Public Const PF_FILTER_APPLIED As Long = 4    ' sheet filter and table filter combined (state)
Public Const PF_SHEET_PROT As Long = 5        ' worksheet protected (state)
Public Const PF_WB_PROT As Long = 6           ' workbook structure protected (state)
Public Const PF_LOCKED As Long = 7            ' Locked state of the status cells read (PF_LOCK_* / Unknown / n/a)
Public Const PF_HIDDEN As Long = 8            ' Long: hidden rows inside the range read
Public Const PF_HIDDEN_UNREADABLE As Long = 9 ' Long: rows whose Hidden property could not be read
Public Const PF_HIDDEN_CAUSE As Long = 10     ' PF_CAUSE_*
Public Const PF_EXP_FIRST As Long = 11        ' expected range (capacity): first row
Public Const PF_EXP_LAST As Long = 12         ' expected range: last row
Public Const PF_ACT_LAST As Long = 13         ' actual last row holding any ID/status cell (0 = none)
Public Const PF_READ_FIRST As Long = 14       ' range really read: first row
Public Const PF_READ_LAST As Long = 15        ' range really read: last row (< first = nothing read)
Public Const PF_ROWS_READ As Long = 16
Public Const PF_ROWS_CLASSIFIED As Long = 17
Public Const PF_ROWS_SKIPPED As Long = 18     ' blank rows between data rows (no ID, no status)
Public Const PF_ID_NO_STATUS As Long = 19
Public Const PF_STATUS_NO_ID As Long = 20
Public Const PF_OUT_OF_RANGE As Long = 21     ' rows with ID/status beyond the expected range
Public Const PF_OOR_FIRST As Long = 22
Public Const PF_OOR_LAST As Long = 23
Public Const PF_INDEP_COUNT As Long = 24      ' rows with ID/status counted independently, cell by cell
Public Const PF_READ_ERROR As Long = 25       ' text if a range could not be read
Public Const PF_COUNT As Long = 25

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

'-------------------------------------------------------------------------------
' Preflight (PHASE 5, READ-ONLY): pure helpers
'-------------------------------------------------------------------------------

' A new preflight record: every state Unknown, every count 0.
Public Function NewPreflight() As Variant
    Dim pf() As Variant
    Dim i As Long
    ReDim pf(1 To PF_COUNT)
    For i = 1 To PF_COUNT
        pf(i) = 0
    Next i
    pf(PF_AUTOFILTER) = PF_UNKNOWN
    pf(PF_FILTER_MODE) = PF_UNKNOWN
    pf(PF_TABLE_FILTER) = PF_UNKNOWN
    pf(PF_FILTER_APPLIED) = PF_UNKNOWN
    pf(PF_SHEET_PROT) = PF_UNKNOWN
    pf(PF_WB_PROT) = PF_UNKNOWN
    pf(PF_LOCKED) = PF_UNKNOWN
    pf(PF_HIDDEN_CAUSE) = PF_CAUSE_UNKNOWN
    pf(PF_READ_ERROR) = ""
    NewPreflight = pf
End Function

' True -> Yes, False -> No, anything else (Null, Empty, error, text) -> Unknown.
Public Function StateFromBoolean(ByVal v As Variant) As String
    StateFromBoolean = PF_UNKNOWN
    If IsArray(v) Then Exit Function
    If IsError(v) Then Exit Function
    If IsNull(v) Or IsEmpty(v) Then Exit Function
    If VarType(v) <> vbBoolean Then Exit Function
    If v Then
        StateFromBoolean = PF_YES
    Else
        StateFromBoolean = PF_NO
    End If
End Function

' Sheet filter and table filter combined.  A filter that IS applied wins over an Unknown
' (the answer is Yes whatever the unknown part is); Unknown wins over No; Not applicable counts as No.
Public Function CombineFilterApplied(ByVal sheetState As String, ByVal tableState As String) As String
    If StrComp(sheetState, PF_YES, vbBinaryCompare) = 0 Or StrComp(tableState, PF_YES, vbBinaryCompare) = 0 Then
        CombineFilterApplied = PF_YES
    ElseIf StrComp(sheetState, PF_NO, vbBinaryCompare) = 0 And _
           (StrComp(tableState, PF_NO, vbBinaryCompare) = 0 Or StrComp(tableState, PF_NA, vbBinaryCompare) = 0) Then
        CombineFilterApplied = PF_NO
    Else
        CombineFilterApplied = PF_UNKNOWN
    End If
End Function

' Why rows are hidden.  Never guessed: a filter that may be active gives "Filter and/or manual";
' when the filter state is unknown the cause is Unknown.
Public Function HiddenRowsCause(ByVal hiddenCount As Long, ByVal unreadableCount As Long, _
                                ByVal filterApplied As String) As String
    If hiddenCount <= 0 Then
        If unreadableCount > 0 Then
            HiddenRowsCause = PF_CAUSE_UNKNOWN
        Else
            HiddenRowsCause = PF_CAUSE_NONE
        End If
    ElseIf StrComp(filterApplied, PF_YES, vbBinaryCompare) = 0 Then
        HiddenRowsCause = PF_CAUSE_FILTER
    ElseIf StrComp(filterApplied, PF_NO, vbBinaryCompare) = 0 Then
        HiddenRowsCause = PF_CAUSE_MANUAL
    Else
        HiddenRowsCause = PF_CAUSE_UNKNOWN
    End If
End Function

' Locked state of a group of cells from the counts of locked / unlocked / unreadable cells.
' Mixed is never reduced to a Boolean.
Public Function LockedStateFromCounts(ByVal nLocked As Long, ByVal nUnlocked As Long, _
                                      ByVal nUnknown As Long) As String
    If nLocked > 0 And nUnlocked > 0 Then
        LockedStateFromCounts = PF_LOCK_MIXED
    ElseIf nUnknown > 0 Then
        LockedStateFromCounts = PF_UNKNOWN
    ElseIf nLocked > 0 Then
        LockedStateFromCounts = PF_LOCK_ALL
    ElseIf nUnlocked > 0 Then
        LockedStateFromCounts = PF_LOCK_NONE
    Else
        LockedStateFromCounts = PF_NA
    End If
End Function

'-------------------------------------------------------------------------------
' Preflight (PHASE 5, READ-ONLY): inspection of the worksheet
'-------------------------------------------------------------------------------

' ShowAutoFilter of a table; Empty if the host cannot tell.
Private Function TableShowFilter(ByVal tbl As Object) As Variant
    Dim v As Variant
    v = Empty
    On Error Resume Next
    v = tbl.ShowAutoFilter
    If Err.Number <> 0 Then
        Err.Clear
        v = Empty
    End If
    On Error GoTo 0
    TableShowFilter = v
End Function

' AutoFilter.FilterMode of a table; Empty if the host cannot tell.
Private Function TableFilterMode(ByVal tbl As Object) As Variant
    Dim v As Variant
    v = Empty
    On Error Resume Next
    v = tbl.AutoFilter.FilterMode
    If Err.Number <> 0 Then
        Err.Clear
        v = Empty
    End If
    On Error GoTo 0
    TableFilterMode = v
End Function

' Filter state of the Excel tables (ListObjects) of the sheet: Yes / No / Unknown /
' Not applicable (no table).  A host without ListObjects gives Unknown.
Private Function ReadTableFilterState(ByVal ws As Worksheet) As String
    Dim n As Long, i As Long
    Dim tbl As Object
    Dim shown As String, applied As String
    Dim anyYes As Boolean, anyUnknown As Boolean
    n = -1
    On Error Resume Next
    n = ws.ListObjects.Count
    If Err.Number <> 0 Then
        Err.Clear
        n = -1
    End If
    On Error GoTo 0
    If n < 0 Then
        ReadTableFilterState = PF_UNKNOWN
        Exit Function
    End If
    If n = 0 Then
        ReadTableFilterState = PF_NA
        Exit Function
    End If
    For i = 1 To n
        Set tbl = Nothing
        On Error Resume Next
        Set tbl = ws.ListObjects(i)
        If Err.Number <> 0 Then
            Err.Clear
            Set tbl = Nothing
        End If
        On Error GoTo 0
        If tbl Is Nothing Then
            anyUnknown = True
        Else
            shown = StateFromBoolean(TableShowFilter(tbl))
            If StrComp(shown, PF_NO, vbBinaryCompare) <> 0 Then
                applied = StateFromBoolean(TableFilterMode(tbl))
                If StrComp(applied, PF_YES, vbBinaryCompare) = 0 Then
                    anyYes = True
                ElseIf StrComp(applied, PF_UNKNOWN, vbBinaryCompare) = 0 Then
                    anyUnknown = True
                End If
            End If
        End If
    Next i
    If anyYes Then
        ReadTableFilterState = PF_YES
    ElseIf anyUnknown Then
        ReadTableFilterState = PF_UNKNOWN
    Else
        ReadTableFilterState = PF_NO
    End If
End Function

' Fills the filter part of the preflight from the RAW property values (Empty/Null/error = the host
' could not tell).  Pure: this is also the seam that lets the tests simulate what Microsoft Excel
' returns for FilterMode in an environment (LibreOffice) that does not support the property.
Public Sub ApplyFilterStates(ByRef pf As Variant, ByVal autoFilterRaw As Variant, _
                             ByVal filterModeRaw As Variant, ByVal tableState As String)
    pf(PF_AUTOFILTER) = StateFromBoolean(autoFilterRaw)
    pf(PF_FILTER_MODE) = StateFromBoolean(filterModeRaw)
    pf(PF_TABLE_FILTER) = tableState
    pf(PF_FILTER_APPLIED) = CombineFilterApplied(CStr(pf(PF_FILTER_MODE)), CStr(pf(PF_TABLE_FILTER)))
End Sub

' Fills the protection part of the preflight from the RAW property values (pure, see above).
Public Sub ApplyProtectionStates(ByRef pf As Variant, ByVal sheetProtectedRaw As Variant, _
                                 ByVal structureProtectedRaw As Variant)
    pf(PF_SHEET_PROT) = StateFromBoolean(sheetProtectedRaw)
    pf(PF_WB_PROT) = StateFromBoolean(structureProtectedRaw)
End Sub

' Reads (never sets) AutoFilter, filter mode, protection and workbook structure protection.
Private Sub ReadSheetStates(ByVal ws As Worksheet, ByRef pf As Variant)
    Dim vAuto As Variant, vFilter As Variant, vProt As Variant, vStruct As Variant
    vAuto = Empty
    On Error Resume Next
    vAuto = ws.AutoFilterMode
    If Err.Number <> 0 Then
        Err.Clear
        vAuto = Empty
    End If
    On Error GoTo 0

    vFilter = Empty
    On Error Resume Next
    vFilter = ws.FilterMode
    If Err.Number <> 0 Then
        Err.Clear
        vFilter = Empty
    End If
    On Error GoTo 0
    ApplyFilterStates pf, vAuto, vFilter, ReadTableFilterState(ws)

    vProt = Empty
    On Error Resume Next
    vProt = ws.ProtectContents
    If Err.Number <> 0 Then
        Err.Clear
        vProt = Empty
    End If
    On Error GoTo 0

    vStruct = Empty
    On Error Resume Next
    vStruct = ThisWorkbook.ProtectStructure
    If Err.Number <> 0 Then
        Err.Clear
        vStruct = Empty
    End If
    On Error GoTo 0
    ApplyProtectionStates pf, vProt, vStruct
End Sub

' Number of hidden rows in firstRow..lastRow (hidden by hand OR by a filter: both are counted).
' unreadable = rows whose Hidden property could not be read.  Hidden rows are still READ by the scan.
Private Function ReadHiddenRows(ByVal ws As Worksheet, ByVal firstRow As Long, ByVal lastRow As Long, _
                                ByRef unreadable As Long) As Long
    Dim r As Long, n As Long
    Dim v As Variant
    unreadable = 0
    For r = firstRow To lastRow
        v = Empty
        On Error Resume Next
        v = ws.Rows(r).Hidden
        If Err.Number <> 0 Then
            Err.Clear
            v = Empty
        End If
        On Error GoTo 0
        If IsEmpty(v) Or IsNull(v) Then
            unreadable = unreadable + 1
        ElseIf VarType(v) = vbBoolean Then
            If v Then n = n + 1
        Else
            unreadable = unreadable + 1
        End If
    Next r
    ReadHiddenRows = n
End Function

' Locked state of the status cells of firstRow..lastRow, counted cell by cell.
Private Function ReadStatusLock(ByVal ws As Worksheet, ByVal firstRow As Long, ByVal lastRow As Long) As String
    Dim r As Long
    Dim nLocked As Long, nUnlocked As Long, nUnknown As Long
    Dim v As Variant
    For r = firstRow To lastRow
        v = Empty
        On Error Resume Next
        v = ws.Cells(r, modApplications.APP_COL_STATUS).Locked
        If Err.Number <> 0 Then
            Err.Clear
            v = Empty
        End If
        On Error GoTo 0
        Select Case StateFromBoolean(v)
            Case PF_YES: nLocked = nLocked + 1
            Case PF_NO: nUnlocked = nUnlocked + 1
            Case Else: nUnknown = nUnknown + 1
        End Select
    Next r
    ReadStatusLock = LockedStateFromCounts(nLocked, nUnlocked, nUnknown)
End Function

' Values of one column of firstRow..lastRow as a 1-based 1-D array (Empty if there are no rows).
' ok = False when the range could not be read (error text in problem).
Public Function ReadColumnValues(ByVal ws As Worksheet, ByVal col As Long, ByVal firstRow As Long, _
                                  ByVal lastRow As Long, ByRef ok As Boolean, ByRef problem As String) As Variant
    Dim v As Variant
    Dim out() As Variant
    Dim i As Long, n As Long
    ok = True
    problem = ""
    ReadColumnValues = Empty
    If lastRow < firstRow Then Exit Function
    On Error Resume Next
    v = ws.Range(ws.Cells(firstRow, col), ws.Cells(lastRow, col)).Value
    If Err.Number <> 0 Then
        problem = "the range of column " & modUtilities.ColLetter(col) & ", rows " & firstRow & "-" & lastRow & _
                  " could not be read (error " & Err.Number & ")"
        Err.Clear
        On Error GoTo 0
        ok = False
        Exit Function
    End If
    On Error GoTo 0
    n = lastRow - firstRow + 1
    ReDim out(1 To n)
    If IsArray(v) Then
        For i = 1 To n
            out(i) = v(i, 1)
        Next i
    Else
        out(1) = v
    End If
    ReadColumnValues = out
End Function

' The three row ranges: expected (capacity), actual (last row holding data in the ID or status
' column) and the range that is really read.  rowCap = 0 means the production capacity
' (DATA_MAX_ROWS); a smaller value is a TEST SEAM only (it never changes production behaviour).
Private Sub MigrationRowRange(ByVal ws As Worksheet, ByRef pf As Variant, ByVal rowCap As Long)
    Dim firstRow As Long, cap As Long, actLast As Long, r As Long
    firstRow = modUtilities.DATA_FIRST_ROW
    cap = modUtilities.DATA_MAX_ROWS
    If rowCap > 0 Then cap = rowCap
    actLast = modUtilities.LastUsedRow(ws, modApplications.APP_COL_ID)
    r = modUtilities.LastUsedRow(ws, modApplications.APP_COL_STATUS)
    If r > actLast Then actLast = r
    If actLast < modUtilities.DATA_FIRST_ROW Then actLast = 0
    pf(PF_EXP_FIRST) = firstRow
    pf(PF_EXP_LAST) = firstRow + cap - 1
    pf(PF_ACT_LAST) = actLast
    pf(PF_READ_FIRST) = firstRow
    If actLast > pf(PF_EXP_LAST) Then
        pf(PF_READ_LAST) = pf(PF_EXP_LAST)
    Else
        pf(PF_READ_LAST) = actLast
    End If
End Sub

' Rows beyond the expected range (expLast+1..actLast) that hold an ID or a status value.
' They are NOT read by the scan; they are counted so that the dry run can refuse to look complete.
Private Function CountBelowRange(ByVal ws As Worksheet, ByVal expLast As Long, ByVal actLast As Long, _
                                 ByRef firstFound As Long, ByRef lastFound As Long, _
                                 ByRef problem As String) As Long
    Dim ids As Variant, sts As Variant
    Dim ok As Boolean
    Dim i As Long, n As Long
    firstFound = 0
    lastFound = 0
    problem = ""
    If actLast <= expLast Then Exit Function
    ids = ReadColumnValues(ws, modApplications.APP_COL_ID, expLast + 1, actLast, ok, problem)
    If Not ok Then Exit Function
    sts = ReadColumnValues(ws, modApplications.APP_COL_STATUS, expLast + 1, actLast, ok, problem)
    If Not ok Then Exit Function
    For i = 1 To actLast - expLast
        If Len(modUtilities.CellText(ids(i))) > 0 Or Not IsBlankValue(sts(i)) Then
            n = n + 1
            If firstFound = 0 Then firstFound = expLast + i
            lastFound = expLast + i
        End If
    Next i
    CountBelowRange = n
End Function

' Rows with an ID, a formula in the status cell or a non-blank status, counted cell by cell
' (an access path that is independent of the block read used by the scan).
Private Function CountKeyRowsOnSheet(ByVal ws As Worksheet, ByVal firstRow As Long, ByVal lastRow As Long) As Long
    Dim r As Long, n As Long
    Dim hasKey As Boolean
    For r = firstRow To lastRow
        hasKey = (Len(modUtilities.CellText(ws.Cells(r, modApplications.APP_COL_ID).Value)) > 0)
        If Not hasKey Then hasKey = Not IsBlankValue(ws.Cells(r, modApplications.APP_COL_STATUS).Value)
        If Not hasKey Then hasKey = (ws.Cells(r, modApplications.APP_COL_STATUS).HasFormula = True)
        If hasKey Then n = n + 1
    Next r
    CountKeyRowsOnSheet = n
End Function

' Number of rows of the range that is to be read (0 when nothing is to be read).
Private Function ReadRangeSize(ByVal pf As Variant) As Long
    If CLng(pf(PF_READ_FIRST)) > 0 And CLng(pf(PF_READ_LAST)) >= CLng(pf(PF_READ_FIRST)) Then
        ReadRangeSize = CLng(pf(PF_READ_LAST)) - CLng(pf(PF_READ_FIRST)) + 1
    End If
End Function

' A text if the preflight forbids to continue (the report must not look complete), else "".
Public Function PreflightAbortReason(ByVal pf As Variant) As String
    PreflightAbortReason = ""
    If Len(CStr(pf(PF_READ_ERROR))) > 0 Then
        PreflightAbortReason = CStr(pf(PF_READ_ERROR))
    ElseIf CLng(pf(PF_OUT_OF_RANGE)) > 0 Then
        PreflightAbortReason = pf(PF_OUT_OF_RANGE) & " row(s) with an ID or a status lie outside the expected range (rows " & _
            pf(PF_OOR_FIRST) & "-" & pf(PF_OOR_LAST) & ", expected rows " & pf(PF_EXP_FIRST) & "-" & pf(PF_EXP_LAST) & _
            "); a dry run that ignores them would look complete although it is not"
    ElseIf CLng(pf(PF_ROWS_READ)) <> ReadRangeSize(pf) Then
        PreflightAbortReason = "row count mismatch: " & pf(PF_ROWS_READ) & " row(s) were read but the range " & _
            pf(PF_READ_FIRST) & "-" & pf(PF_READ_LAST) & " has " & ReadRangeSize(pf)
    ElseIf CLng(pf(PF_ROWS_READ)) <> CLng(pf(PF_ROWS_CLASSIFIED)) + CLng(pf(PF_ROWS_SKIPPED)) Then
        PreflightAbortReason = "row count mismatch: rows read " & pf(PF_ROWS_READ) & " <> classified " & _
            pf(PF_ROWS_CLASSIFIED) & " + blank rows skipped " & pf(PF_ROWS_SKIPPED)
    ElseIf CLng(pf(PF_INDEP_COUNT)) <> CLng(pf(PF_ROWS_CLASSIFIED)) Then
        PreflightAbortReason = "row count mismatch: the independent cell-by-cell count finds " & pf(PF_INDEP_COUNT) & _
            " row(s) with an ID or status, the scan classified " & pf(PF_ROWS_CLASSIFIED)
    End If
End Function

' The warnings of the preflight, one per line ("  - text"); "" if there is none.
Public Function PreflightWarnings(ByVal pf As Variant) As String
    Dim s As String
    If StrComp(CStr(pf(PF_FILTER_APPLIED)), PF_YES, vbBinaryCompare) = 0 Then
        s = s & "  - a filter is applied; rows hidden by it are still read and classified" & vbLf
    ElseIf StrComp(CStr(pf(PF_FILTER_APPLIED)), PF_UNKNOWN, vbBinaryCompare) = 0 Then
        s = s & "  - whether a filter is applied could not be determined in this environment (Unknown)" & vbLf
    End If
    If StrComp(CStr(pf(PF_TABLE_FILTER)), PF_UNKNOWN, vbBinaryCompare) = 0 Then
        s = s & "  - the filter state of Excel tables could not be determined in this environment (Unknown)" & vbLf
    End If
    If CLng(pf(PF_HIDDEN)) > 0 Then
        s = s & "  - " & pf(PF_HIDDEN) & " hidden row(s) in the range read (cause: " & pf(PF_HIDDEN_CAUSE) & "); they were read" & vbLf
    End If
    If CLng(pf(PF_HIDDEN_UNREADABLE)) > 0 Then
        s = s & "  - the Hidden property of " & pf(PF_HIDDEN_UNREADABLE) & " row(s) could not be read" & vbLf
    End If
    If StrComp(CStr(pf(PF_SHEET_PROT)), PF_YES, vbBinaryCompare) = 0 Then
        s = s & "  - the worksheet is protected; a later migration must handle the protection" & vbLf
    ElseIf StrComp(CStr(pf(PF_SHEET_PROT)), PF_UNKNOWN, vbBinaryCompare) = 0 Then
        s = s & "  - the worksheet protection could not be determined (Unknown)" & vbLf
    End If
    If StrComp(CStr(pf(PF_WB_PROT)), PF_YES, vbBinaryCompare) = 0 Then
        s = s & "  - the workbook structure is protected" & vbLf
    ElseIf StrComp(CStr(pf(PF_WB_PROT)), PF_UNKNOWN, vbBinaryCompare) = 0 Then
        s = s & "  - the workbook structure protection could not be determined (Unknown)" & vbLf
    End If
    Select Case CStr(pf(PF_LOCKED))
        Case PF_LOCK_ALL
            s = s & "  - all status cells are locked" & vbLf
        Case PF_LOCK_MIXED
            s = s & "  - the status cells are partly locked and partly unlocked (Mixed)" & vbLf
        Case PF_UNKNOWN
            s = s & "  - the Locked state of the status cells could not be determined (Unknown)" & vbLf
    End Select
    If CLng(pf(PF_ID_NO_STATUS)) > 0 Then
        s = s & "  - " & pf(PF_ID_NO_STATUS) & " row(s) have an ID but no status" & vbLf
    End If
    If CLng(pf(PF_STATUS_NO_ID)) > 0 Then
        s = s & "  - " & pf(PF_STATUS_NO_ID) & " row(s) have a status but no ID" & vbLf
    End If
    PreflightWarnings = s
End Function

Private Function PfLine(ByVal caption As String, ByVal value As String) As String
    PfLine = "  " & caption & Space$(30 - Len(caption)) & ": " & value & vbLf
End Function

Private Function RangeText(ByVal firstRow As Long, ByVal lastRow As Long) As String
    If lastRow < firstRow Then
        RangeText = "(none)"
    Else
        RangeText = "rows " & firstRow & "-" & lastRow
    End If
End Function

' The warnings as a report section ("none" if there is no warning).
Public Function PreflightWarningsSection(ByVal pf As Variant) As String
    Dim w As String
    w = PreflightWarnings(pf)
    If Len(w) = 0 Then
        PreflightWarningsSection = vbLf & "PREFLIGHT WARNINGS (0)" & vbLf & "  none" & vbLf
    Else
        PreflightWarningsSection = vbLf & "PREFLIGHT WARNINGS" & vbLf & w
    End If
End Function

' The preflight as a report section.
Public Function PreflightReportSection(ByVal pf As Variant) As String
    Dim s As String
    s = vbLf & "PREFLIGHT (read-only inspection; Unknown = the host application cannot tell)" & vbLf
    s = s & PfLine("Worksheet AutoFilter", CStr(pf(PF_AUTOFILTER)))
    s = s & PfLine("Filter applied (sheet)", CStr(pf(PF_FILTER_MODE)))
    s = s & PfLine("Filter applied (table)", CStr(pf(PF_TABLE_FILTER)))
    s = s & PfLine("Filter applied", CStr(pf(PF_FILTER_APPLIED)))
    s = s & PfLine("Hidden rows", pf(PF_HIDDEN) & " (cause: " & pf(PF_HIDDEN_CAUSE) & ")")
    s = s & PfLine("Worksheet protected", CStr(pf(PF_SHEET_PROT)))
    s = s & PfLine("Workbook structure protected", CStr(pf(PF_WB_PROT)))
    s = s & PfLine("Status cells locked", CStr(pf(PF_LOCKED)))
    s = s & PfLine("Expected row range", RangeText(pf(PF_EXP_FIRST), pf(PF_EXP_LAST)))
    s = s & PfLine("Last row with data", IIf(CLng(pf(PF_ACT_LAST)) = 0, "(none)", "row " & pf(PF_ACT_LAST)))
    s = s & PfLine("Range read", RangeText(pf(PF_READ_FIRST), pf(PF_READ_LAST)))
    s = s & PfLine("Rows read", CStr(pf(PF_ROWS_READ)))
    s = s & PfLine("Rows classified", CStr(pf(PF_ROWS_CLASSIFIED)))
    s = s & PfLine("Blank rows skipped", CStr(pf(PF_ROWS_SKIPPED)))
    s = s & PfLine("ID without status", CStr(pf(PF_ID_NO_STATUS)))
    s = s & PfLine("Status without ID", CStr(pf(PF_STATUS_NO_ID)))
    s = s & PfLine("Rows outside expected range", CStr(pf(PF_OUT_OF_RANGE)))
    PreflightReportSection = s & PreflightWarningsSection(pf)
End Function

' Reads the sheets and classifies every examined row.  NOTHING IS WRITTEN.
'   res        result array (1..rows, 1..MIG_F_COUNT) or Empty when no row was examined
'   errorText  filled when the function returns False (res stays Empty)
'   scope      short description of what was examined
'   explicitMap mapping table (Empty = none)
'   pf         preflight record (see NewPreflight; filled as far as the scan got)
'   rowCap     TEST SEAM (0 = production capacity DATA_MAX_ROWS, see MigrationRowRange)
' A row is examined if it has an ID, a formula in the status cell or a non-blank
' status; completely blank rows between data rows are skipped.  Hidden and filtered rows are read.
Public Function StatusMigrationScanEx(ByRef res As Variant, ByRef errorText As String, _
                                      ByRef scope As String, ByVal explicitMap As Variant, _
                                      ByRef pf As Variant, Optional ByVal rowCap As Long = 0) As Boolean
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
    Dim nIdNoStatus As Long, nStatusNoId As Long, nOor As Long, nSkipped As Long
    Dim oorFirst As Long, oorLast As Long, unreadable As Long
    Dim item As Variant
    Dim v As Variant
    Dim idText As String
    Dim cur As String
    Dim cls As String, proposed As String, reason As String, kind As String
    Dim ok As Boolean

    StatusMigrationScanEx = False
    res = Empty
    errorText = ""
    scope = ""
    pf = NewPreflight()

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

    ' --- preflight: states and ranges (nothing is changed) ---
    ReadSheetStates wsApp, pf
    MigrationRowRange wsApp, pf, rowCap
    firstRow = CLng(pf(PF_READ_FIRST))
    lastRow = CLng(pf(PF_READ_LAST))
    nOor = CountBelowRange(wsApp, CLng(pf(PF_EXP_LAST)), CLng(pf(PF_ACT_LAST)), oorFirst, oorLast, problem)
    If Len(problem) > 0 Then
        pf(PF_READ_ERROR) = problem
        errorText = problem
        Exit Function
    End If
    pf(PF_OUT_OF_RANGE) = nOor
    pf(PF_OOR_FIRST) = oorFirst
    pf(PF_OOR_LAST) = oorLast
    If nOor > 0 Then
        errorText = PreflightAbortReason(pf)
        Exit Function
    End If

    If lastRow >= firstRow Then
        ok = True
        On Error Resume Next
        vals = modUtilities.ReadRows(wsApp, firstRow, lastRow, modApplications.APP_COL_STATUS)
        If Err.Number <> 0 Then
            problem = "the data range rows " & firstRow & "-" & lastRow & " could not be read (error " & Err.Number & ")"
            Err.Clear
            ok = False
        End If
        On Error GoTo 0
        If Not ok Or Not IsArray(vals) Then
            If ok Then problem = "the data range rows " & firstRow & "-" & lastRow & " returned no values"
            pf(PF_READ_ERROR) = problem
            errorText = problem
            Exit Function
        End If
        pf(PF_ROWS_READ) = UBound(vals, 1)
        pf(PF_HIDDEN) = ReadHiddenRows(wsApp, firstRow, lastRow, unreadable)
        pf(PF_HIDDEN_UNREADABLE) = unreadable
        pf(PF_LOCKED) = ReadStatusLock(wsApp, firstRow, lastRow)
        pf(PF_INDEP_COUNT) = CountKeyRowsOnSheet(wsApp, firstRow, lastRow)
    Else
        pf(PF_LOCKED) = PF_NA
    End If
    pf(PF_HIDDEN_CAUSE) = HiddenRowsCause(CLng(pf(PF_HIDDEN)), CLng(pf(PF_HIDDEN_UNREADABLE)), CStr(pf(PF_FILTER_APPLIED)))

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
            If take(i) Then
                n = n + 1
                If Len(idText) > 0 And Not fml(i) And IsBlankValue(v) Then nIdNoStatus = nIdNoStatus + 1
                If Len(idText) = 0 Then nStatusNoId = nStatusNoId + 1
            Else
                nSkipped = nSkipped + 1
            End If
        Next i
    End If
    pf(PF_ROWS_CLASSIFIED) = n
    pf(PF_ROWS_SKIPPED) = nSkipped
    pf(PF_ID_NO_STATUS) = nIdNoStatus
    pf(PF_STATUS_NO_ID) = nStatusNoId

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

    scope = "Sheet """ & modUtilities.SH_APPLICATIONS & """: " & n & " row(s) examined (" & _
            RangeText(firstRow, lastRow) & " read), status column " & modUtilities.ColLetter(modApplications.APP_COL_STATUS) & _
            " (" & modApplications.APP_COL_STATUS & ")." & vbLf & _
            "Status list: sheet """ & modUtilities.SH_LISTS & """ column " & _
            modUtilities.ColLetter(modUtilities.LIST_COL_STATUS) & ": " & (nOfficial + nCustom) & _
            " entries (" & nOfficial & " official, " & nCustom & " custom)." & vbLf & _
            "Explicit mapping entries: " & StatusMapEntryCount(explicitMap) & "."

    problem = PreflightAbortReason(pf)
    If Len(problem) > 0 Then
        res = Empty
        errorText = problem
        Exit Function
    End If
    StatusMigrationScanEx = True
End Function

' Same as StatusMigrationScanEx without the preflight record (kept for the phase 4 callers).
Public Function StatusMigrationScan(ByRef res As Variant, ByRef errorText As String, _
                                    ByRef scope As String, ByVal explicitMap As Variant) As Boolean
    Dim pf As Variant
    StatusMigrationScan = StatusMigrationScanEx(res, errorText, scope, explicitMap, pf)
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

Private Function BuildReport(ByVal res As Variant, ByVal scope As String, ByVal pf As Variant) As String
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

    s = s & PreflightReportSection(pf)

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
    Dim pf As Variant
    Dim errText As String, scope As String
    Dim mapping As Variant
    If IsMissing(explicitMap) Then
        mapping = ApprovedStatusMap()
    Else
        mapping = explicitMap
    End If
    If Not StatusMigrationScanEx(res, errText, scope, mapping, pf) Then
        StatusMigrationDryRunReport = "DRY RUN ABORTED: " & errText & vbLf & "Nothing was changed."
        If CLng(pf(PF_EXP_FIRST)) > 0 Then
            StatusMigrationDryRunReport = StatusMigrationDryRunReport & vbLf & PreflightReportSection(pf)
        End If
        Exit Function
    End If
    StatusMigrationDryRunReport = BuildReport(res, scope, pf)
End Function
