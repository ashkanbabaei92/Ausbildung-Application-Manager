Attribute VB_Name = "modTestStatusMigration"
Option Explicit
'===============================================================================
' Tests for modStatusMigration (READ-ONLY dry run, phase 4).
'
'   TestStatusMigrationPureReport   pure checks of ClassifyStatus and the helpers
'                                   (no worksheets; listed in CALLS.txt)
'   TestStatusMigrationSheetReport  builds a synthetic workbook content in the sheets
'                                   "Bewerbungen" and "Listen", runs the REAL dry run
'                                   (scan + report) several times and proves that
'                                   nothing in the workbook changed.  Needs the two
'                                   sheets; not in CALLS.txt (it writes the TEST data).
'
' All expected texts are written out literally on purpose (not taken from modStatus).
'===============================================================================

Private m_Fails As String
Private m_Total As Long
Private m_Prop As String
Private m_Reason As String
Private m_Kind As String
Private m_Scen As Long

Private m_ExpCls(1 To 80) As String
Private m_ExpProp(1 To 80) As String
Private m_ExpN As Long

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

Private Function Ae() As String
    Ae = ChrW(228)
End Function

Private Function Ue() As String
    Ue = ChrW(252)
End Function

Private Function Inquiry() As String
    Inquiry = "R" & ChrW(252) & "ckfrage"
End Function

Private Function Withdrawn() As String
    Withdrawn = "Zur" & ChrW(252) & "ckgezogen"
End Function

Private Function Interview() As String
    Interview = "Vorstellungsgespr" & ChrW(228) & "ch"
End Function

Private Function Confirmation() As String
    Confirmation = "Eingangsbest" & ChrW(228) & "tigung"
End Function

' The ten official statuses plus custom entries, as Listen column A would contain them.
Private Function ListWith(ByVal extra As Variant) As Variant
    Dim res() As String
    Dim officialList As Variant
    Dim i As Long, n As Long
    officialList = Array("Entwurf", "Beworben", Confirmation(), Inquiry(), Interview(), "Probearbeit", _
                 "Zusage", "Absage", Withdrawn(), "Keine Antwort")
    n = 10
    If IsArray(extra) Then n = n + UBound(extra) + 1
    ReDim res(0 To n - 1)
    For i = 0 To 9
        res(i) = CStr(officialList(i))
    Next i
    If IsArray(extra) Then
        For i = 0 To UBound(extra)
            res(10 + i) = CStr(extra(i))
        Next i
    End If
    ListWith = res
End Function

Private Function Cls(ByVal v As Variant, ByVal lst As Variant) As String
    Cls = modStatusMigration.ClassifyStatus(v, False, lst, Empty, m_Prop, m_Reason, m_Kind)
End Function

Private Sub ExpectCls(ByVal v As Variant, ByVal lst As Variant, ByVal wantClass As String, _
                      ByVal wantProposed As String, ByVal caseName As String)
    Dim c As String
    Dim convertible As Boolean
    Dim hasProposal As Boolean
    c = Cls(v, lst)
    Check c = wantClass, caseName & ": class " & c & " expected " & wantClass & " (" & m_Reason & ")"
    Check m_Prop = wantProposed, caseName & ": proposed [" & m_Prop & "] expected [" & wantProposed & "]"
    Check Len(m_Reason) > 0, caseName & ": a reason is given"
    hasProposal = (Len(m_Prop) > 0)
    convertible = (wantClass = "Normalizable" Or wantClass = "Explicit Mapping")
    Check hasProposal = convertible, caseName & ": a value is proposed only for Normalizable / Explicit Mapping"
End Sub


Public Function TestStatusMigrationPureReport() As String
    Dim lst As Variant, lst2 As Variant, mp As Variant
    Dim item As Variant
    Dim c As String
    Dim problem As String
    Dim big As String
    Dim spaced As String
    m_Fails = "": m_Total = 0
    lst = ListWith(Array("Wartelist", "Absage intern"))

    ' --- A. unchanged -------------------------------------------------------------------
    For Each item In ListWith(Empty)
        ExpectCls item, lst, "Unchanged", "", "official " & item
    Next item
    ' --- B. normalisable ----------------------------------------------------------------
    ExpectCls "beworben", lst, "Normalizable", "Beworben", "lower case"
    ExpectCls "BEWORBEN", lst, "Normalizable", "Beworben", "upper case"
    ExpectCls "bEwOrBeN", lst, "Normalizable", "Beworben", "mixed case"
    ExpectCls "  Absage", lst, "Normalizable", "Absage", "leading blanks"
    ExpectCls "Absage   ", lst, "Normalizable", "Absage", "trailing blanks"
    ExpectCls "Keine    Antwort", lst, "Normalizable", "Keine Antwort", "repeated blanks"
    ExpectCls "Keine" & vbTab & "Antwort", lst, "Normalizable", "Keine Antwort", "tab inside"
    ExpectCls "Zusage" & vbTab, lst, "Normalizable", "Zusage", "trailing tab"
    ExpectCls vbTab & "Zusage", lst, "Normalizable", "Zusage", "leading tab"
    ExpectCls "Keine" & ChrW(160) & "Antwort", lst, "Normalizable", "Keine Antwort", "non-breaking blank inside"
    ExpectCls ChrW(160) & "Absage" & ChrW(160), lst, "Normalizable", "Absage", "non-breaking blanks around"
    ExpectCls "Keine" & ChrW(160) & " " & vbTab & "Antwort", lst, "Normalizable", "Keine Antwort", "mixed whitespace run"
    ExpectCls "Absage" & vbLf, lst, "Normalizable", "Absage", "trailing line break"
    ExpectCls "Rueckfrage", lst, "Normalizable", Inquiry(), "Rueckfrage -> Rueckfrage with umlaut"
    ExpectCls "rueckfrage", lst, "Normalizable", Inquiry(), "rueckfrage lower"
    ExpectCls "RUECKFRAGE", lst, "Normalizable", Inquiry(), "RUECKFRAGE upper"
    ExpectCls "Zurueckgezogen", lst, "Normalizable", Withdrawn(), "Zurueckgezogen"
    ExpectCls "  zurueckgezogen ", lst, "Normalizable", Withdrawn(), "zurueckgezogen with blanks"
    ExpectCls "Vorstellungsgespraech", lst, "Normalizable", Interview(), "Vorstellungsgespraech"
    ExpectCls "Eingangsbestaetigung", lst, "Normalizable", Confirmation(), "Eingangsbestaetigung"
    ExpectCls "rueckfrage", lst, "Normalizable", Inquiry(), "again lower"
    ExpectCls "R" & ChrW(220) & "CKFRAGE", lst, "Normalizable", Inquiry(), "upper case with umlaut"
    ExpectCls "Ru" & ChrW(776) & "ckfrage", lst, "Normalizable", Inquiry(), "decomposed umlaut (u + combining diaeresis)"
    ' the exact official spelling with different case is NOT unchanged
    Check Cls("absage", lst) <> "Unchanged", "case difference is not Unchanged"
    Check Cls(" Absage", lst) <> "Unchanged", "leading blank is not Unchanged"

    ' --- no guessing: a near miss is never converted -----------------------------------------
    ExpectCls "Zusicherung", lst, "Unknown", "", "Zusicherung is not Zusage"
    ExpectCls "Ruckfrage", lst, "Unknown", "", "missing letter is not Rueckfrage"
    ExpectCls "Absagen", lst, "Unknown", "", "Absagen is not Absage"
    ExpectCls "Beworben2", lst, "Unknown", "", "Beworben2 is not Beworben"
    ExpectCls "Zurueck gezogen", lst, "Unknown", "", "blank inside a word is not removed"
    ExpectCls "KeineAntwort", lst, "Unknown", "", "missing blank is not added"
    ExpectCls "Absage?", lst, "Unknown", "", "punctuation"
    ExpectCls "Unbekannt", lst, "Unknown", "", "unknown text"
    ExpectCls "Eingeladen", lst, "Unknown", "", "semantic old name is not guessed"
    ExpectCls "Rueckfrage" & "x", lst, "Unknown", "", "extra letter"

    ' --- D. custom ----------------------------------------------------------------------------
    ExpectCls "Wartelist", lst, "Custom", "", "custom status"
    ExpectCls "Absage intern", lst, "Custom", "", "custom status near an official name"
    ExpectCls "wartelist", lst, "Custom", "", "custom status in other case is kept (not converted)"
    ExpectCls "Wartelist ", lst, "Custom", "", "custom status with trailing blank is kept"
    ' without the list entry the same text is unknown
    ExpectCls "Wartelist", ListWith(Empty), "Unknown", "", "same text, not in the list"
    ExpectCls "Absage intern", ListWith(Empty), "Unknown", "", "near official, not in the list"

    ' --- F. empty -------------------------------------------------------------------------------
    ExpectCls Empty, lst, "Empty", "", "Empty"
    ExpectCls Null, lst, "Empty", "", "Null"
    ExpectCls "", lst, "Empty", "", "empty text"
    ExpectCls "   ", lst, "Empty", "", "blanks only"
    ExpectCls vbTab & ChrW(160) & vbLf, lst, "Empty", "", "whitespace only"

    ' --- E. unknown kinds: number, Boolean, error, formula, array ----------------------------------
    c = Cls(42, lst)
    Check c = "Unknown" And m_Kind = "Number" And Len(m_Prop) = 0, "number: " & c & " " & m_Kind
    c = Cls(4.5, lst)
    Check c = "Unknown" And m_Kind = "Number", "double: " & c & " " & m_Kind
    c = Cls(True, lst)
    Check c = "Unknown" And m_Kind = "Boolean", "Boolean: " & c & " " & m_Kind
    c = Cls(DateSerial(2026, 12, 7), lst)
    Check c = "Unknown" And m_Kind = "Date", "date: " & c & " " & m_Kind
    c = Cls(CVErr(2042), lst)
    Check c = "Unknown" And m_Kind = "Error" And Len(m_Prop) = 0, "error value: " & c & " " & m_Kind
    c = Cls(Array("Absage"), lst)
    Check c = "Unknown" And Len(m_Prop) = 0, "array: " & c
    ' a number whose text equals nothing; a number never becomes a status
    c = Cls(0, lst)
    Check c = "Unknown" And m_Kind = "Number", "zero is a number, not empty: " & c
    ' formula: reported only, never proposed - even if the value would be convertible
    c = modStatusMigration.ClassifyStatus("absage", True, lst, Empty, m_Prop, m_Reason, m_Kind)
    Check c = "Unknown" And m_Kind = "Formula" And Len(m_Prop) = 0, "formula with convertible value: " & c & " " & m_Kind
    c = modStatusMigration.ClassifyStatus("Absage", True, lst, Empty, m_Prop, m_Reason, m_Kind)
    Check c = "Unknown" And m_Kind = "Formula" And Len(m_Prop) = 0, "formula with official value: " & c
    c = modStatusMigration.ClassifyStatus(Empty, True, lst, Empty, m_Prop, m_Reason, m_Kind)
    Check c = "Unknown" And m_Kind = "Formula", "formula without value: " & c
    c = modStatusMigration.ClassifyStatus(CVErr(2007), True, lst, Empty, m_Prop, m_Reason, m_Kind)
    Check c = "Unknown" And m_Kind = "Formula", "formula returning an error: " & c

    ' --- target not in the list ------------------------------------------------------------------
    lst2 = Array("Entwurf", "Beworben", "Zusage", "Absage")
    ExpectCls "Rueckfrage", lst2, "Target Not In List", "", "target missing from the list"
    ExpectCls "ZURUECKGEZOGEN", lst2, "Target Not In List", "", "target missing (upper case)"
    ExpectCls "beworben", lst2, "Normalizable", "Beworben", "target present -> convertible"
    ExpectCls Inquiry(), lst2, "Unchanged", "", "official exact spelling stays Unchanged even if not in the list"
    Check InStr(m_Reason, "not in column A") > 0, "note about the missing list entry: " & m_Reason

    ' --- G. ambiguous ----------------------------------------------------------------------------
    ' custom status whose normalised spelling equals an official status
    ExpectCls "Rueckfrage", ListWith(Array("Rueckfrage")), "Ambiguous", "", "official + custom with the same key"
    ExpectCls "RUECKFRAGE", ListWith(Array("Rueckfrage")), "Ambiguous", "", "official + custom, other spelling"
    ExpectCls "absage", ListWith(Array("ABSAGE")), "Ambiguous", "", "custom differs from an official status only in case"
    ExpectCls "Absage", ListWith(Array("ABSAGE")), "Unchanged", "", "exact official spelling stays Unchanged"
    ' two custom statuses with the same key
    ExpectCls "wartelist", ListWith(Array("Wartelist", "WARTELIST")), "Ambiguous", "", "two custom statuses, same key"
    ExpectCls "Wart" & Ae() & "list", ListWith(Array("Waertelist", "Wartaelist")), "Custom", "", "different keys: only ONE custom entry matches, not ambiguous"
    ExpectCls "Wart" & Ae() & "list", ListWith(Array("Waertelist", "Wartelist")), "Unknown", "", "no custom entry has the same key"
    ' the same custom entry twice is one target, not an ambiguity
    ExpectCls "wartelist", ListWith(Array("Wartelist", "Wartelist")), "Custom", "", "same custom entry twice"

    ' --- two OFFICIAL statuses with the same normalised key (impossible with the real list, so the
    '     list of official spellings is passed in through ClassifyStatusWith) -> Ambiguous -----------
    Dim synth As Variant
    synth = Array("Absage", "Rueckfrage", "R" & ChrW(252) & "ckfrage")
    c = modStatusMigration.ClassifyStatusWith(synth, "RUECKFRAGE", False, synth, Empty, m_Prop, m_Reason, m_Kind)
    Check c = "Ambiguous" And Len(m_Prop) = 0, "two official statuses with one key: " & c & " " & m_Reason
    c = modStatusMigration.ClassifyStatusWith(synth, "rueckfrage", False, synth, Empty, m_Prop, m_Reason, m_Kind)
    Check c = "Ambiguous" And Len(m_Prop) = 0, "two official statuses with one key (lower): " & c
    c = modStatusMigration.ClassifyStatusWith(synth, "Rueckfrage", False, synth, Empty, m_Prop, m_Reason, m_Kind)
    Check c = "Unchanged", "the exact spelling of either official status is still Unchanged: " & c
    c = modStatusMigration.ClassifyStatusWith(synth, "absage ", False, synth, Empty, m_Prop, m_Reason, m_Kind)
    Check c = "Normalizable" And m_Prop = "Absage", "an unrelated status is not affected by the collision: " & c
    c = modStatusMigration.ClassifyStatusWith(modStatus.OfficialStatuses(), "rueckfrage", False, ListWith(Empty), _
                                              Empty, m_Prop, m_Reason, m_Kind)
    Check c = "Normalizable" And m_Prop = Inquiry(), "ClassifyStatusWith with the real list = ClassifyStatus: " & c
    ' the real official list has no key collision at all (so Ambiguous never comes from it)
    Dim nAmb As Long
    For Each item In ListWith(Empty)
        c = Cls(LCase$(CStr(item)), ListWith(Empty))
        If c = "Ambiguous" Then nAmb = nAmb + 1
    Next item
    Check nAmb = 0, "no official status is ambiguous with the real list"

    ' --- C. explicit mapping (a table is passed in - the built-in table is empty) -------------------
    Check Not IsArray(modStatusMigration.ApprovedStatusMap()), "the confirmed mapping table is empty"
    Check modStatusMigration.StatusMapEntryCount(modStatusMigration.ApprovedStatusMap()) = 0, "0 entries"
    mp = Array(Array("Eingeladen", Interview()), Array("Offen", "Beworben"), Array("Nirgends", "Gibtsnicht"))
    c = modStatusMigration.ClassifyStatus("Eingeladen", False, lst, mp, m_Prop, m_Reason, m_Kind)
    Check c = "Explicit Mapping" And m_Prop = Interview(), "explicit mapping: " & c & " -> " & m_Prop
    c = modStatusMigration.ClassifyStatus("  EINGELADEN ", False, lst, mp, m_Prop, m_Reason, m_Kind)
    Check c = "Explicit Mapping" And m_Prop = Interview(), "explicit mapping, other spelling: " & c
    c = modStatusMigration.ClassifyStatus("Nirgends", False, lst, mp, m_Prop, m_Reason, m_Kind)
    Check c = "Target Not In List" And Len(m_Prop) = 0, "mapping target not in the list: " & c
    c = modStatusMigration.ClassifyStatus("Eingeladen", False, lst, Empty, m_Prop, m_Reason, m_Kind)
    Check c = "Unknown", "without a table the same value is Unknown: " & c
    c = modStatusMigration.ClassifyStatus("Wartelist", False, lst, Array(Array("Wartelist", "Absage")), m_Prop, m_Reason, m_Kind)
    Check c = "Custom" And Len(m_Prop) = 0, "a custom status is never remapped: " & c
    c = modStatusMigration.ClassifyStatus("Beworben", False, lst, Array(Array("Beworben", "Absage")), m_Prop, m_Reason, m_Kind)
    Check c = "Unchanged" And Len(m_Prop) = 0, "an official status is never remapped: " & c
    c = modStatusMigration.ClassifyStatus("Eingeladen", False, lst, _
        Array(Array("Eingeladen", "Absage"), Array("eingeladen", "Zusage")), m_Prop, m_Reason, m_Kind)
    Check c = "Ambiguous" And Len(m_Prop) = 0, "mapping with two targets: " & c
    c = modStatusMigration.ClassifyStatus("Eingeladen", False, lst, _
        Array(Array("Eingeladen", "Absage"), Array("eingeladen", "ABSAGE")), m_Prop, m_Reason, m_Kind)
    Check c = "Ambiguous", "mapping targets differing only in case are still two distinct texts: " & c
    c = modStatusMigration.ClassifyStatus("Eingeladen", False, lst, _
        Array(Array("Eingeladen", "Absage"), Array("Eingeladen", "Absage")), m_Prop, m_Reason, m_Kind)
    Check c = "Explicit Mapping", "the same mapping twice is one target: " & c
    ' validation of a mapping table
    Check modStatusMigration.ValidateStatusMap(Empty, problem), "Empty table is valid"
    Check modStatusMigration.ValidateStatusMap(mp, problem), "good table is valid: " & problem
    Check Not modStatusMigration.ValidateStatusMap("x", problem), "text is not a table"
    Check Not modStatusMigration.ValidateStatusMap(Array("a", "b"), problem), "flat array is not a table"
    Check Not modStatusMigration.ValidateStatusMap(Array(Array("a")), problem), "pair with one element"
    Check Not modStatusMigration.ValidateStatusMap(Array(Array("a", "")), problem), "empty target"
    Check Not modStatusMigration.ValidateStatusMap(Array(Array("", "Absage")), problem), "empty source"
    Check Not modStatusMigration.ValidateStatusMap(Array(Array("absage", "Zusage")), problem), "official source is rejected"
    Check Len(problem) > 0, "problem text given"
    Check Not modStatusMigration.ValidateStatusMap(Array(Array("Rueckfrage", "Zusage")), problem), "spelling variant of an official status as source"

    ' --- text helpers ------------------------------------------------------------------------------
    Check modStatusMigration.CollapseWhitespace("  a  b ") = "a b", "CollapseWhitespace basic"
    Check modStatusMigration.CollapseWhitespace(vbTab & "a" & ChrW(160) & ChrW(160) & "b" & vbCrLf) = "a b", "CollapseWhitespace tab/nbsp/crlf"
    Check modStatusMigration.CollapseWhitespace("   ") = "", "CollapseWhitespace blanks only"
    Check modStatusMigration.CollapseWhitespace("") = "", "CollapseWhitespace empty"
    Check modStatusMigration.CollapseWhitespace("ab") = "ab", "CollapseWhitespace unchanged text"
    Check modStatusMigration.StatusComparisonKey("  R" & Ue() & "CKfrage ") = "rueckfrage", "comparison key umlaut"
    Check modStatusMigration.StatusComparisonKey("Rueckfrage") = modStatusMigration.StatusComparisonKey(Inquiry()), "ASCII form and umlaut form share a key"
    Check modStatusMigration.StatusComparisonKey("Gro" & ChrW(223) & "e") = "grosse", "sharp s"
    Check modStatusMigration.StatusComparisonKey("Zusage") <> modStatusMigration.StatusComparisonKey("Zusicherung"), "different statuses, different keys"
    ' the official statuses have 10 different keys (no collision among the official ones)
    Dim i As Long, j As Long
    Dim off As Variant
    off = ListWith(Empty)
    For i = 0 To 9
        For j = i + 1 To 9
            Check modStatusMigration.StatusComparisonKey(CStr(off(i))) <> modStatusMigration.StatusComparisonKey(CStr(off(j))), _
                  "official keys differ: " & off(i) & " / " & off(j)
        Next j
    Next i
    ' inputs are never modified
    spaced = "  absage "
    c = Cls(spaced, lst)
    Check spaced = "  absage ", "the input text is not modified"
    big = "Keine" & ChrW(160) & "Antwort"
    c = Cls(big, lst)
    Check big = "Keine" & ChrW(160) & "Antwort", "the input text with nbsp is not modified"

    TestStatusMigrationPureReport = Report()
End Function

'-------------------------------------------------------------------------------
' Worksheet part
'-------------------------------------------------------------------------------

Private Function CellSig(ByVal ws As Worksheet, ByVal r As Long, ByVal c As Long) As String
    Dim v As Variant
    Dim f As String
    v = ws.Cells(r, c).Value
    f = CStr(ws.Cells(r, c).Formula)
    If IsError(v) Then
        CellSig = "E|" & f
    ElseIf IsEmpty(v) Then
        CellSig = "-|" & f
    Else
        CellSig = VarType(v) & ":" & CStr(v) & "|" & f
    End If
End Function

' A text that contains the content of every cell of both sheets, the sheet names and the sheet count.
Private Function Snapshot() As String
    Dim ws As Worksheet
    Dim r As Long, c As Long
    Dim s As String
    s = "sheets=" & ThisWorkbook.Worksheets.Count
    For Each ws In ThisWorkbook.Worksheets
        s = s & vbLf & "[" & ws.Name & "]"
        If StrComp(ws.Name, "Bewerbungen", vbBinaryCompare) = 0 Then
            For r = 1 To 60
                For c = 1 To 22
                    s = s & CellSig(ws, r, c) & ";"
                Next c
                s = s & vbLf
            Next r
        ElseIf StrComp(ws.Name, "Listen", vbBinaryCompare) = 0 Then
            For r = 1 To 60
                For c = 1 To 12
                    s = s & CellSig(ws, r, c) & ";"
                Next c
                s = s & vbLf
            Next r
        End If
    Next ws
    Snapshot = s
End Function

Private Sub FillList(ByVal wl As Worksheet, ByVal listCol As Long, ByVal items As Variant)
    Dim r As Long, i As Long
    For r = 5 To 54
        wl.Cells(r, listCol).ClearContents
    Next r
    If Not IsArray(items) Then Exit Sub
    i = 0
    For r = 5 To 5 + UBound(items)
        wl.Cells(r, listCol).Value = items(i)
        i = i + 1
    Next r
End Sub

Private Sub PutHeaders(ByVal ws As Worksheet)
    Dim h As Variant
    Dim c As Long
    h = modApplications.AppHeaders()
    For c = 1 To modApplications.APP_COL_COUNT
        ws.Cells(4, c).Value = h(c - 1)
    Next c
End Sub

' Writes one application row n (1 = sheet row 5) and records the expectation.
Private Sub PutRow(ByVal ws As Worksheet, ByVal n As Long, ByVal status As Variant, _
                   ByVal expCls As String, ByVal expProp As String)
    ws.Cells(4 + n, 1).Value = "B-" & Right$("0000" & n, 4)
    ws.Cells(4 + n, 2).Value = "Firma " & n
    If Not IsEmpty(status) Then ws.Cells(4 + n, modApplications.APP_COL_STATUS).Value = status
    m_ExpCls(n) = expCls
    m_ExpProp(n) = expProp
    If n > m_ExpN Then m_ExpN = n
End Sub

Private Sub PutFormulaRow(ByVal ws As Worksheet, ByVal n As Long, ByVal formula As String, _
                          ByVal expCls As String, ByVal expProp As String)
    ws.Cells(4 + n, 1).Value = "B-" & Right$("0000" & n, 4)
    ws.Cells(4 + n, 2).Value = "Firma " & n
    ws.Cells(4 + n, modApplications.APP_COL_STATUS).Formula = formula
    m_ExpCls(n) = expCls
    m_ExpProp(n) = expProp
    If n > m_ExpN Then m_ExpN = n
End Sub

Private Sub ClearAppRows(ByVal ws As Worksheet, ByVal firstRow As Long, ByVal lastRow As Long)
    Dim r As Long, c As Long
    For r = firstRow To lastRow
        For c = 1 To modApplications.APP_COL_COUNT
            ws.Cells(r, c).ClearContents
        Next c
    Next r
End Sub

Private Function CountExp(ByVal cls As String) As Long
    Dim i As Long, n As Long
    For i = 1 To m_ExpN
        If m_ExpCls(i) = cls Then n = n + 1
    Next i
    CountExp = n
End Function

' Runs the real scan and compares row by row with the expectations; returns the report text too.
Private Sub RunAndCompare(ByVal caseName As String, ByVal expectedTotal As Long, ByRef reportText As String)
    Dim res As Variant
    Dim errText As String, scope As String
    Dim i As Long, n As Long
    Dim before As String, after As String
    before = Snapshot()
    Check modStatusMigration.StatusMigrationScan(res, errText, scope, Empty), caseName & ": scan runs: " & errText
    reportText = modStatusMigration.StatusMigrationDryRunReport()
    after = Snapshot()
    Check before = after, caseName & ": the workbook is identical before and after the dry run"
    Check Len(before) > 1000, caseName & ": snapshot is not trivially empty"
    If Not IsArray(res) Then
        Check False, caseName & ": no result array"
        Exit Sub
    End If
    Check UBound(res, 1) = expectedTotal, caseName & ": " & UBound(res, 1) & " rows examined, expected " & expectedTotal
    For i = 1 To UBound(res, 1)
        n = CLng(res(i, modStatusMigration.MIG_F_ROW)) - 4
        If n >= 1 And n <= m_ExpN Then
            Check CStr(res(i, modStatusMigration.MIG_F_CLASS)) = m_ExpCls(n), _
                  caseName & ": row " & (n + 4) & " [" & CStr(res(i, modStatusMigration.MIG_F_CURRENT)) & "] class " & _
                  CStr(res(i, modStatusMigration.MIG_F_CLASS)) & " expected " & m_ExpCls(n)
            Check CStr(res(i, modStatusMigration.MIG_F_PROPOSED)) = m_ExpProp(n), _
                  caseName & ": row " & (n + 4) & " proposed [" & CStr(res(i, modStatusMigration.MIG_F_PROPOSED)) & "] expected [" & m_ExpProp(n) & "]"
            Check CStr(res(i, modStatusMigration.MIG_F_ID)) = "B-" & Right$("0000" & n, 4), caseName & ": ID of row " & (n + 4)
            Check CBool(res(i, modStatusMigration.MIG_F_CONVERTIBLE)) = (Len(m_ExpProp(n)) > 0), caseName & ": convertible flag row " & (n + 4)
        Else
            Check False, caseName & ": unexpected row " & res(i, modStatusMigration.MIG_F_ROW)
        End If
    Next i
End Sub

Private Function SummaryNumber(ByVal reportText As String, ByVal caption As String) As Long
    Dim p As Long, q As Long
    Dim t As String
    SummaryNumber = -1
    p = InStr(1, reportText, vbLf & "  " & caption, vbBinaryCompare)
    If p = 0 Then Exit Function
    p = InStr(p, reportText, ":", vbBinaryCompare)
    q = InStr(p, reportText, vbLf, vbBinaryCompare)
    t = Trim$(Mid$(reportText, p + 1, q - p - 1))
    t = Trim$(Left$(t, InStr(t & " ", " ") - 1))
    If IsNumeric(t) Then SummaryNumber = CLng(t)
End Function

Public Function TestStatusMigrationSheetReport() As String
    Dim ws As Worksheet, wl As Worksheet
    Dim rep As String
    Dim res As Variant
    Dim errText As String, scope As String
    Dim before As String
    Dim sheetCount As Long
    Dim total As Long, proposed As Long
    m_Fails = "": m_Total = 0: m_ExpN = 0
    Check modUtilities.SheetExists("Bewerbungen") And modUtilities.SheetExists("Listen"), "sheets exist"
    Set ws = modUtilities.GetSheet("Bewerbungen")
    Set wl = modUtilities.GetSheet("Listen")
    If ws Is Nothing Or wl Is Nothing Then
        TestStatusMigrationSheetReport = "FAIL: sheets missing"
        Exit Function
    End If
    sheetCount = ThisWorkbook.Worksheets.Count
    PutHeaders ws
    FillList wl, 1, ListWith(Array("Wartelist", "Absage intern"))
    FillList wl, 2, Array("Zusage", "Absage")

    ' --- scenario 1: every kind of value --------------------------------------------------------
    PutRow ws, 1, "Beworben", "Unchanged", ""
    PutRow ws, 2, "beworben", "Normalizable", "Beworben"
    PutRow ws, 3, "  Absage  ", "Normalizable", "Absage"
    PutRow ws, 4, "Keine    Antwort", "Normalizable", "Keine Antwort"
    PutRow ws, 5, "Zusage" & vbTab, "Normalizable", "Zusage"
    PutRow ws, 6, "Keine" & ChrW(160) & "Antwort", "Normalizable", "Keine Antwort"
    PutRow ws, 7, "Rueckfrage", "Normalizable", Inquiry()
    PutRow ws, 8, "Zurueckgezogen", "Normalizable", Withdrawn()
    PutRow ws, 9, "Wartelist", "Custom", ""
    PutRow ws, 10, "Absage intern", "Custom", ""
    PutRow ws, 11, "Unbekannt", "Unknown", ""
    PutRow ws, 12, "Zusicherung", "Unknown", ""
    PutRow ws, 13, Empty, "Empty", ""
    PutRow ws, 14, 42, "Unknown", ""
    PutFormulaRow ws, 15, "=""Absage""", "Unknown", ""
    PutFormulaRow ws, 16, "=1/0", "Unknown", ""
    PutRow ws, 17, "   ", "Empty", ""
    PutRow ws, 18, "VORSTELLUNGSGESPRAECH", "Normalizable", Interview()
    PutRow ws, 19, "eingangsbestaetigung", "Normalizable", Confirmation()
    PutRow ws, 20, "Ruckfrage", "Unknown", ""
    PutRow ws, 21, "Probearbeit", "Unchanged", ""
    PutRow ws, 22, "Entwurf", "Unchanged", ""
    PutRow ws, 23, "wartelist", "Custom", ""
    PutRow ws, 24, True, "Unknown", ""
    RunAndCompare "S1", 24, rep
    Check SummaryNumber(rep, "Total") = 24, "S1 report Total: " & SummaryNumber(rep, "Total")
    Check SummaryNumber(rep, "Unchanged") = CountExp("Unchanged"), "S1 report Unchanged " & SummaryNumber(rep, "Unchanged")
    Check SummaryNumber(rep, "Normalizable") = CountExp("Normalizable"), "S1 report Normalizable " & SummaryNumber(rep, "Normalizable")
    Check SummaryNumber(rep, "Explicit Mapping") = 0, "S1 report Explicit Mapping is 0"
    Check SummaryNumber(rep, "Custom") = CountExp("Custom"), "S1 report Custom " & SummaryNumber(rep, "Custom")
    Check SummaryNumber(rep, "Unknown") = CountExp("Unknown"), "S1 report Unknown " & SummaryNumber(rep, "Unknown")
    Check SummaryNumber(rep, "Empty") = CountExp("Empty"), "S1 report Empty " & SummaryNumber(rep, "Empty")
    Check SummaryNumber(rep, "Ambiguous") = 0, "S1 report Ambiguous 0"
    Check SummaryNumber(rep, "Target Not In List") = 0, "S1 report Target Not In List 0"
    Check SummaryNumber(rep, "Proposed Changes") = CountExp("Normalizable"), "S1 report Proposed Changes " & SummaryNumber(rep, "Proposed Changes")
    Check InStr(rep, "Consistency         : OK") > 0, "S1 consistency line OK"
    Check InStr(rep, "read-only") > 0, "S1 report says read-only"
    Check InStr(rep, "row 6 | ID B-0002") > 0 Or InStr(rep, "row 6 |") > 0, "S1 report lists row 6"
    Check InStr(rep, "[NBSP]") > 0, "S1 report shows the non-breaking blank visibly"
    Check InStr(rep, "[TAB]") > 0, "S1 report shows the tab visibly"
    Check InStr(rep, """Rueckfrage"" -> """ & Inquiry() & """") > 0, "S1 report lists Rueckfrage -> umlaut spelling"
    Check InStr(rep, "Zusicherung") > 0, "S1 report lists the unknown value Zusicherung"
    Check InStr(rep, "Zusicherung"" ->") = 0, "S1 Zusicherung is not converted"
    Check ThisWorkbook.Worksheets.Count = sheetCount, "S1 no sheet added (no report sheet)"

    ' the values really are still the legacy values (independent of the snapshot)
    Check CStr(ws.Cells(6, modApplications.APP_COL_STATUS).Value) = "beworben", "S1 row 6 still 'beworben'"
    Check CStr(ws.Cells(11, modApplications.APP_COL_STATUS).Value) = "Rueckfrage", "S1 row 11 still 'Rueckfrage'"
    Check CStr(ws.Cells(12, modApplications.APP_COL_STATUS).Value) = "Zurueckgezogen", "S1 row 12 still 'Zurueckgezogen'"
    Check CStr(ws.Cells(10, modApplications.APP_COL_STATUS).Value) = "Keine" & ChrW(160) & "Antwort", "S1 nbsp value untouched"
    Check ws.Cells(18, modApplications.APP_COL_STATUS).Value = 42, "S1 number untouched"
    Check Len(CStr(ws.Cells(19, modApplications.APP_COL_STATUS).Formula)) > 0 And _
          Left$(CStr(ws.Cells(19, modApplications.APP_COL_STATUS).Formula), 1) = "=", "S1 formula untouched"
    Check IsEmpty(ws.Cells(17, modApplications.APP_COL_STATUS).Value), "S1 empty cell still empty (no default status)"
    Check IsEmpty(ws.Cells(5, modApplications.APP_COL_MODIFIED).Value), "S1 'Geaendert am' untouched"

    ' running twice gives the same report (idempotent, no hidden state)
    Check modStatusMigration.StatusMigrationDryRunReport() = rep, "S1 second run returns the identical report"

    ' --- scenario 2: target missing from Listen column A -------------------------------------------
    FillList wl, 1, Array("Entwurf", "Beworben", "Zusage", "Absage", "Keine Antwort")
    ClearAppRows ws, 5, 30
    m_ExpN = 0
    PutRow ws, 1, "Rueckfrage", "Target Not In List", ""
    PutRow ws, 2, "ZURUECKGEZOGEN", "Target Not In List", ""
    PutRow ws, 3, "absage", "Normalizable", "Absage"
    PutRow ws, 4, Inquiry(), "Unchanged", ""
    RunAndCompare "S2", 4, rep
    Check SummaryNumber(rep, "Target Not In List") = 2, "S2 report Target Not In List " & SummaryNumber(rep, "Target Not In List")
    Check SummaryNumber(rep, "Proposed Changes") = 1, "S2 report Proposed Changes " & SummaryNumber(rep, "Proposed Changes")
    Check InStr(rep, "TARGET NOT IN LIST") > 0, "S2 detail section for missing targets"

    ' --- scenario 3: ambiguity --------------------------------------------------------------------------
    FillList wl, 1, ListWith(Array("Rueckfrage", "Wartelist", "WARTELIST"))
    ClearAppRows ws, 5, 30
    m_ExpN = 0
    PutRow ws, 1, "Rueckfrage", "Ambiguous", ""
    PutRow ws, 2, "RUECKFRAGE", "Ambiguous", ""
    PutRow ws, 3, "wartelist", "Ambiguous", ""
    PutRow ws, 4, "Absage", "Unchanged", ""
    PutRow ws, 5, "Zurueckgezogen", "Normalizable", Withdrawn()
    RunAndCompare "S3", 5, rep
    Check SummaryNumber(rep, "Ambiguous") = 3, "S3 report Ambiguous " & SummaryNumber(rep, "Ambiguous")
    Check SummaryNumber(rep, "Proposed Changes") = 1, "S3 report Proposed Changes " & SummaryNumber(rep, "Proposed Changes")
    Check InStr(rep, "AMBIGUOUS") > 0, "S3 detail section for ambiguous rows"

    ' --- scenario 4: sheet without data rows ---------------------------------------------------------------
    FillList wl, 1, ListWith(Empty)
    ClearAppRows ws, 5, 30
    m_ExpN = 0
    before = Snapshot()
    Check modStatusMigration.StatusMigrationScan(res, errText, scope, Empty), "S4 scan with no data rows: " & errText
    Check Not IsArray(res), "S4 no result rows"
    rep = modStatusMigration.StatusMigrationDryRunReport()
    Check SummaryNumber(rep, "Total") = 0, "S4 Total 0: " & SummaryNumber(rep, "Total")
    Check SummaryNumber(rep, "Proposed Changes") = 0, "S4 Proposed Changes 0"
    Check before = Snapshot(), "S4 workbook unchanged"

    TestStatusMigrationSheetReport = Report()
End Function

'===============================================================================
' PHASE 5: preflight tests
'   TestStatusMigrationPreflightPureReport   pure checks (no worksheets; listed in CALLS.txt)
'   TestStatusMigrationPreflightSheetReport  real dry runs on the sheets "Bewerbungen"/"Listen"
'                                            (17 scenarios, the last is the combined scenario S5); the
'                                            state of the workbook is restored at the end.
' LibreOffice cannot tell FilterMode / ListObjects (Unknown); expectations that depend on the
' host are computed from a probe of the host, never assumed.
'===============================================================================

Private Function ReportScen() As String
    If Len(m_Fails) = 0 Then
        ReportScen = "PASS: " & m_Total & " checks, " & m_Scen & " scenarios"
    Else
        ReportScen = "FAIL: " & vbLf & m_Fails
    End If
End Function

Private Function PfS(ByVal pf As Variant, ByVal idx As Long) As String
    PfS = CStr(pf(idx))
End Function

Private Function PfN(ByVal pf As Variant, ByVal idx As Long) As Long
    PfN = CLng(pf(idx))
End Function

Public Function TestStatusMigrationPreflightPureReport() As String
    Dim pf As Variant
    Dim ar(1 To 2) As Variant
    Dim i As Long
    m_Fails = "": m_Total = 0

    ' --- StateFromBoolean ---
    Check modStatusMigration.StateFromBoolean(True) = "Yes", "StateFromBoolean(True) = Yes"
    Check modStatusMigration.StateFromBoolean(False) = "No", "StateFromBoolean(False) = No"
    Check modStatusMigration.StateFromBoolean(Null) = "Unknown", "StateFromBoolean(Null) = Unknown"
    Check modStatusMigration.StateFromBoolean(Empty) = "Unknown", "StateFromBoolean(Empty) = Unknown"
    Check modStatusMigration.StateFromBoolean("Yes") = "Unknown", "StateFromBoolean(text) = Unknown"
    Check modStatusMigration.StateFromBoolean(1) = "Unknown", "StateFromBoolean(number) = Unknown (never guessed)"
    Check modStatusMigration.StateFromBoolean(CVErr(2007)) = "Unknown", "StateFromBoolean(error) = Unknown"
    ar(1) = True
    Check modStatusMigration.StateFromBoolean(ar) = "Unknown", "StateFromBoolean(array) = Unknown"

    ' --- CombineFilterApplied: a filter that IS applied is never hidden by an Unknown ---
    Check modStatusMigration.CombineFilterApplied("Yes", "Yes") = "Yes", "Combine Yes/Yes"
    Check modStatusMigration.CombineFilterApplied("Yes", "No") = "Yes", "Combine Yes/No"
    Check modStatusMigration.CombineFilterApplied("Yes", "Unknown") = "Yes", "Combine Yes/Unknown = Yes (filter wins over Unknown)"
    Check modStatusMigration.CombineFilterApplied("Yes", "Not applicable") = "Yes", "Combine Yes/n.a."
    Check modStatusMigration.CombineFilterApplied("Unknown", "Yes") = "Yes", "Combine Unknown/Yes = Yes (table filter wins over Unknown)"
    Check modStatusMigration.CombineFilterApplied("No", "Yes") = "Yes", "Combine No/Yes"
    Check modStatusMigration.CombineFilterApplied("No", "No") = "No", "Combine No/No"
    Check modStatusMigration.CombineFilterApplied("No", "Not applicable") = "No", "Combine No/n.a. = No"
    Check modStatusMigration.CombineFilterApplied("No", "Unknown") = "Unknown", "Combine No/Unknown = Unknown (not No)"
    Check modStatusMigration.CombineFilterApplied("Unknown", "No") = "Unknown", "Combine Unknown/No = Unknown"
    Check modStatusMigration.CombineFilterApplied("Unknown", "Not applicable") = "Unknown", "Combine Unknown/n.a. = Unknown"
    Check modStatusMigration.CombineFilterApplied("Unknown", "Unknown") = "Unknown", "Combine Unknown/Unknown"

    ' --- HiddenRowsCause ---
    Check modStatusMigration.HiddenRowsCause(0, 0, "No") = "None", "cause: nothing hidden"
    Check modStatusMigration.HiddenRowsCause(0, 0, "Unknown") = "None", "cause: nothing hidden, filter unknown"
    Check modStatusMigration.HiddenRowsCause(0, 2, "No") = "Unknown", "cause: unreadable rows -> Unknown"
    Check modStatusMigration.HiddenRowsCause(3, 0, "No") = "Manual", "cause: hidden, no filter -> Manual"
    Check modStatusMigration.HiddenRowsCause(3, 0, "Yes") = "Filter and/or manual", "cause: hidden + filter -> mixed (never claims Filter only)"
    Check modStatusMigration.HiddenRowsCause(3, 0, "Unknown") = "Unknown", "cause: hidden + filter unknown -> Unknown (not guessed)"

    ' --- LockedStateFromCounts ---
    Check modStatusMigration.LockedStateFromCounts(5, 0, 0) = "All Locked", "locked: all locked"
    Check modStatusMigration.LockedStateFromCounts(0, 5, 0) = "All Unlocked", "locked: all unlocked"
    Check modStatusMigration.LockedStateFromCounts(2, 3, 0) = "Mixed", "locked: mixed"
    Check modStatusMigration.LockedStateFromCounts(2, 3, 1) = "Mixed", "locked: mixed even with unreadable cells"
    Check modStatusMigration.LockedStateFromCounts(0, 0, 2) = "Unknown", "locked: only unreadable -> Unknown"
    Check modStatusMigration.LockedStateFromCounts(2, 0, 1) = "Unknown", "locked: locked + unreadable -> Unknown (not All Locked)"
    Check modStatusMigration.LockedStateFromCounts(0, 3, 1) = "Unknown", "locked: unlocked + unreadable -> Unknown"
    Check modStatusMigration.LockedStateFromCounts(0, 0, 0) = "Not applicable", "locked: no cells -> Not applicable"
    Check modStatusMigration.LockedStateFromCounts(1, 0, 0) = "All Locked", "locked: one locked cell"

    ' --- NewPreflight ---
    pf = modStatusMigration.NewPreflight()
    Check UBound(pf) = modStatusMigration.PF_COUNT, "NewPreflight size"
    Check PfS(pf, modStatusMigration.PF_AUTOFILTER) = "Unknown", "new: AutoFilter Unknown"
    Check PfS(pf, modStatusMigration.PF_FILTER_APPLIED) = "Unknown", "new: filter applied Unknown"
    Check PfS(pf, modStatusMigration.PF_SHEET_PROT) = "Unknown", "new: sheet protection Unknown"
    Check PfS(pf, modStatusMigration.PF_WB_PROT) = "Unknown", "new: workbook protection Unknown"
    Check PfS(pf, modStatusMigration.PF_LOCKED) = "Unknown", "new: locked Unknown"
    Check PfS(pf, modStatusMigration.PF_HIDDEN_CAUSE) = "Unknown", "new: hidden cause Unknown"
    Check PfN(pf, modStatusMigration.PF_ROWS_READ) = 0 And PfN(pf, modStatusMigration.PF_HIDDEN) = 0, "new: counts 0"
    Check PfN(pf, modStatusMigration.PF_ROWS_READ) = PfN(pf, modStatusMigration.PF_ROWS_CLASSIFIED) + PfN(pf, modStatusMigration.PF_ROWS_SKIPPED), "new: empty record is consistent"
    Check Len(PfS(pf, modStatusMigration.PF_READ_ERROR)) = 0, "new: no read error"
    Check Len(modStatusMigration.PreflightAbortReason(pf)) = 0, "new: empty record (workbook without rows) does not abort"

    ' --- ApplyFilterStates / ApplyProtectionStates (the host-independent seam for what Excel returns) ---
    modStatusMigration.ApplyFilterStates pf, True, True, "Not applicable"
    Check PfS(pf, modStatusMigration.PF_AUTOFILTER) = "Yes" And PfS(pf, modStatusMigration.PF_FILTER_MODE) = "Yes" And PfS(pf, modStatusMigration.PF_FILTER_APPLIED) = "Yes", "apply: AutoFilter + filter applied"
    modStatusMigration.ApplyFilterStates pf, True, False, "Not applicable"
    Check PfS(pf, modStatusMigration.PF_AUTOFILTER) = "Yes" And PfS(pf, modStatusMigration.PF_FILTER_APPLIED) = "No", "apply: AutoFilter without filter applied"
    modStatusMigration.ApplyFilterStates pf, False, False, "Not applicable"
    Check PfS(pf, modStatusMigration.PF_AUTOFILTER) = "No" And PfS(pf, modStatusMigration.PF_FILTER_APPLIED) = "No", "apply: no AutoFilter"
    modStatusMigration.ApplyFilterStates pf, False, Null, "Not applicable"
    Check PfS(pf, modStatusMigration.PF_FILTER_MODE) = "Unknown" And PfS(pf, modStatusMigration.PF_FILTER_APPLIED) = "Unknown", "apply: unsupported FilterMode (Null) -> Unknown"
    modStatusMigration.ApplyFilterStates pf, Empty, CVErr(2007), "Unknown"
    Check PfS(pf, modStatusMigration.PF_AUTOFILTER) = "Unknown" And PfS(pf, modStatusMigration.PF_FILTER_APPLIED) = "Unknown", "apply: everything unsupported -> Unknown"
    modStatusMigration.ApplyFilterStates pf, True, Empty, "Yes"
    Check PfS(pf, modStatusMigration.PF_FILTER_APPLIED) = "Yes", "apply: table filter applied, sheet filter Unknown -> Yes"
    modStatusMigration.ApplyProtectionStates pf, True, False
    Check PfS(pf, modStatusMigration.PF_SHEET_PROT) = "Yes" And PfS(pf, modStatusMigration.PF_WB_PROT) = "No", "apply: sheet protected, structure not"
    modStatusMigration.ApplyProtectionStates pf, False, True
    Check PfS(pf, modStatusMigration.PF_SHEET_PROT) = "No" And PfS(pf, modStatusMigration.PF_WB_PROT) = "Yes", "apply: structure protected, sheet not"
    modStatusMigration.ApplyProtectionStates pf, Null, Empty
    Check PfS(pf, modStatusMigration.PF_SHEET_PROT) = "Unknown" And PfS(pf, modStatusMigration.PF_WB_PROT) = "Unknown", "apply: unsupported protection -> Unknown"

    ' --- PreflightAbortReason ---
    pf = modStatusMigration.NewPreflight()
    pf(modStatusMigration.PF_READ_FIRST) = 5: pf(modStatusMigration.PF_READ_LAST) = 9
    pf(modStatusMigration.PF_ROWS_READ) = 5: pf(modStatusMigration.PF_ROWS_CLASSIFIED) = 4: pf(modStatusMigration.PF_ROWS_SKIPPED) = 1
    pf(modStatusMigration.PF_INDEP_COUNT) = 4
    Check Len(modStatusMigration.PreflightAbortReason(pf)) = 0, "abort: consistent record does not abort"
    pf(modStatusMigration.PF_ROWS_SKIPPED) = 0
    Check InStr(modStatusMigration.PreflightAbortReason(pf), "row count mismatch") > 0, "abort: read <> classified + skipped"
    pf(modStatusMigration.PF_ROWS_SKIPPED) = 1: pf(modStatusMigration.PF_INDEP_COUNT) = 5
    Check InStr(modStatusMigration.PreflightAbortReason(pf), "independent") > 0, "abort: independent count differs"
    ' rows read <> size of the range, while read = classified + skipped and the independent count agrees:
    ' ONLY the range-size check can fire here (it must not be masked by the other count checks)
    pf(modStatusMigration.PF_ROWS_READ) = 6: pf(modStatusMigration.PF_ROWS_CLASSIFIED) = 5
    pf(modStatusMigration.PF_ROWS_SKIPPED) = 1: pf(modStatusMigration.PF_INDEP_COUNT) = 5
    Check InStr(modStatusMigration.PreflightAbortReason(pf), "were read but the range") > 0, "abort: rows read <> size of the range (only this check applies)"
    pf(modStatusMigration.PF_ROWS_READ) = 5: pf(modStatusMigration.PF_ROWS_CLASSIFIED) = 4: pf(modStatusMigration.PF_INDEP_COUNT) = 4
    Check Len(modStatusMigration.PreflightAbortReason(pf)) = 0, "abort: record is consistent again"
    pf(modStatusMigration.PF_OUT_OF_RANGE) = 2: pf(modStatusMigration.PF_OOR_FIRST) = 3010: pf(modStatusMigration.PF_OOR_LAST) = 3020
    pf(modStatusMigration.PF_EXP_FIRST) = 5: pf(modStatusMigration.PF_EXP_LAST) = 3004
    Check InStr(modStatusMigration.PreflightAbortReason(pf), "outside the expected range") > 0, "abort: data outside the expected range"
    Check InStr(modStatusMigration.PreflightAbortReason(pf), "3010-3020") > 0, "abort: names the rows outside the range"
    pf(modStatusMigration.PF_READ_ERROR) = "range broken"
    Check modStatusMigration.PreflightAbortReason(pf) = "range broken", "abort: read error has priority"

    ' --- PreflightWarnings ---
    pf = modStatusMigration.NewPreflight()
    pf(modStatusMigration.PF_FILTER_APPLIED) = "No": pf(modStatusMigration.PF_TABLE_FILTER) = "Not applicable"
    pf(modStatusMigration.PF_SHEET_PROT) = "No": pf(modStatusMigration.PF_WB_PROT) = "No"
    pf(modStatusMigration.PF_LOCKED) = "All Unlocked": pf(modStatusMigration.PF_HIDDEN_CAUSE) = "None"
    Check Len(modStatusMigration.PreflightWarnings(pf)) = 0, "warnings: clean state has none"
    Check InStr(modStatusMigration.PreflightWarningsSection(pf), "(0)") > 0, "warnings section says (0) when clean"
    pf(modStatusMigration.PF_FILTER_APPLIED) = "Yes"
    Check InStr(modStatusMigration.PreflightWarnings(pf), "a filter is applied") > 0, "warnings: filter applied"
    pf(modStatusMigration.PF_FILTER_APPLIED) = "Unknown": pf(modStatusMigration.PF_TABLE_FILTER) = "Unknown"
    Check InStr(modStatusMigration.PreflightWarnings(pf), "could not be determined") > 0, "warnings: filter unknown"
    Check InStr(modStatusMigration.PreflightWarnings(pf), "Excel tables") > 0, "warnings: table filter unknown"
    pf(modStatusMigration.PF_FILTER_APPLIED) = "No": pf(modStatusMigration.PF_TABLE_FILTER) = "No"
    pf(modStatusMigration.PF_HIDDEN) = 3: pf(modStatusMigration.PF_HIDDEN_CAUSE) = "Manual"
    Check InStr(modStatusMigration.PreflightWarnings(pf), "3 hidden row(s)") > 0, "warnings: hidden rows"
    pf(modStatusMigration.PF_HIDDEN) = 0
    pf(modStatusMigration.PF_HIDDEN_UNREADABLE) = 2
    Check InStr(modStatusMigration.PreflightWarnings(pf), "Hidden property of 2") > 0, "warnings: hidden unreadable"
    pf(modStatusMigration.PF_HIDDEN_UNREADABLE) = 0
    pf(modStatusMigration.PF_SHEET_PROT) = "Yes"
    Check InStr(modStatusMigration.PreflightWarnings(pf), "worksheet is protected") > 0, "warnings: sheet protected"
    pf(modStatusMigration.PF_SHEET_PROT) = "Unknown"
    Check InStr(modStatusMigration.PreflightWarnings(pf), "worksheet protection could not") > 0, "warnings: sheet protection unknown"
    pf(modStatusMigration.PF_SHEET_PROT) = "No": pf(modStatusMigration.PF_WB_PROT) = "Yes"
    Check InStr(modStatusMigration.PreflightWarnings(pf), "workbook structure is protected") > 0, "warnings: structure protected"
    pf(modStatusMigration.PF_WB_PROT) = "Unknown"
    Check InStr(modStatusMigration.PreflightWarnings(pf), "structure protection could not") > 0, "warnings: structure protection unknown"
    pf(modStatusMigration.PF_WB_PROT) = "No"
    pf(modStatusMigration.PF_LOCKED) = "Mixed"
    Check InStr(modStatusMigration.PreflightWarnings(pf), "(Mixed)") > 0, "warnings: mixed locked"
    pf(modStatusMigration.PF_LOCKED) = "All Locked"
    Check InStr(modStatusMigration.PreflightWarnings(pf), "all status cells are locked") > 0, "warnings: all locked"
    pf(modStatusMigration.PF_LOCKED) = "Unknown"
    Check InStr(modStatusMigration.PreflightWarnings(pf), "Locked state") > 0, "warnings: locked unknown"
    pf(modStatusMigration.PF_LOCKED) = "All Unlocked"
    pf(modStatusMigration.PF_ID_NO_STATUS) = 2: pf(modStatusMigration.PF_STATUS_NO_ID) = 1
    Check InStr(modStatusMigration.PreflightWarnings(pf), "2 row(s) have an ID but no status") > 0, "warnings: ID without status"
    Check InStr(modStatusMigration.PreflightWarnings(pf), "1 row(s) have a status but no ID") > 0, "warnings: status without ID"
    Check InStr(modStatusMigration.PreflightWarningsSection(pf), "PREFLIGHT WARNINGS" & vbLf) > 0, "warnings section lists the warnings"

    ' --- report section ---
    pf = modStatusMigration.NewPreflight()
    pf(modStatusMigration.PF_EXP_FIRST) = 5: pf(modStatusMigration.PF_EXP_LAST) = 3004
    pf(modStatusMigration.PF_ROWS_READ) = 7
    i = InStr(modStatusMigration.PreflightReportSection(pf), "Rows read")
    Check i > 0, "report section contains Rows read"
    Check InStr(modStatusMigration.PreflightReportSection(pf), "rows 5-3004") > 0, "report section shows the expected range"
    Check InStr(modStatusMigration.PreflightReportSection(pf), "Worksheet AutoFilter") > 0, "report section shows AutoFilter"
    Check InStr(modStatusMigration.PreflightReportSection(pf), "Workbook structure protected") > 0, "report section shows structure protection"

    TestStatusMigrationPreflightPureReport = Report()
End Function

'-------------------------------------------------------------------------------
' Worksheet part of the phase 5 tests
'-------------------------------------------------------------------------------

Private Function HostHasFilterMode(ByVal ws As Worksheet) As Boolean
    Dim v As Variant
    On Error Resume Next
    v = ws.FilterMode
    HostHasFilterMode = (Err.Number = 0)
    Err.Clear
    On Error GoTo 0
End Function

Private Function HostHasListObjects(ByVal ws As Worksheet) As Boolean
    Dim n As Long
    On Error Resume Next
    n = ws.ListObjects.Count
    HostHasListObjects = (Err.Number = 0)
    Err.Clear
    On Error GoTo 0
End Function

' What the preflight must report for "filter applied" in this host.
Private Function ExpFilterApplied(ByVal ws As Worksheet, ByVal filterIsApplied As Boolean) As String
    If HostHasFilterMode(ws) Then
        If filterIsApplied Then
            ExpFilterApplied = "Yes"
        ElseIf HostHasListObjects(ws) Then
            ExpFilterApplied = "No"
        Else
            ExpFilterApplied = "Unknown"
        End If
    Else
        ExpFilterApplied = "Unknown"
    End If
End Function

' Restores the neutral state: nothing protected, no AutoFilter, no hidden row, every cell locked.
Private Sub ResetState(ByVal ws As Worksheet)
    Dim r As Long
    On Error Resume Next
    ws.Unprotect
    ThisWorkbook.Unprotect
    ws.AutoFilterMode = False
    On Error GoTo 0
    For r = 5 To 3010
        If ws.Rows(r).Hidden Then ws.Rows(r).Hidden = False
        If r > 60 Then Exit For
    Next r
    ws.Range(ws.Cells(5, modApplications.APP_COL_STATUS), ws.Cells(60, modApplications.APP_COL_STATUS)).Locked = True
End Sub

' Signature of the observable STATE of the sheet (independent of the report).
Private Function StateSig(ByVal ws As Worksheet) As String
    Dim r As Long
    Dim s As String
    s = "af=" & ws.AutoFilterMode & ";pc=" & ws.ProtectContents & ";ps=" & ThisWorkbook.ProtectStructure & ";"
    For r = 5 To 60
        s = s & IIf(ws.Rows(r).Hidden, "H", "v") & IIf(ws.Cells(r, modApplications.APP_COL_STATUS).Locked, "L", "u")
    Next r
    StateSig = s
End Function

Private Sub ClearAll(ByVal ws As Worksheet)
    ResetState ws
    ClearAppRows ws, 5, 3010
    m_ExpN = 0
End Sub

' Runs the real scan; returns True if it completed.
Private Function RunPf(ByRef pf As Variant, ByRef res As Variant, ByRef errText As String, _
                       Optional ByVal rowCap As Long = 0) As Boolean
    Dim scope As String
    RunPf = modStatusMigration.StatusMigrationScanEx(res, errText, scope, Empty, pf, rowCap)
End Function

' The preflight must neither change a cell nor the state; counts must be consistent.
Private Sub RunPfChecked(ByVal ws As Worksheet, ByVal caseName As String, ByRef pf As Variant, _
                         ByRef res As Variant, ByRef errText As String, ByRef completed As Boolean, _
                         Optional ByVal rowCap As Long = 0)
    Dim sheetBefore As String, sheetAfter As String, stBefore As String, stAfter As String
    Dim modBefore As Boolean
    sheetBefore = Snapshot(): stBefore = StateSig(ws)
    completed = RunPf(pf, res, errText, rowCap)
    sheetAfter = Snapshot(): stAfter = StateSig(ws)
    Check sheetBefore = sheetAfter, caseName & ": cells identical before/after"
    Check stBefore = stAfter, caseName & ": state (filter/protection/hidden/locked) identical before/after"
    Check UBound(pf) = modStatusMigration.PF_COUNT, caseName & ": preflight record returned"
    m_Scen = m_Scen + 1
End Sub

Private Sub CheckCounts(ByVal pf As Variant, ByVal caseName As String)
    Check PfN(pf, modStatusMigration.PF_ROWS_READ) = PfN(pf, modStatusMigration.PF_ROWS_CLASSIFIED) + PfN(pf, modStatusMigration.PF_ROWS_SKIPPED), _
          caseName & ": Rows Read = Classified + Skipped (" & PfN(pf, modStatusMigration.PF_ROWS_READ) & "/" & _
          PfN(pf, modStatusMigration.PF_ROWS_CLASSIFIED) & "/" & PfN(pf, modStatusMigration.PF_ROWS_SKIPPED) & ")"
    Check PfN(pf, modStatusMigration.PF_INDEP_COUNT) = PfN(pf, modStatusMigration.PF_ROWS_CLASSIFIED), _
          caseName & ": independent cell-by-cell count = Classified"
End Sub

Private Sub FillStandard(ByVal ws As Worksheet)
    ' 8 rows (sheet rows 5-12): 4 x Absage (rows 1,3,5,8), others differ
    PutRow ws, 1, "Absage", "Unchanged", ""
    PutRow ws, 2, "Beworben", "Unchanged", ""
    PutRow ws, 3, "Absage", "Unchanged", ""
    PutRow ws, 4, "Zusage", "Unchanged", ""
    PutRow ws, 5, "Absage", "Unchanged", ""
    PutRow ws, 6, "Entwurf", "Unchanged", ""
    PutRow ws, 7, "beworben", "Normalizable", "Beworben"
    PutRow ws, 8, "Absage", "Unchanged", ""
End Sub

Public Function TestStatusMigrationPreflightSheetReport() As String
    Dim ws As Worksheet, wl As Worksheet
    Dim pf As Variant, res As Variant
    Dim errText As String, rep As String
    Dim done As Boolean
    Dim v As Variant
    Dim ok As Boolean, problem As String
    Dim i As Long, nRes As Long
    Dim sheetCount As Long
    Dim hiddenExpected As Long

    m_Fails = "": m_Total = 0: m_Scen = 0: m_ExpN = 0
    Check modUtilities.SheetExists("Bewerbungen") And modUtilities.SheetExists("Listen"), "sheets exist"
    Set ws = modUtilities.GetSheet("Bewerbungen")
    Set wl = modUtilities.GetSheet("Listen")
    If ws Is Nothing Or wl Is Nothing Then
        TestStatusMigrationPreflightSheetReport = "FAIL: sheets missing"
        Exit Function
    End If
    sheetCount = ThisWorkbook.Worksheets.Count
    ResetState ws
    Check Not ws.ProtectContents And Not ThisWorkbook.ProtectStructure And Not ws.AutoFilterMode, "start: neutral state"
    PutHeaders ws
    FillList wl, 1, ListWith(Array("Wartelist"))
    FillList wl, 2, Array("Zusage", "Absage")

    ' ---- 14: empty workbook (no request at all) ---------------------------------------------------
    ClearAll ws
    RunPfChecked ws, "P14 empty", pf, res, errText, done
    Check done, "P14 empty workbook does not abort: " & errText
    Check PfN(pf, modStatusMigration.PF_ROWS_READ) = 0, "P14 Rows Read = 0"
    Check PfN(pf, modStatusMigration.PF_ROWS_CLASSIFIED) = 0, "P14 Rows Classified = 0"
    Check PfN(pf, modStatusMigration.PF_HIDDEN) = 0, "P14 Hidden Rows = 0"
    Check PfS(pf, modStatusMigration.PF_LOCKED) = "Not applicable", "P14 Locked = Not applicable (no cells read)"
    Check PfS(pf, modStatusMigration.PF_HIDDEN_CAUSE) = "None", "P14 hidden cause None"
    Check PfN(pf, modStatusMigration.PF_ACT_LAST) = 0, "P14 no last data row"
    CheckCounts pf, "P14"
    rep = modStatusMigration.StatusMigrationDryRunReport()
    Check Left$(rep, 7) <> "DRY RUN", "P14 report is not an abort: " & Left$(rep, 80)
    Check SummaryNumber(rep, "Total") = 0, "P14 report Total 0"
    Check SummaryNumber(rep, "Rows read") = 0, "P14 report Rows read 0"
    Check SummaryNumber(rep, "Rows classified") = 0, "P14 report Rows classified 0"
    Check SummaryNumber(rep, "Hidden rows") = 0, "P14 report Hidden rows 0"

    ' ---- 1: workbook without AutoFilter / 7: sheet not protected / 12: structure not protected / 9: all locked --
    ClearAll ws
    FillStandard ws
    RunPfChecked ws, "P1", pf, res, errText, done
    Check done, "P1 completes: " & errText
    Check PfS(pf, modStatusMigration.PF_AUTOFILTER) = "No", "P1 no AutoFilter"
    Check PfS(pf, modStatusMigration.PF_FILTER_APPLIED) = ExpFilterApplied(ws, False), "P1 filter applied = " & ExpFilterApplied(ws, False) & " here, got " & PfS(pf, modStatusMigration.PF_FILTER_APPLIED)
    Check PfS(pf, modStatusMigration.PF_SHEET_PROT) = "No", "P7 worksheet not protected"
    Check PfS(pf, modStatusMigration.PF_WB_PROT) = "No", "P12 workbook structure not protected"
    Check PfS(pf, modStatusMigration.PF_LOCKED) = "All Locked", "P8 all status cells locked (default)"
    Check PfN(pf, modStatusMigration.PF_HIDDEN) = 0, "P1 no hidden rows"
    Check PfS(pf, modStatusMigration.PF_HIDDEN_CAUSE) = "None", "P1 hidden cause None"
    Check PfN(pf, modStatusMigration.PF_ROWS_READ) = 8 And PfN(pf, modStatusMigration.PF_ROWS_CLASSIFIED) = 8, "P20 8 rows read and classified"
    Check PfN(pf, modStatusMigration.PF_EXP_FIRST) = 5 And PfN(pf, modStatusMigration.PF_EXP_LAST) = 3004, "P1 expected range 5-3004"
    Check PfN(pf, modStatusMigration.PF_ACT_LAST) = 12, "P1 actual last row 12"
    Check PfN(pf, modStatusMigration.PF_READ_FIRST) = 5 And PfN(pf, modStatusMigration.PF_READ_LAST) = 12, "P1 range read 5-12"
    Check PfS(pf, modStatusMigration.PF_TABLE_FILTER) = IIf(HostHasListObjects(ws), "Not applicable", "Unknown"), "P1 table filter state"
    CheckCounts pf, "P1"
    rep = modStatusMigration.StatusMigrationDryRunReport()
    Check SummaryNumber(rep, "Rows read") = 8, "P1 report Rows read 8"
    Check InStr(rep, "PREFLIGHT WARNINGS") > 0, "P1 report has the warnings section"
    Check InStr(rep, "all status cells are locked") > 0, "P1 report warns: all locked"

    ' ---- 2: AutoFilter active, no filter applied -----------------------------------------------------
    ws.Range("A4:U12").AutoFilter
    RunPfChecked ws, "P2", pf, res, errText, done
    Check done, "P2 completes: " & errText
    Check PfS(pf, modStatusMigration.PF_AUTOFILTER) = "Yes", "P2 AutoFilter present"
    Check PfN(pf, modStatusMigration.PF_HIDDEN) = 0, "P2 AutoFilter without criteria hides nothing"
    Check PfS(pf, modStatusMigration.PF_FILTER_APPLIED) = ExpFilterApplied(ws, False), "P2 filter applied = " & ExpFilterApplied(ws, False) & ", got " & PfS(pf, modStatusMigration.PF_FILTER_APPLIED)
    Check PfN(pf, modStatusMigration.PF_ROWS_READ) = 8, "P2 all rows read"
    CheckCounts pf, "P2"

    ' ---- 3: filter applied (Status = Absage hides 4 rows) ---------------------------------------------
    ws.AutoFilterMode = False
    ws.Range("A4:U12").AutoFilter modApplications.APP_COL_STATUS, "Absage"
    RunPfChecked ws, "P3", pf, res, errText, done
    Check done, "P3 completes: " & errText
    Check PfS(pf, modStatusMigration.PF_AUTOFILTER) = "Yes", "P3 AutoFilter present"
    Check PfS(pf, modStatusMigration.PF_FILTER_APPLIED) = ExpFilterApplied(ws, True), "P3 filter applied = " & ExpFilterApplied(ws, True) & ", got " & PfS(pf, modStatusMigration.PF_FILTER_APPLIED)
    Check PfN(pf, modStatusMigration.PF_HIDDEN) = 4, "P3 4 rows hidden by the filter are counted: " & PfN(pf, modStatusMigration.PF_HIDDEN)
    Check PfN(pf, modStatusMigration.PF_ROWS_READ) = 8 And PfN(pf, modStatusMigration.PF_ROWS_CLASSIFIED) = 8, "P3 filtered rows are still read and classified"
    If HostHasFilterMode(ws) Then
        Check PfS(pf, modStatusMigration.PF_HIDDEN_CAUSE) = "Filter and/or manual", "P3 hidden cause (host knows the filter)"
    Else
        Check PfS(pf, modStatusMigration.PF_HIDDEN_CAUSE) = "Unknown", "P3 hidden cause Unknown (host cannot tell the filter state; not guessed)"
        Check InStr(modStatusMigration.PreflightWarnings(pf), "could not be determined") > 0, "P3 warns that the filter state is Unknown"
    End If
    Check InStr(modStatusMigration.PreflightWarnings(pf), "4 hidden row(s)") > 0, "P3 warning names 4 hidden rows"
    CheckCounts pf, "P3"
    ' the same facts as the report text
    rep = modStatusMigration.StatusMigrationDryRunReport()
    Check SummaryNumber(rep, "Hidden rows") = 4, "P3 report Hidden rows 4"
    Check SummaryNumber(rep, "Total") = 8, "P3 report Total 8"
    ' what the preflight would report if the host could tell (Excel): the pure seam
    modStatusMigration.ApplyFilterStates pf, True, True, "Not applicable"
    Check PfS(pf, modStatusMigration.PF_FILTER_APPLIED) = "Yes", "P3 seam: Excel-style raw values give Yes"
    Check modStatusMigration.HiddenRowsCause(4, 0, PfS(pf, modStatusMigration.PF_FILTER_APPLIED)) = "Filter and/or manual", "P3 seam: cause"

    ' ---- 4: manually hidden row (no filter) ------------------------------------------------------------
    ClearAll ws
    FillStandard ws
    ws.Rows(8).Hidden = True
    RunPfChecked ws, "P4", pf, res, errText, done
    Check done, "P4 completes: " & errText
    Check PfN(pf, modStatusMigration.PF_HIDDEN) = 1, "P4 one hidden row: " & PfN(pf, modStatusMigration.PF_HIDDEN)
    Check PfN(pf, modStatusMigration.PF_ROWS_READ) = 8 And PfN(pf, modStatusMigration.PF_ROWS_CLASSIFIED) = 8, "P4 hidden row is still classified"
    If HostHasFilterMode(ws) And HostHasListObjects(ws) Then
        Check PfS(pf, modStatusMigration.PF_HIDDEN_CAUSE) = "Manual", "P4 cause Manual"
    Else
        Check PfS(pf, modStatusMigration.PF_HIDDEN_CAUSE) = "Unknown", "P4 cause Unknown (the host cannot exclude a filter)"
    End If
    nRes = 0
    If IsArray(res) Then
        For i = 1 To UBound(res, 1)
            If CLng(res(i, modStatusMigration.MIG_F_ROW)) = 8 Then nRes = nRes + 1
        Next i
    End If
    Check nRes = 1, "P4 the hidden row 8 is in the result"
    CheckCounts pf, "P4"

    ' ---- 5: manual hidden + filtered together ------------------------------------------------------------
    ClearAll ws
    FillStandard ws
    ws.Range("A4:U12").AutoFilter modApplications.APP_COL_STATUS, "Absage"
    ws.Rows(9).Hidden = True            ' row 5 = Absage, visible after the filter -> hidden by hand
    RunPfChecked ws, "P5", pf, res, errText, done
    Check done, "P5 completes: " & errText
    Check PfN(pf, modStatusMigration.PF_HIDDEN) = 5, "P5 4 filtered + 1 manual = 5 hidden: " & PfN(pf, modStatusMigration.PF_HIDDEN)
    Check PfN(pf, modStatusMigration.PF_ROWS_CLASSIFIED) = 8, "P5 all 8 rows classified"
    CheckCounts pf, "P5"

    ' ---- 6: worksheet protected ------------------------------------------------------------------------------
    ClearAll ws
    FillStandard ws
    ws.Protect
    RunPfChecked ws, "P6", pf, res, errText, done
    Check done, "P6 completes on a protected sheet: " & errText
    Check PfS(pf, modStatusMigration.PF_SHEET_PROT) = "Yes", "P6 worksheet protected"
    Check PfS(pf, modStatusMigration.PF_WB_PROT) = "No", "P6 structure not protected"
    Check PfS(pf, modStatusMigration.PF_LOCKED) = "All Locked", "P6 status cells locked"
    Check InStr(modStatusMigration.PreflightWarnings(pf), "worksheet is protected") > 0, "P6 warning: protected"
    CheckCounts pf, "P6"
    ws.Unprotect

    ' ---- 9: all status cells unlocked -----------------------------------------------------------------------------
    ws.Range(ws.Cells(5, modApplications.APP_COL_STATUS), ws.Cells(12, modApplications.APP_COL_STATUS)).Locked = False
    RunPfChecked ws, "P9", pf, res, errText, done
    Check PfS(pf, modStatusMigration.PF_LOCKED) = "All Unlocked", "P9 all status cells unlocked: " & PfS(pf, modStatusMigration.PF_LOCKED)
    CheckCounts pf, "P9"

    ' ---- 10: Locked mixed -----------------------------------------------------------------------------------------
    ws.Range(ws.Cells(5, modApplications.APP_COL_STATUS), ws.Cells(12, modApplications.APP_COL_STATUS)).Locked = True
    ws.Cells(7, modApplications.APP_COL_STATUS).Locked = False
    RunPfChecked ws, "P10", pf, res, errText, done
    Check PfS(pf, modStatusMigration.PF_LOCKED) = "Mixed", "P10 locked Mixed (never a plain Boolean): " & PfS(pf, modStatusMigration.PF_LOCKED)
    Check InStr(modStatusMigration.PreflightWarnings(pf), "Mixed") > 0, "P10 warning names Mixed"
    CheckCounts pf, "P10"

    ' ---- 11: workbook structure protected -------------------------------------------------------------------------
    ResetState ws
    ThisWorkbook.Protect , True
    RunPfChecked ws, "P11", pf, res, errText, done
    Check done, "P11 completes: " & errText
    Check PfS(pf, modStatusMigration.PF_WB_PROT) = "Yes", "P11 workbook structure protected"
    Check PfS(pf, modStatusMigration.PF_SHEET_PROT) = "No", "P11 sheet not protected"
    Check InStr(modStatusMigration.PreflightWarnings(pf), "workbook structure is protected") > 0, "P11 warning: structure protected"
    ThisWorkbook.Unprotect

    ' ---- 13: unsupported property -> Unknown ---------------------------------------------------------------------------
    RunPfChecked ws, "P13", pf, res, errText, done
    If Not HostHasFilterMode(ws) Then
        Check PfS(pf, modStatusMigration.PF_FILTER_MODE) = "Unknown", "P13 unsupported FilterMode is reported Unknown (host: LibreOffice)"
    End If
    If Not HostHasListObjects(ws) Then
        Check PfS(pf, modStatusMigration.PF_TABLE_FILTER) = "Unknown", "P13 unsupported ListObjects is reported Unknown (host: LibreOffice)"
    End If
    Check HostHasFilterMode(ws) Or PfS(pf, modStatusMigration.PF_FILTER_MODE) = "Unknown", "P13 Unknown is used when FilterMode is unavailable"

    ' ---- 15/16/17: ID without status, status without ID, whitespace status ----------------------------------------------
    ClearAll ws
    ws.Cells(5, 1).Value = "B-0001"                     ' ID, status empty
    ws.Cells(6, modApplications.APP_COL_STATUS).Value = "Absage"   ' status, no ID
    ws.Cells(7, 1).Value = "B-0003"
    ws.Cells(7, modApplications.APP_COL_STATUS).Value = "   "   ' ID, whitespace status
    ws.Cells(9, 1).Value = "B-0005"
    ws.Cells(9, modApplications.APP_COL_STATUS).Value = "Zusage"   ' row 8 stays blank between data rows
    RunPfChecked ws, "P15-17", pf, res, errText, done
    Check done, "P15-17 completes: " & errText
    Check PfN(pf, modStatusMigration.PF_ROWS_READ) = 5, "P15-17 5 rows read (rows 5-9)"
    Check PfN(pf, modStatusMigration.PF_ROWS_CLASSIFIED) = 4, "P15-17 4 rows classified"
    Check PfN(pf, modStatusMigration.PF_ROWS_SKIPPED) = 1, "P15-17 one blank row skipped"
    Check PfN(pf, modStatusMigration.PF_ID_NO_STATUS) = 2, "P15 / P17 ID without status (empty + whitespace): " & PfN(pf, modStatusMigration.PF_ID_NO_STATUS)
    Check PfN(pf, modStatusMigration.PF_STATUS_NO_ID) = 1, "P16 status without ID: " & PfN(pf, modStatusMigration.PF_STATUS_NO_ID)
    Check modStatusMigration.StatusMigrationCount(res, "Empty") = 2, "P15-17 the two ID-without-status rows are class Empty"
    Check modStatusMigration.StatusMigrationCount(res, "Unchanged") = 2, "P16 the status-without-ID rows are classified"
    Check InStr(modStatusMigration.PreflightWarnings(pf), "have an ID but no status") > 0, "P15 warning"
    Check InStr(modStatusMigration.PreflightWarnings(pf), "have a status but no ID") > 0, "P16 warning"
    CheckCounts pf, "P15-17"
    rep = modStatusMigration.StatusMigrationDryRunReport()
    Check SummaryNumber(rep, "Blank rows skipped") = 1, "P15-17 report: Blank rows skipped"

    ' ---- formula status without ID is counted as a status (classification and independent count agree) ----------
    ClearAll ws
    ws.Cells(5, modApplications.APP_COL_STATUS).Formula = "=""Absage"""
    RunPfChecked ws, "P16b", pf, res, errText, done
    Check done, "P16b formula-only row completes: " & errText
    Check PfN(pf, modStatusMigration.PF_ROWS_CLASSIFIED) = 1 And PfN(pf, modStatusMigration.PF_STATUS_NO_ID) = 1, "P16b formula without ID is a status row"
    CheckCounts pf, "P16b"

    ' ---- 18: data outside the expected range (test seam rowCap) --------------------------------------------------------
    ClearAll ws
    FillStandard ws                                      ' rows 5-12
    ws.Cells(40, 1).Value = "B-0040"
    ws.Cells(40, modApplications.APP_COL_STATUS).Value = "Absage"
    RunPfChecked ws, "P18 seam", pf, res, errText, done, 10   ' expected range rows 5-14
    Check Not done, "P18 data outside the expected range ABORTS"
    Check InStr(errText, "outside the expected range") > 0, "P18 reason names the problem: " & errText
    Check PfN(pf, modStatusMigration.PF_OUT_OF_RANGE) = 1, "P18 one row outside"
    Check PfN(pf, modStatusMigration.PF_OOR_FIRST) = 40 And PfN(pf, modStatusMigration.PF_OOR_LAST) = 40, "P18 row 40 named"
    Check PfN(pf, modStatusMigration.PF_EXP_LAST) = 14, "P18 expected range ends at 14"
    Check PfN(pf, modStatusMigration.PF_ACT_LAST) = 40, "P18 actual last row 40 (differs from the expected range)"
    Check PfN(pf, modStatusMigration.PF_READ_LAST) = 14, "P18 range read is clipped to the expected range"
    Check Not IsArray(res), "P18 no partial result is returned"
    ' the seam does not change production behaviour: with the production capacity row 40 is inside
    RunPfChecked ws, "P18 production", pf, res, errText, done
    Check done, "P18 production capacity: row 40 is inside the expected range: " & errText
    Check PfN(pf, modStatusMigration.PF_OUT_OF_RANGE) = 0 And PfN(pf, modStatusMigration.PF_ROWS_CLASSIFIED) = 9, "P18 production reads all 9 rows"
    CheckCounts pf, "P18 production"
    ' blank/whitespace beyond the capacity is not data
    ClearAll ws
    FillStandard ws
    ws.Cells(40, modApplications.APP_COL_STATUS).Value = "   "
    RunPfChecked ws, "P18 whitespace", pf, res, errText, done, 10
    Check done, "P18 whitespace-only status outside the range is not data: " & errText
    Check PfN(pf, modStatusMigration.PF_OUT_OF_RANGE) = 0, "P18 whitespace not counted"
    ' real production scale: data below row 3004
    ClearAll ws
    FillStandard ws
    ws.Cells(3005, 1).Value = "B-3005"
    ws.Cells(3005, modApplications.APP_COL_STATUS).Value = "Absage"
    rep = modStatusMigration.StatusMigrationDryRunReport()
    Check Left$(rep, 15) = "DRY RUN ABORTED", "P18 production report ABORTS for row 3005: " & Left$(rep, 60)
    Check InStr(rep, "outside the expected range") > 0 And InStr(rep, "3005-3005") > 0, "P18 report names row 3005"
    Check InStr(rep, "Nothing was changed") > 0, "P18 aborted report says nothing was changed"
    ClearAppRows ws, 3005, 3005

    ' ---- 19: a range that cannot be read ------------------------------------------------------------------------------------
    ok = True
    v = modStatusMigration.ReadColumnValues(ws, 1, 0, 3, ok, problem)
    Check Not ok, "P19 an unreadable range (row 0) is reported, not swallowed"
    Check InStr(problem, "could not be read") > 0, "P19 problem text: " & problem
    Check Not IsArray(v), "P19 no values returned for a broken range"
    pf = modStatusMigration.NewPreflight()
    pf(modStatusMigration.PF_READ_ERROR) = problem
    Check modStatusMigration.PreflightAbortReason(pf) = problem, "P19 the read error aborts the dry run"
    ok = False
    v = modStatusMigration.ReadColumnValues(ws, 1, 5, 7, ok, problem)
    Check ok And IsArray(v), "P19 control: a valid range is read"
    Check UBound(v) = 3, "P19 control: 3 values"

    ' ---- S5: combined real scenario -----------------------------------------------------------------------------------------
    ClearAll ws
    FillStandard ws                                       ' 8 rows: 4 x Absage
    ws.Range("A4:U12").AutoFilter modApplications.APP_COL_STATUS, "Absage"   ' hides rows 6,8,10,11 (4 rows)
    ws.Rows(9).Hidden = True                              ' manual: sheet row 9 (Absage, visible after the filter)
    ws.Cells(7, modApplications.APP_COL_STATUS).Locked = False   ' one status cell unlocked, 7 locked
    ws.Protect
    ThisWorkbook.Protect , True
    hiddenExpected = 5
    RunPfChecked ws, "S5", pf, res, errText, done
    Check done, "S5 completes on a protected, filtered workbook: " & errText
    Check PfN(pf, modStatusMigration.PF_ROWS_READ) = 8, "S5 Rows Read = 8: " & PfN(pf, modStatusMigration.PF_ROWS_READ)
    Check PfN(pf, modStatusMigration.PF_ROWS_CLASSIFIED) = 8, "S5 every data row classified"
    Check PfN(pf, modStatusMigration.PF_HIDDEN) = hiddenExpected, "S5 Hidden Rows = 5: " & PfN(pf, modStatusMigration.PF_HIDDEN)
    Check PfS(pf, modStatusMigration.PF_LOCKED) = "Mixed", "S5 Locked = Mixed: " & PfS(pf, modStatusMigration.PF_LOCKED)
    Check PfS(pf, modStatusMigration.PF_SHEET_PROT) = "Yes", "S5 worksheet protected"
    Check PfS(pf, modStatusMigration.PF_WB_PROT) = "Yes", "S5 workbook structure protected"
    Check PfS(pf, modStatusMigration.PF_AUTOFILTER) = "Yes", "S5 AutoFilter present"
    Check PfS(pf, modStatusMigration.PF_FILTER_APPLIED) = ExpFilterApplied(ws, True), "S5 filter applied = " & ExpFilterApplied(ws, True) & ", got " & PfS(pf, modStatusMigration.PF_FILTER_APPLIED)
    Check IsArray(res), "S5 result array exists"
    If IsArray(res) Then
        Check UBound(res, 1) = 8, "S5 result has 8 rows"
        Check modStatusMigration.StatusMigrationCount(res, "Unchanged") = 7 And modStatusMigration.StatusMigrationCount(res, "Normalizable") = 1, "S5 classification: 7 Unchanged + 1 Normalizable"
        For i = 1 To UBound(res, 1)
            Check CLng(res(i, modStatusMigration.MIG_F_ROW)) = 4 + i, "S5 result row " & i & " is sheet row " & (4 + i)
        Next i
    End If
    CheckCounts pf, "S5"
    rep = modStatusMigration.StatusMigrationDryRunReport()
    Check SummaryNumber(rep, "Total") = 8 And SummaryNumber(rep, "Rows read") = 8 And SummaryNumber(rep, "Hidden rows") = 5, "S5 report numbers"
    Check InStr(rep, "Status cells locked") > 0 And InStr(rep, "Mixed") > 0, "S5 report shows Mixed"
    Check InStr(rep, "Consistency         : OK") > 0, "S5 consistency OK"
    Check InStr(rep, "5 hidden row(s)") > 0, "S5 report warns about 5 hidden rows"
    Check ThisWorkbook.Worksheets.Count = sheetCount, "S5 no sheet added"
    ' restore the test workbook and PROVE it is back to the initial state
    ResetState ws
    ClearAll ws
    Check Not ws.AutoFilterMode, "restore: no AutoFilter"
    Check Not ws.ProtectContents, "restore: sheet not protected"
    Check Not ThisWorkbook.ProtectStructure, "restore: structure not protected"
    Check InStr(StateSig(ws), "H") = 0, "restore: no hidden row"
    Check InStr(StateSig(ws), "u") = 0, "restore: every status cell locked"
    Check ThisWorkbook.Worksheets.Count = sheetCount, "restore: sheet count unchanged"

    TestStatusMigrationPreflightSheetReport = ReportScen()
End Function
