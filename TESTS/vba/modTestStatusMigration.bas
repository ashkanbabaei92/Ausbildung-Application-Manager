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
