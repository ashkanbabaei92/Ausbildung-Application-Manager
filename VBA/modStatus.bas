Attribute VB_Name = "modStatus"
Option Explicit
'===============================================================================
' modStatus - the single source of truth for application statuses
'
' Owns the official spelling of every status, the default status list (in its
' display order) and the split into open and closed statuses.  Other modules
' must not write status names as string literals; they use the constants and
' functions below.
'
' Scope and rules:
'   * Pure functions.  No worksheet access (the user-editable lists on the
'     sheet "Listen" are read by modApplications.GetStatuses /
'     GetClosedStatuses, which fall back to the official lists of this module).
'   * Depends only on modUtilities (CellText, InList).  No other module is
'     required, so there is no circular dependency.
'   * Comparison is case-insensitive and ignores leading/trailing blanks.
'   * Invalid input (unknown text, Empty, Null, error value, array) is never an
'     error: Is* functions return False, CanonicalStatus returns "".
'   * "Open" = official status that is not closed.  An unknown status is
'     neither open nor closed.
'   * Names with umlauts cannot be Const in the generated ASCII modules, so
'     those four statuses are functions (StatusConfirmation, ...).
'   * Public procedure names must be unique across the project (lint E010), so
'     the lists are called Official* (modApplications keeps DefaultStatuses,
'     GetStatuses, IsClosedStatus ... with their old behaviour).
'   * The sheet "Listen" may extend or shorten the lists at run time; modStatus
'     always answers for the OFFICIAL (built-in) statuses only.
'===============================================================================

' Statuses without umlauts
Public Const STATUS_DRAFT As String = "Entwurf"
Public Const STATUS_APPLIED As String = "Beworben"
Public Const STATUS_TRIAL_WORK As String = "Probearbeit"
Public Const STATUS_OFFER As String = "Zusage"
Public Const STATUS_REJECTED As String = "Absage"
Public Const STATUS_NO_RESPONSE As String = "Keine Antwort"

'-------------------------------------------------------------------------------
' Statuses with umlauts
'-------------------------------------------------------------------------------

Public Function StatusConfirmation() As String
    StatusConfirmation = "Eingangsbest" & ChrW(228) & "tigung"
End Function

Public Function StatusInquiry() As String
    StatusInquiry = "R" & ChrW(252) & "ckfrage"
End Function

Public Function StatusInterview() As String
    StatusInterview = "Vorstellungsgespr" & ChrW(228) & "ch"
End Function

Public Function StatusWithdrawn() As String
    StatusWithdrawn = "Zur" & ChrW(252) & "ckgezogen"
End Function

'-------------------------------------------------------------------------------
' Official lists (0-based Variant arrays; a new array on every call)
'-------------------------------------------------------------------------------

' All statuses in display order (this order is used for the drop-down list).
Public Function OfficialStatuses() As Variant
    OfficialStatuses = Array(STATUS_DRAFT, STATUS_APPLIED, StatusConfirmation(), _
        StatusInquiry(), StatusInterview(), STATUS_TRIAL_WORK, STATUS_OFFER, _
        STATUS_REJECTED, StatusWithdrawn(), STATUS_NO_RESPONSE)
End Function

' Statuses that close an application (no follow-ups, no open tasks).
Public Function OfficialClosedStatuses() As Variant
    OfficialClosedStatuses = Array(STATUS_OFFER, STATUS_REJECTED, StatusWithdrawn(), _
        STATUS_NO_RESPONSE)
End Function

' All official statuses that are not closed, in display order.
Public Function OfficialOpenStatuses() As Variant
    Dim lst As Variant
    Dim res() As String
    Dim item As Variant
    Dim n As Long
    lst = OfficialStatuses()
    ReDim res(0 To UBound(lst))
    For Each item In lst
        If Not IsOfficialClosedStatus(item) Then
            res(n) = CStr(item)
            n = n + 1
        End If
    Next item
    ReDim Preserve res(0 To n - 1)
    OfficialOpenStatuses = res
End Function

' Status given to a new application that has no status: "Beworben" if an
' application date is present, otherwise the draft status.
Public Function InitialStatusFor(ByVal hasApplicationDate As Boolean) As String
    If hasApplicationDate Then
        InitialStatusFor = STATUS_APPLIED
    Else
        InitialStatusFor = STATUS_DRAFT
    End If
End Function

'-------------------------------------------------------------------------------
' Queries (case-insensitive, trimmed; v may be any Variant, e.g. a cell value)
'-------------------------------------------------------------------------------

' True if v is one of the official statuses.
Public Function IsOfficialStatus(ByVal v As Variant) As Boolean
    IsOfficialStatus = modUtilities.InList(v, OfficialStatuses())
End Function

' True if v is an official status that closes an application.
Public Function IsOfficialClosedStatus(ByVal v As Variant) As Boolean
    IsOfficialClosedStatus = modUtilities.InList(v, OfficialClosedStatuses())
End Function

' True if v is an official status that is not closed.  Unknown -> False.
Public Function IsOfficialOpenStatus(ByVal v As Variant) As Boolean
    IsOfficialOpenStatus = IsOfficialStatus(v) And Not IsOfficialClosedStatus(v)
End Function

' True for the draft status "Entwurf" (the only status allowed without an
' application date).
Public Function IsDraftStatus(ByVal v As Variant) As Boolean
    IsDraftStatus = (StrComp(modUtilities.CellText(v), STATUS_DRAFT, vbTextCompare) = 0)
End Function

' True for the two decision statuses "Zusage" and "Absage" (the response date is
' filled in automatically when one of them is set).
Public Function IsDecisionStatus(ByVal v As Variant) As Boolean
    Dim t As String
    t = modUtilities.CellText(v)
    IsDecisionStatus = (StrComp(t, STATUS_OFFER, vbTextCompare) = 0) Or _
                       (StrComp(t, STATUS_REJECTED, vbTextCompare) = 0)
End Function

' The official spelling of v ("absage" -> "Absage"), or "" if v is not an
' official status.
Public Function CanonicalStatus(ByVal v As Variant) As String
    Dim lst As Variant
    Dim item As Variant
    Dim t As String
    t = modUtilities.CellText(v)
    If Len(t) = 0 Then Exit Function
    lst = OfficialStatuses()
    For Each item In lst
        If StrComp(CStr(item), t, vbTextCompare) = 0 Then
            CanonicalStatus = CStr(item)
            Exit Function
        End If
    Next item
End Function
