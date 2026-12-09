Attribute VB_Name = "modCalendarSheet"
Option Explicit
'===============================================================================
' modCalendarSheet - worksheet functions (UDFs) for the Persian calendar
'
' Public functions of this module can be used directly in cell formulas:
'
'   =JalaliText(M5)                    1405/09/16
'   =JalaliText(M5, "DD MMMM YYYY")    16 <Persian month name> 1405
'   =JalaliText(M5, , TRUE)            Persian digits
'
' JalaliText(dateValue [, format [, persianDigits]])
'   dateValue      a date / serial number, German date text (DD.MM.YYYY,
'                  YYYY-MM-DD) or Jalali text (YYYY/MM/DD, year 1200-1600).
'                  Persian and Arabic-Indic digits are accepted.
'   format         optional, default "YYYY/MM/DD"; see modCalendar for the
'                  format letters.  Empty / omitted = default.
'   persianDigits  optional, default FALSE (ASCII digits, so that the text
'                  sorts chronologically and can be parsed back).
'   Result         ""       if dateValue is empty (or only blank text)
'                  text     the Jalali date
'                  #VALUE!  if dateValue is not a valid date, the date is
'                           outside the supported range, or an argument has
'                           the wrong type
'                  an error value in dateValue (#N/A, ...) is passed through
'
' Design rules
'   * Pure function: no worksheet access, no Application.Volatile, no side
'     effects (Excel ignores worksheet changes made from a UDF anyway).
'   * Locale independent: nothing here depends on Windows regional settings.
'   * All calendar logic stays in modCalendar / modValidation; this module only
'     adapts it to the worksheet calling convention.
'   * Excel's 1900 date system is assumed (Workbook.Date1904 = False).
'   * The UDF is only available while this module is part of the workbook
'     (macro-enabled .xlsm).  Without it the cell shows #NAME?.
'===============================================================================

Public Const JALALI_TEXT_DEFAULT_FORMAT As String = "YYYY/MM/DD"

Private Const ERR_VALUE As Long = 2015      ' #VALUE!  (CVErr argument)
Private Const ERR_PARAM_NOT_FOUND As Long = 448   ' Missing-argument error variant

'-------------------------------------------------------------------------------
' Internal helpers
'-------------------------------------------------------------------------------

' Number of dimensions of an array (0 if it is not an array).
Private Function ArrayDims(ByVal a As Variant) As Long
    Dim n As Long, x As Long
    If Not IsArray(a) Then Exit Function
    On Error Resume Next
    Do
        x = UBound(a, n + 1)
        If Err.Number <> 0 Then Exit Do
        n = n + 1
    Loop
    Err.Clear
    On Error GoTo 0
    ArrayDims = n
End Function

' Reduces a worksheet argument to a scalar.  A Range object (or an array with
' exactly one element) becomes its value; a larger array is rejected (ok = False).
' The element is copied through a temporary variable: assigning inner(i) back to
' inner itself raises error 91 in LibreOffice Basic.
Private Function ScalarOf(ByVal v As Variant, ByRef ok As Boolean) As Variant
    Dim o As Object
    Dim inner As Variant
    Dim elem As Variant
    ok = True
    ScalarOf = Empty
    If IsObject(v) Then
        Set o = v
        If o Is Nothing Then Exit Function
        inner = o.Value
    Else
        inner = v
    End If
    If IsArray(inner) Then
        Select Case ArrayDims(inner)
            Case 1
                If UBound(inner, 1) = LBound(inner, 1) Then
                    elem = inner(LBound(inner, 1))
                    inner = elem
                Else
                    ok = False
                    Exit Function
                End If
            Case 2
                If UBound(inner, 1) = LBound(inner, 1) And UBound(inner, 2) = LBound(inner, 2) Then
                    elem = inner(LBound(inner, 1), LBound(inner, 2))
                    inner = elem
                Else
                    ok = False
                    Exit Function
                End If
            Case Else
                ok = False
                Exit Function
        End Select
    End If
    ScalarOf = inner
End Function

' Removes characters that often come along with pasted Persian text:
' no-break space, zero-width (non-)joiner and the left/right marks.
Private Function CleanText(ByVal s As String) As String
    s = Replace(s, ChrW(160), " ")
    s = Replace(s, ChrW(8203), "")
    s = Replace(s, ChrW(8204), "")
    s = Replace(s, ChrW(8206), "")
    s = Replace(s, ChrW(8207), "")
    CleanText = Trim$(s)
End Function

'-------------------------------------------------------------------------------
' Core (no worksheet conventions): usable and testable from any VBA code
'-------------------------------------------------------------------------------

' Converts v to Jalali text.
'   Returns True and result = "" for an empty value,
'   True and the text for a valid date,
'   False (result = "") for anything that is not a usable date.
Public Function TryJalaliText(ByVal v As Variant, ByVal fmt As String, _
                              ByVal persianDigits As Boolean, _
                              ByRef result As String) As Boolean
    Dim d As Date
    Dim wasJalali As Boolean
    Dim ok As Boolean
    Dim txt As String

    TryJalaliText = False
    result = ""
    v = ScalarOf(v, ok)
    If Not ok Then Exit Function
    If IsError(v) Then Exit Function
    If IsEmpty(v) Then
        TryJalaliText = True
        Exit Function
    End If
    If IsNull(v) Then
        TryJalaliText = True
        Exit Function
    End If
    If IsArray(v) Then Exit Function
    If VarType(v) = vbString Then
        txt = CleanText(CStr(v))
        If Len(txt) = 0 Then
            TryJalaliText = True
            Exit Function
        End If
        v = txt
    End If
    If Not modValidation.ParseDateFlexible(v, d, wasJalali) Then Exit Function
    If Len(fmt) = 0 Then fmt = JALALI_TEXT_DEFAULT_FORMAT
    txt = modCalendar.FormatJalaliFromDate(d, fmt, persianDigits)
    If Len(txt) = 0 Then Exit Function
    result = txt
    TryJalaliText = True
End Function

'-------------------------------------------------------------------------------
' Worksheet function
'-------------------------------------------------------------------------------

' The optional parameters are deliberately ByRef (not ByVal): IsMissing is only
' reliable for ByRef Variants.  They are never modified.
Public Function JalaliText(ByVal dateValue As Variant, _
                           Optional ByRef fmt As Variant, _
                           Optional ByRef persianDigits As Variant) As Variant
    Dim ok As Boolean
    Dim f As Variant, p As Variant, v As Variant
    Dim fmtText As String
    Dim usePersian As Boolean
    Dim omitted As Boolean
    Dim res As String

    On Error GoTo Fail

    ' --- format ---------------------------------------------------------------
    fmtText = JALALI_TEXT_DEFAULT_FORMAT
    ' IsMissing must be called directly on the parameter (it does not survive being
    ' passed on to a helper procedure).  A skipped slot such as =JalaliText(A1,,TRUE)
    ' may also arrive as the error variant 448 ("named argument not found").
    omitted = IsMissing(fmt)
    If Not omitted Then
        If IsError(fmt) Then omitted = (CLng(fmt) = ERR_PARAM_NOT_FOUND)
    End If
    If Not omitted Then
        f = ScalarOf(fmt, ok)
        If Not ok Then GoTo BadValue
        If IsError(f) Then
            JalaliText = f
            Exit Function
        End If
        If Not (IsEmpty(f) Or IsNull(f)) Then
            If VarType(f) <> vbString Then GoTo BadValue
            If Len(CStr(f)) > 0 Then fmtText = CStr(f)
        End If
    End If

    ' --- digits flag --------------------------------------------------------
    usePersian = False
    omitted = IsMissing(persianDigits)
    If Not omitted Then
        If IsError(persianDigits) Then omitted = (CLng(persianDigits) = ERR_PARAM_NOT_FOUND)
    End If
    If Not omitted Then
        p = ScalarOf(persianDigits, ok)
        If Not ok Then GoTo BadValue
        If IsError(p) Then
            JalaliText = p
            Exit Function
        End If
        If Not (IsEmpty(p) Or IsNull(p)) Then
            Select Case VarType(p)
                Case vbBoolean
                    usePersian = CBool(p)
                Case vbInteger, vbLong, vbSingle, vbDouble, vbCurrency
                    usePersian = (CDbl(p) <> 0)
                Case Else
                    GoTo BadValue
            End Select
        End If
    End If

    ' --- the date -----------------------------------------------------------
    v = ScalarOf(dateValue, ok)
    If Not ok Then GoTo BadValue
    If IsError(v) Then
        JalaliText = v          ' pass #N/A etc. through
        Exit Function
    End If
    If Not TryJalaliText(v, fmtText, usePersian, res) Then GoTo BadValue
    JalaliText = res
    Exit Function

BadValue:
    JalaliText = CVErr(ERR_VALUE)
    Exit Function
Fail:
    JalaliText = CVErr(ERR_VALUE)
End Function
