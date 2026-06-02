Attribute VB_Name = "modPyUtility"
Option Explicit

Private Const PY_DELIMITER_ERROR As String = "#PY_DELIMITER!"
Private Const PY_NUMBER_ERROR As String = "#PY_NUMBER!"
Private Const PY_REGEX_PATTERN_ERROR As String = "#PY_REGEX_PATTERN!"
Private Const PY_UNIT_ERROR As String = "#PY_UNIT!"

Public Function PyNormalizeList( _
    ByVal text As Variant, _
    Optional ByVal inputSeparators As String = "，,、|;；", _
    Optional ByVal outputDelimiter As String = "、", _
    Optional ByVal uniqueOnly As Boolean = True, _
    Optional ByVal ignoreCase As Boolean = True) As String

    Dim normalized As String
    Dim separator As String
    Dim index As Long

    If Len(inputSeparators) = 0 Or Len(outputDelimiter) = 0 Then
        PyNormalizeList = PY_DELIMITER_ERROR
        Exit Function
    End If

    normalized = CStr(text)
    normalized = Replace(normalized, vbCrLf, outputDelimiter)
    normalized = Replace(normalized, vbCr, outputDelimiter)
    normalized = Replace(normalized, vbLf, outputDelimiter)

    For index = 1 To Len(inputSeparators)
        separator = Mid$(inputSeparators, index, 1)
        normalized = Replace(normalized, separator, outputDelimiter)
    Next index

    PyNormalizeList = JoinDelimitedText(normalized, outputDelimiter, outputDelimiter, uniqueOnly, ignoreCase)
End Function

Public Function PyExtractCodes( _
    ByVal text As Variant, _
    Optional ByVal pattern As String = "[A-Z]{2,4}[0-9]{2,6}", _
    Optional ByVal delimiter As String = "、", _
    Optional ByVal uniqueOnly As Boolean = True) As String

    Dim regex As Object
    Dim matches As Object
    Dim match As Object
    Dim seen As Object
    Dim value As String
    Dim result As String

    If Len(delimiter) = 0 Then
        PyExtractCodes = PY_DELIMITER_ERROR
        Exit Function
    End If

    On Error GoTo InvalidPattern
    Set regex = CreateObject("VBScript.RegExp")
    regex.Global = True
    regex.IgnoreCase = True
    regex.pattern = pattern
    Set matches = regex.Execute(CStr(text))
    Set seen = CreateObject("Scripting.Dictionary")

    For Each match In matches
        value = UCase$(CStr(match.Value))
        If Len(value) > 0 Then
            If Not uniqueOnly Or Not seen.Exists(value) Then
                AppendDelimited result, value, delimiter
                If uniqueOnly Then
                    seen.Add value, True
                End If
            End If
        End If
    Next match

    PyExtractCodes = result
    Exit Function

InvalidPattern:
    PyExtractCodes = PY_REGEX_PATTERN_ERROR
End Function

Public Function PyMatchTerms( _
    ByVal text As Variant, _
    ByVal terms As Variant, _
    Optional ByVal delimiter As String = "、", _
    Optional ByVal outputDelimiter As String = "、", _
    Optional ByVal ignoreCase As Boolean = True) As String

    Dim item As Variant
    Dim sourceText As String
    Dim term As String
    Dim result As String
    Dim seen As Object
    Dim key As String

    If Len(delimiter) = 0 Or Len(outputDelimiter) = 0 Then
        PyMatchTerms = PY_DELIMITER_ERROR
        Exit Function
    End If

    Set seen = CreateObject("Scripting.Dictionary")
    sourceText = NormalizeKey(CStr(text), ignoreCase)

    For Each item In Split(CStr(terms), delimiter)
        term = Trim$(CStr(item))
        If Len(term) > 0 Then
            key = NormalizeKey(term, ignoreCase)
            If InStr(1, sourceText, key, vbBinaryCompare) > 0 Then
                If Not seen.Exists(key) Then
                    seen.Add key, True
                    AppendDelimited result, term, outputDelimiter
                End If
            End If
        End If
    Next item

    PyMatchTerms = result
End Function

Public Function PyGroupMatchCount( _
    ByVal text As Variant, _
    ByVal groups As Variant, _
    Optional ByVal groupDelimiter As String = "|", _
    Optional ByVal termDelimiter As String = "、", _
    Optional ByVal ignoreCase As Boolean = True) As Variant

    Dim group As Variant
    Dim groupText As String
    Dim count As Long

    If Len(groupDelimiter) = 0 Or Len(termDelimiter) = 0 Then
        PyGroupMatchCount = PY_DELIMITER_ERROR
        Exit Function
    End If

    For Each group In Split(CStr(groups), groupDelimiter)
        groupText = Trim$(CStr(group))
        If Len(groupText) > 0 Then
            If TermGroupHasMatch(CStr(text), groupText, termDelimiter, ignoreCase) Then
                count = count + 1
            End If
        End If
    Next group

    PyGroupMatchCount = count
End Function

Public Function PyJoinRange( _
    ByVal values As Object, _
    Optional ByVal outputDelimiter As String = "、", _
    Optional ByVal uniqueOnly As Boolean = True, _
    Optional ByVal ignoreCase As Boolean = True) As String

    Dim cell As Object
    Dim seen As Object
    Dim value As String
    Dim key As String
    Dim result As String

    If Len(outputDelimiter) = 0 Then
        PyJoinRange = PY_DELIMITER_ERROR
        Exit Function
    End If

    On Error GoTo InvalidRange
    Set seen = CreateObject("Scripting.Dictionary")

    For Each cell In values.Cells
        If IsError(cell.Value) Then
            PyJoinRange = "#PY_VALUE!"
            Exit Function
        End If
        value = Trim$(CStr(cell.Value))
        If Len(value) > 0 Then
            key = NormalizeKey(value, ignoreCase)
            If Not uniqueOnly Or Not seen.Exists(key) Then
                AppendDelimited result, value, outputDelimiter
                If uniqueOnly Then
                    seen.Add key, True
                End If
            End If
        End If
    Next cell

    PyJoinRange = result
    Exit Function

InvalidRange:
    PyJoinRange = "#PY_RANGE!"
End Function

Public Function PyConvertAmountUnit( _
    ByVal value As Variant, _
    ByVal sourceUnit As String, _
    ByVal targetUnit As String) As Variant

    Dim sourceFactor As Double
    Dim targetFactor As Double

    If IsError(value) Then
        PyConvertAmountUnit = PY_NUMBER_ERROR
        Exit Function
    End If

    If Len(Trim$(CStr(value))) = 0 Then
        PyConvertAmountUnit = ""
        Exit Function
    End If

    If Not IsNumeric(value) Then
        PyConvertAmountUnit = PY_NUMBER_ERROR
        Exit Function
    End If

    sourceFactor = UnitFactor(Trim$(sourceUnit))
    targetFactor = UnitFactor(Trim$(targetUnit))
    If sourceFactor = 0 Or targetFactor = 0 Then
        PyConvertAmountUnit = PY_UNIT_ERROR
        Exit Function
    End If

    PyConvertAmountUnit = CDbl(value) * sourceFactor / targetFactor
End Function

Private Function JoinDelimitedText( _
    ByVal text As String, _
    ByVal inputDelimiter As String, _
    ByVal outputDelimiter As String, _
    ByVal uniqueOnly As Boolean, _
    ByVal ignoreCase As Boolean) As String

    Dim item As Variant
    Dim value As String
    Dim key As String
    Dim result As String
    Dim seen As Object

    Set seen = CreateObject("Scripting.Dictionary")
    For Each item In Split(text, inputDelimiter)
        value = Trim$(CStr(item))
        If Len(value) > 0 Then
            key = NormalizeKey(value, ignoreCase)
            If Not uniqueOnly Or Not seen.Exists(key) Then
                AppendDelimited result, value, outputDelimiter
                If uniqueOnly Then
                    seen.Add key, True
                End If
            End If
        End If
    Next item
    JoinDelimitedText = result
End Function

Private Function TermGroupHasMatch( _
    ByVal text As String, _
    ByVal terms As String, _
    ByVal delimiter As String, _
    ByVal ignoreCase As Boolean) As Boolean

    Dim item As Variant
    Dim sourceText As String
    Dim term As String

    sourceText = NormalizeKey(text, ignoreCase)
    For Each item In Split(terms, delimiter)
        term = Trim$(CStr(item))
        If Len(term) > 0 Then
            If InStr(1, sourceText, NormalizeKey(term, ignoreCase), vbBinaryCompare) > 0 Then
                TermGroupHasMatch = True
                Exit Function
            End If
        End If
    Next item
End Function

Private Function UnitFactor(ByVal unit As String) As Double
    If unit = "元" Then
        UnitFactor = 1
    ElseIf unit = "万元" Then
        UnitFactor = 10000
    ElseIf unit = "亿元" Then
        UnitFactor = 100000000
    End If
End Function

Private Function NormalizeKey(ByVal value As String, ByVal ignoreCase As Boolean) As String
    If ignoreCase Then
        NormalizeKey = UCase$(value)
    Else
        NormalizeKey = value
    End If
End Function

Private Sub AppendDelimited(ByRef result As String, ByVal value As String, ByVal delimiter As String)
    If Len(result) = 0 Then
        result = value
    Else
        result = result & delimiter & value
    End If
End Sub
