Attribute VB_Name = "modPyText"
Option Explicit

Public Function PyUniqueJoin( _
    ByVal text As Variant, _
    Optional ByVal inputDelimiter As String = "、", _
    Optional ByVal outputDelimiter As String = "、", _
    Optional ByVal ignoreCase As Boolean = True) As String

    Dim seen As Object
    Dim item As Variant
    Dim value As String
    Dim result As String

    If Len(inputDelimiter) = 0 Or Len(outputDelimiter) = 0 Then
        PyUniqueJoin = "#PY_DELIMITER!"
        Exit Function
    End If

    Set seen = CreateObject("Scripting.Dictionary")
    For Each item In Split(CStr(text), inputDelimiter)
        value = Trim$(CStr(item))
        If Len(value) > 0 Then
            If Not seen.Exists(NormalizeKey(value, ignoreCase)) Then
                seen.Add NormalizeKey(value, ignoreCase), True
                AppendDelimited result, value, outputDelimiter
            End If
        End If
    Next item
    PyUniqueJoin = result
End Function

Public Function PyContainsAny( _
    ByVal text As Variant, _
    ByVal terms As Variant, _
    Optional ByVal delimiter As String = "、", _
    Optional ByVal ignoreCase As Boolean = True) As Boolean

    Dim item As Variant
    Dim sourceText As String
    Dim term As String

    If Len(delimiter) = 0 Then
        Exit Function
    End If

    sourceText = NormalizeKey(CStr(text), ignoreCase)
    For Each item In Split(CStr(terms), delimiter)
        term = Trim$(CStr(item))
        If Len(term) > 0 Then
            If InStr(1, sourceText, NormalizeKey(term, ignoreCase), vbBinaryCompare) > 0 Then
                PyContainsAny = True
                Exit Function
            End If
        End If
    Next item
End Function

Public Function PyContainsAll( _
    ByVal text As Variant, _
    ByVal terms As Variant, _
    Optional ByVal delimiter As String = "、", _
    Optional ByVal ignoreCase As Boolean = True) As Boolean

    Dim item As Variant
    Dim sourceText As String
    Dim term As String
    Dim hasTerm As Boolean

    If Len(delimiter) = 0 Then
        Exit Function
    End If

    sourceText = NormalizeKey(CStr(text), ignoreCase)
    For Each item In Split(CStr(terms), delimiter)
        term = Trim$(CStr(item))
        If Len(term) > 0 Then
            hasTerm = True
            If InStr(1, sourceText, NormalizeKey(term, ignoreCase), vbBinaryCompare) = 0 Then
                Exit Function
            End If
        End If
    Next item
    PyContainsAll = hasTerm
End Function

Public Function PyDistinctCount( _
    ByVal text As Variant, _
    Optional ByVal delimiter As String = "、", _
    Optional ByVal ignoreCase As Boolean = True) As Variant

    Dim seen As Object
    Dim item As Variant
    Dim value As String

    If Len(delimiter) = 0 Then
        PyDistinctCount = "#PY_DELIMITER!"
        Exit Function
    End If

    Set seen = CreateObject("Scripting.Dictionary")
    For Each item In Split(CStr(text), delimiter)
        value = Trim$(CStr(item))
        If Len(value) > 0 Then
            If Not seen.Exists(NormalizeKey(value, ignoreCase)) Then
                seen.Add NormalizeKey(value, ignoreCase), True
            End If
        End If
    Next item
    PyDistinctCount = seen.Count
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
