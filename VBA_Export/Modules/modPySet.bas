Attribute VB_Name = "modPySet"
Option Explicit

Public Function PySetIntersection( _
    ByVal leftText As Variant, _
    ByVal rightText As Variant, _
    Optional ByVal delimiter As String = "、", _
    Optional ByVal outputDelimiter As String = "、", _
    Optional ByVal ignoreCase As Boolean = True) As String

    PySetIntersection = FilterSet(leftText, rightText, delimiter, outputDelimiter, ignoreCase, True)
End Function

Public Function PySetDifference( _
    ByVal leftText As Variant, _
    ByVal rightText As Variant, _
    Optional ByVal delimiter As String = "、", _
    Optional ByVal outputDelimiter As String = "、", _
    Optional ByVal ignoreCase As Boolean = True) As String

    PySetDifference = FilterSet(leftText, rightText, delimiter, outputDelimiter, ignoreCase, False)
End Function

Private Function FilterSet( _
    ByVal leftText As Variant, _
    ByVal rightText As Variant, _
    ByVal delimiter As String, _
    ByVal outputDelimiter As String, _
    ByVal ignoreCase As Boolean, _
    ByVal keepMatches As Boolean) As String

    Dim rightItems As Object
    Dim emitted As Object
    Dim item As Variant
    Dim value As String
    Dim key As String
    Dim isMatch As Boolean
    Dim result As String

    If Len(delimiter) = 0 Or Len(outputDelimiter) = 0 Then
        FilterSet = "#PY_DELIMITER!"
        Exit Function
    End If

    Set rightItems = CreateObject("Scripting.Dictionary")
    Set emitted = CreateObject("Scripting.Dictionary")
    For Each item In Split(CStr(rightText), delimiter)
        value = Trim$(CStr(item))
        If Len(value) > 0 Then
            key = NormalizeKey(value, ignoreCase)
            If Not rightItems.Exists(key) Then
                rightItems.Add key, True
            End If
        End If
    Next item

    For Each item In Split(CStr(leftText), delimiter)
        value = Trim$(CStr(item))
        If Len(value) > 0 Then
            key = NormalizeKey(value, ignoreCase)
            isMatch = rightItems.Exists(key)
            If isMatch = keepMatches And Not emitted.Exists(key) Then
                emitted.Add key, True
                AppendDelimited result, value, outputDelimiter
            End If
        End If
    Next item
    FilterSet = result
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
