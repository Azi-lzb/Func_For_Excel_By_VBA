Attribute VB_Name = "modPyLookup"
Option Explicit

Public Function PyLookupJoin( _
    ByVal lookupValue As Variant, _
    ByVal lookupRange As Range, _
    ByVal returnRange As Range, _
    Optional ByVal outputDelimiter As String = "¡¢", _
    Optional ByVal uniqueOnly As Boolean = True, _
    Optional ByVal ignoreCase As Boolean = True) As String

    Dim seen As Object
    Dim lookupKey As String
    Dim cellKey As String
    Dim value As String
    Dim result As String
    Dim index As Long

    If Len(outputDelimiter) = 0 Then
        PyLookupJoin = "#PY_DELIMITER!"
        Exit Function
    End If
    If lookupRange.Cells.Count <> returnRange.Cells.Count Then
        PyLookupJoin = "#PY_RANGE_SIZE!"
        Exit Function
    End If

    lookupKey = NormalizeKey(Trim$(CStr(lookupValue)), ignoreCase)
    Set seen = CreateObject("Scripting.Dictionary")

    For index = 1 To lookupRange.Cells.Count
        cellKey = NormalizeKey(Trim$(CStr(lookupRange.Cells(index).Value)), ignoreCase)
        If cellKey = lookupKey Then
            value = Trim$(CStr(returnRange.Cells(index).Value))
            If Len(value) > 0 Then
                If Not uniqueOnly Or Not seen.Exists(NormalizeKey(value, ignoreCase)) Then
                    AppendDelimited result, value, outputDelimiter
                    If uniqueOnly Then
                        seen.Add NormalizeKey(value, ignoreCase), True
                    End If
                End If
            End If
        End If
    Next index
    PyLookupJoin = result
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
