Attribute VB_Name = "modPyRegex"
Option Explicit

Private Const PY_REGEX_PATTERN_ERROR As String = "#PY_REGEX_PATTERN!"

Public Function PyRegexExtract( _
    ByVal text As Variant, _
    ByVal pattern As String, _
    Optional ByVal groupIndex As Long = 0, _
    Optional ByVal ignoreCase As Boolean = True) As String

    Dim regex As Object
    Dim matches As Object
    Dim match As Object

    On Error GoTo InvalidPattern
    Set regex = CreateObject("VBScript.RegExp")
    regex.Global = False
    regex.IgnoreCase = ignoreCase
    regex.pattern = pattern

    Set matches = regex.Execute(CStr(text))
    If matches.Count = 0 Then
        PyRegexExtract = ""
        Exit Function
    End If

    Set match = matches(0)
    If groupIndex = 0 Then
        PyRegexExtract = match.Value
    ElseIf groupIndex > 0 And groupIndex <= match.SubMatches.Count Then
        PyRegexExtract = CStr(match.SubMatches(groupIndex - 1))
    Else
        PyRegexExtract = ""
    End If
    Exit Function

InvalidPattern:
    PyRegexExtract = PY_REGEX_PATTERN_ERROR
End Function

Public Function PyRegexExtractAll( _
    ByVal text As Variant, _
    ByVal pattern As String, _
    Optional ByVal delimiter As String = "¡¢", _
    Optional ByVal groupIndex As Long = 0, _
    Optional ByVal uniqueOnly As Boolean = True, _
    Optional ByVal ignoreCase As Boolean = True) As String

    Dim regex As Object
    Dim matches As Object
    Dim match As Object
    Dim seen As Object
    Dim value As String
    Dim result As String

    If Len(delimiter) = 0 Then
        PyRegexExtractAll = "#PY_DELIMITER!"
        Exit Function
    End If

    On Error GoTo InvalidPattern
    Set regex = CreateObject("VBScript.RegExp")
    regex.Global = True
    regex.IgnoreCase = ignoreCase
    regex.pattern = pattern
    Set matches = regex.Execute(CStr(text))
    Set seen = CreateObject("Scripting.Dictionary")

    For Each match In matches
        value = RegexMatchValue(match, groupIndex)
        If Len(value) > 0 Then
            If Not uniqueOnly Or Not seen.Exists(NormalizeKey(value, ignoreCase)) Then
                AppendDelimited result, value, delimiter
                If uniqueOnly Then
                    seen.Add NormalizeKey(value, ignoreCase), True
                End If
            End If
        End If
    Next match

    PyRegexExtractAll = result
    Exit Function

InvalidPattern:
    PyRegexExtractAll = PY_REGEX_PATTERN_ERROR
End Function

Public Function PyRegexReplace( _
    ByVal text As Variant, _
    ByVal pattern As String, _
    ByVal replacement As String, _
    Optional ByVal replaceAll As Boolean = True, _
    Optional ByVal ignoreCase As Boolean = True) As String

    Dim regex As Object

    On Error GoTo InvalidPattern
    Set regex = CreateObject("VBScript.RegExp")
    regex.Global = replaceAll
    regex.IgnoreCase = ignoreCase
    regex.pattern = pattern
    PyRegexReplace = regex.Replace(CStr(text), replacement)
    Exit Function

InvalidPattern:
    PyRegexReplace = PY_REGEX_PATTERN_ERROR
End Function

Private Function RegexMatchValue(ByVal match As Object, ByVal groupIndex As Long) As String
    If groupIndex = 0 Then
        RegexMatchValue = CStr(match.Value)
    ElseIf groupIndex > 0 And groupIndex <= match.SubMatches.Count Then
        RegexMatchValue = CStr(match.SubMatches(groupIndex - 1))
    Else
        RegexMatchValue = ""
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
