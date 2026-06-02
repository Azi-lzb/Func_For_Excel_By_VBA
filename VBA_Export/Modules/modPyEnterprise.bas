Attribute VB_Name = "modPyEnterprise"
Option Explicit

Private Const PY_NUMBER_ERROR As String = "#PY_NUMBER!"
Private Const PY_RANGE_SIZE_ERROR As String = "#PY_RANGE_SIZE!"
Private Const PY_STANDARD_ERROR As String = "#PY_STANDARD!"
Private Const PY_THRESHOLD_ERROR As String = "#PY_THRESHOLD!"

Public Function PyPrefixLookup( _
    ByVal value As Variant, _
    ByVal prefixRange As Object, _
    ByVal returnRange As Object, _
    Optional ByVal defaultValue As String = "", _
    Optional ByVal ignoreCase As Boolean = True) As String

    Dim index As Long
    Dim prefix As String
    Dim sourceValue As String
    Dim bestLength As Long
    Dim fallbackValue As String
    Dim result As String

    On Error GoTo InvalidRange
    If prefixRange.Cells.Count <> returnRange.Cells.Count Then
        PyPrefixLookup = PY_RANGE_SIZE_ERROR
        Exit Function
    End If

    sourceValue = NormalizeKey(Trim$(CStr(value)), ignoreCase)
    fallbackValue = defaultValue
    For index = 1 To prefixRange.Cells.Count
        prefix = Trim$(CStr(prefixRange.Cells.Item(index).Value))
        If UCase$(prefix) = "DEFAULT" Then
            fallbackValue = CStr(returnRange.Cells.Item(index).Value)
        ElseIf Len(prefix) > 0 Then
            If Left$(sourceValue, Len(prefix)) = NormalizeKey(prefix, ignoreCase) Then
                If Len(prefix) > bestLength Then
                    bestLength = Len(prefix)
                    result = CStr(returnRange.Cells.Item(index).Value)
                End If
            End If
        End If
    Next index

    If bestLength > 0 Then
        PyPrefixLookup = result
    Else
        PyPrefixLookup = fallbackValue
    End If
    Exit Function

InvalidRange:
    PyPrefixLookup = PY_RANGE_SIZE_ERROR
End Function

Public Function PyThresholdMatch(ByVal value As Variant, ByVal thresholdText As Variant) As Variant
    Dim hasLower As Boolean
    Dim hasUpper As Boolean
    Dim lower As Double
    Dim upper As Double
    Dim numberValue As Double

    If Not TryParseThreshold(thresholdText, lower, hasLower, upper, hasUpper) Then
        PyThresholdMatch = PY_THRESHOLD_ERROR
        Exit Function
    End If

    If Not TryGetNumber(value, numberValue) Then
        PyThresholdMatch = PY_NUMBER_ERROR
        Exit Function
    End If

    PyThresholdMatch = NumberMatchesThreshold(numberValue, lower, hasLower, upper, hasUpper)
End Function

Public Function PyThresholdLower(ByVal thresholdText As Variant) As Variant
    Dim hasLower As Boolean
    Dim hasUpper As Boolean
    Dim lower As Double
    Dim upper As Double

    If Not TryParseThreshold(thresholdText, lower, hasLower, upper, hasUpper) Then
        PyThresholdLower = PY_THRESHOLD_ERROR
        Exit Function
    End If

    If hasLower Then
        PyThresholdLower = lower
    Else
        PyThresholdLower = ""
    End If
End Function

Public Function PyThresholdUpper(ByVal thresholdText As Variant) As Variant
    Dim hasLower As Boolean
    Dim hasUpper As Boolean
    Dim lower As Double
    Dim upper As Double

    If Not TryParseThreshold(thresholdText, lower, hasLower, upper, hasUpper) Then
        PyThresholdUpper = PY_THRESHOLD_ERROR
        Exit Function
    End If

    If hasUpper Then
        PyThresholdUpper = upper
    Else
        PyThresholdUpper = ""
    End If
End Function

Public Function PyNormalizeByMap( _
    ByVal value As Variant, _
    ByVal lookupRange As Object, _
    ByVal returnRange As Object, _
    Optional ByVal defaultValue As String = "", _
    Optional ByVal ignoreCase As Boolean = True) As String

    Dim index As Long
    Dim lookupValue As String
    Dim sourceValue As String

    On Error GoTo InvalidRange
    If lookupRange.Cells.Count <> returnRange.Cells.Count Then
        PyNormalizeByMap = PY_RANGE_SIZE_ERROR
        Exit Function
    End If

    sourceValue = Trim$(CStr(value))
    For index = 1 To lookupRange.Cells.Count
        lookupValue = Trim$(CStr(lookupRange.Cells.Item(index).Value))
        If NormalizeKey(sourceValue, ignoreCase) = NormalizeKey(lookupValue, ignoreCase) Then
            PyNormalizeByMap = CStr(returnRange.Cells.Item(index).Value)
            Exit Function
        End If
    Next index

    If Len(defaultValue) > 0 Then
        PyNormalizeByMap = defaultValue
    Else
        PyNormalizeByMap = sourceValue
    End If
    Exit Function

InvalidRange:
    PyNormalizeByMap = PY_RANGE_SIZE_ERROR
End Function

Public Function PyClassifyEnterprise( _
    ByVal category As Variant, _
    ByVal employees As Variant, _
    ByVal revenue As Variant, _
    ByVal assets As Variant, _
    ByVal standardRange As Object) As String

    Dim rowIndex As Long
    Dim categoryRows As Collection
    Dim result As String

    On Error GoTo InvalidStandard
    If standardRange.Columns.Count < 6 Then
        PyClassifyEnterprise = PY_RANGE_SIZE_ERROR
        Exit Function
    End If

    Set categoryRows = New Collection
    For rowIndex = 1 To standardRange.Rows.Count
        If NormalizeKey(Trim$(CStr(standardRange.Cells.Item(rowIndex, 1).Value)), True) = _
            NormalizeKey(Trim$(CStr(category)), True) Then
            categoryRows.Add rowIndex
        End If
    Next rowIndex

    If categoryRows.Count = 0 Then
        PyClassifyEnterprise = PY_STANDARD_ERROR
        Exit Function
    End If

    result = MatchEnterpriseSize(categoryRows, standardRange, employees, revenue, assets)
    PyClassifyEnterprise = result
    Exit Function

InvalidStandard:
    PyClassifyEnterprise = PY_STANDARD_ERROR
End Function

Private Function MatchEnterpriseSize( _
    ByVal categoryRows As Collection, _
    ByVal standardRange As Object, _
    ByVal employees As Variant, _
    ByVal revenue As Variant, _
    ByVal assets As Variant) As String

    Dim sizeColumn As Long
    Dim sizeLabel As String
    Dim allPass As Boolean
    Dim anyPass As Boolean
    Dim status As String

    For sizeColumn = 3 To 5
        allPass = AllIndicatorsMatch(categoryRows, standardRange, sizeColumn, employees, revenue, assets, status)
        If status <> "" Then
            MatchEnterpriseSize = status
            Exit Function
        End If
        If allPass Then
            sizeLabel = SizeLabelForColumn(sizeColumn)
            MatchEnterpriseSize = sizeLabel
            Exit Function
        End If
    Next sizeColumn

    anyPass = AnyIndicatorMatches(categoryRows, standardRange, 6, employees, revenue, assets, status)
    If status <> "" Then
        MatchEnterpriseSize = status
        Exit Function
    End If
    If anyPass Then
        MatchEnterpriseSize = "微型"
    Else
        MatchEnterpriseSize = "无法判定"
    End If
End Function

Private Function AllIndicatorsMatch( _
    ByVal categoryRows As Collection, _
    ByVal standardRange As Object, _
    ByVal sizeColumn As Long, _
    ByVal employees As Variant, _
    ByVal revenue As Variant, _
    ByVal assets As Variant, _
    ByRef status As String) As Boolean

    Dim rowIndex As Variant
    Dim indicatorValue As Variant
    Dim numberValue As Double
    Dim lower As Double
    Dim upper As Double
    Dim hasLower As Boolean
    Dim hasUpper As Boolean

    AllIndicatorsMatch = True
    For Each rowIndex In categoryRows
        indicatorValue = ValueForIndicator(CStr(standardRange.Cells.Item(CLng(rowIndex), 2).Value), employees, revenue, assets, status)
        If status <> "" Then
            Exit Function
        End If
        If Not TryParseThreshold(standardRange.Cells.Item(CLng(rowIndex), sizeColumn).Value, lower, hasLower, upper, hasUpper) Then
            status = PY_THRESHOLD_ERROR
            Exit Function
        End If
        If Not TryGetNumber(indicatorValue, numberValue) Then
            AllIndicatorsMatch = False
        ElseIf Not NumberMatchesThreshold(numberValue, lower, hasLower, upper, hasUpper) Then
            AllIndicatorsMatch = False
        End If
    Next rowIndex
End Function

Private Function AnyIndicatorMatches( _
    ByVal categoryRows As Collection, _
    ByVal standardRange As Object, _
    ByVal sizeColumn As Long, _
    ByVal employees As Variant, _
    ByVal revenue As Variant, _
    ByVal assets As Variant, _
    ByRef status As String) As Boolean

    Dim rowIndex As Variant
    Dim indicatorValue As Variant
    Dim numberValue As Double
    Dim lower As Double
    Dim upper As Double
    Dim hasLower As Boolean
    Dim hasUpper As Boolean

    For Each rowIndex In categoryRows
        indicatorValue = ValueForIndicator(CStr(standardRange.Cells.Item(CLng(rowIndex), 2).Value), employees, revenue, assets, status)
        If status <> "" Then
            Exit Function
        End If
        If Not TryParseThreshold(standardRange.Cells.Item(CLng(rowIndex), sizeColumn).Value, lower, hasLower, upper, hasUpper) Then
            status = PY_THRESHOLD_ERROR
            Exit Function
        End If
        If TryGetNumber(indicatorValue, numberValue) Then
            If NumberMatchesThreshold(numberValue, lower, hasLower, upper, hasUpper) Then
                AnyIndicatorMatches = True
                Exit Function
            End If
        End If
    Next rowIndex
End Function

Private Function ValueForIndicator( _
    ByVal indicator As String, _
    ByVal employees As Variant, _
    ByVal revenue As Variant, _
    ByVal assets As Variant, _
    ByRef status As String) As Variant

    If InStr(1, indicator, "从业人员", vbTextCompare) > 0 Or InStr(1, indicator, "(X)", vbTextCompare) > 0 Then
        ValueForIndicator = employees
    ElseIf InStr(1, indicator, "营业收入", vbTextCompare) > 0 Or InStr(1, indicator, "(Y)", vbTextCompare) > 0 Then
        ValueForIndicator = revenue
    ElseIf InStr(1, indicator, "资产总额", vbTextCompare) > 0 Or InStr(1, indicator, "(Z)", vbTextCompare) > 0 Then
        ValueForIndicator = assets
    Else
        status = PY_STANDARD_ERROR
        ValueForIndicator = Empty
    End If
End Function

Private Function TryParseThreshold( _
    ByVal thresholdText As Variant, _
    ByRef lower As Double, _
    ByRef hasLower As Boolean, _
    ByRef upper As Double, _
    ByRef hasUpper As Boolean) As Boolean

    Dim text As String
    Dim regex As Object
    Dim matches As Object

    lower = 0
    upper = 0
    hasLower = False
    hasUpper = False
    text = Trim$(CStr(thresholdText))
    text = Replace(text, " ", "")
    If Len(text) = 0 Then
        Exit Function
    End If

    Set regex = CreateObject("VBScript.RegExp")
    regex.IgnoreCase = True

    regex.pattern = "^([0-9]+(\.[0-9]+)?)(≤|≦|<=)"
    Set matches = regex.Execute(text)
    If matches.Count > 0 Then
        lower = CDbl(matches(0).SubMatches(0))
        hasLower = True
    End If

    regex.pattern = "(≥|≧|>=)([0-9]+(\.[0-9]+)?)"
    Set matches = regex.Execute(text)
    If matches.Count > 0 Then
        lower = CDbl(matches(0).SubMatches(1))
        hasLower = True
    End If

    regex.pattern = "(＜|<)([0-9]+(\.[0-9]+)?)"
    Set matches = regex.Execute(text)
    If matches.Count > 0 Then
        upper = CDbl(matches(0).SubMatches(1))
        hasUpper = True
    End If

    If Not hasLower And Not hasUpper Then
        regex.pattern = "(≤|≦|<=)([0-9]+(\.[0-9]+)?)"
        Set matches = regex.Execute(text)
        If matches.Count > 0 Then
            upper = CDbl(matches(0).SubMatches(1))
            hasUpper = True
        End If
    End If

    If Not hasLower And Not hasUpper Then
        regex.pattern = "^[0-9]+(\.[0-9]+)?$"
        If regex.Test(text) Then
            lower = CDbl(text)
            hasLower = True
        End If
    End If

    TryParseThreshold = hasLower Or hasUpper
End Function

Private Function TryGetNumber(ByVal value As Variant, ByRef numberValue As Double) As Boolean
    If IsError(value) Then
        Exit Function
    End If
    If Len(Trim$(CStr(value))) = 0 Then
        Exit Function
    End If
    If Not IsNumeric(value) Then
        Exit Function
    End If
    numberValue = CDbl(value)
    TryGetNumber = True
End Function

Private Function NumberMatchesThreshold( _
    ByVal value As Double, _
    ByVal lower As Double, _
    ByVal hasLower As Boolean, _
    ByVal upper As Double, _
    ByVal hasUpper As Boolean) As Boolean

    If hasLower Then
        If value < lower Then
            Exit Function
        End If
    End If
    If hasUpper Then
        If value >= upper Then
            Exit Function
        End If
    End If
    NumberMatchesThreshold = True
End Function

Private Function SizeLabelForColumn(ByVal sizeColumn As Long) As String
    If sizeColumn = 3 Then
        SizeLabelForColumn = "大型"
    ElseIf sizeColumn = 4 Then
        SizeLabelForColumn = "中型"
    ElseIf sizeColumn = 5 Then
        SizeLabelForColumn = "小型"
    End If
End Function

Private Function NormalizeKey(ByVal value As String, ByVal ignoreCase As Boolean) As String
    If ignoreCase Then
        NormalizeKey = UCase$(value)
    Else
        NormalizeKey = value
    End If
End Function
