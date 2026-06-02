Attribute VB_Name = "modPyModernCompat"
Option Explicit

Private Const PY_INDEX_ERROR As String = "#PY_INDEX!"
Private Const PY_NUMBER_ERROR As String = "#PY_NUMBER!"
Private Const PY_RANGE_SIZE_ERROR As String = "#PY_RANGE_SIZE!"
Private Const PY_REGEX_PATTERN_ERROR As String = "#PY_REGEX_PATTERN!"

Public Function PyTextJoin( _
    ByVal delimiter As String, _
    ByVal ignoreEmpty As Boolean, _
    ByVal values As Object) As String

    Dim cell As Object
    Dim value As String
    Dim result As String

    On Error GoTo InvalidRange
    For Each cell In values.Cells
        value = CStr(cell.Value)
        If Not ignoreEmpty Or Len(value) > 0 Then
            AppendDelimited result, value, delimiter
        End If
    Next cell
    PyTextJoin = result
    Exit Function

InvalidRange:
    PyTextJoin = PY_RANGE_SIZE_ERROR
End Function

Public Function PyTextBefore( _
    ByVal text As Variant, _
    ByVal delimiter As String, _
    Optional ByVal instanceNum As Long = 1, _
    Optional ByVal ifNotFound As String = "") As String

    Dim position As Long

    position = DelimiterPosition(CStr(text), delimiter, instanceNum)
    If position = 0 Then
        PyTextBefore = ifNotFound
    ElseIf position < 0 Then
        PyTextBefore = PY_INDEX_ERROR
    Else
        PyTextBefore = Left$(CStr(text), position - 1)
    End If
End Function

Public Function PyTextAfter( _
    ByVal text As Variant, _
    ByVal delimiter As String, _
    Optional ByVal instanceNum As Long = 1, _
    Optional ByVal ifNotFound As String = "") As String

    Dim position As Long

    position = DelimiterPosition(CStr(text), delimiter, instanceNum)
    If position = 0 Then
        PyTextAfter = ifNotFound
    ElseIf position < 0 Then
        PyTextAfter = PY_INDEX_ERROR
    Else
        PyTextAfter = Mid$(CStr(text), position + Len(delimiter))
    End If
End Function

Public Function PyTextSplitItem( _
    ByVal text As Variant, _
    ByVal delimiter As String, _
    ByVal itemIndex As Long, _
    Optional ByVal ifNotFound As String = "") As String

    Dim items As Variant
    Dim resolvedIndex As Long

    If Len(delimiter) = 0 Or itemIndex = 0 Then
        PyTextSplitItem = PY_INDEX_ERROR
        Exit Function
    End If

    items = Split(CStr(text), delimiter)
    resolvedIndex = ResolveIndex(itemIndex, UBound(items) - LBound(items) + 1)
    If resolvedIndex = 0 Then
        PyTextSplitItem = ifNotFound
    Else
        PyTextSplitItem = CStr(items(LBound(items) + resolvedIndex - 1))
    End If
End Function

Public Function PyXLookup( _
    ByVal value As Variant, _
    ByVal lookupRange As Object, _
    ByVal returnRange As Object, _
    Optional ByVal ifNotFound As String = "", _
    Optional ByVal ignoreCase As Boolean = True) As Variant

    Dim index As Long
    Dim sourceValue As String

    On Error GoTo InvalidRange
    If lookupRange.Cells.Count <> returnRange.Cells.Count Then
        PyXLookup = PY_RANGE_SIZE_ERROR
        Exit Function
    End If

    sourceValue = NormalizeKey(CStr(value), ignoreCase)
    For index = 1 To lookupRange.Cells.Count
        If NormalizeKey(CStr(lookupRange.Cells.Item(index).Value), ignoreCase) = sourceValue Then
            PyXLookup = returnRange.Cells.Item(index).Value
            Exit Function
        End If
    Next index
    PyXLookup = ifNotFound
    Exit Function

InvalidRange:
    PyXLookup = PY_RANGE_SIZE_ERROR
End Function

Public Function PyMaxIfs( _
    ByVal valueRange As Object, _
    ByVal criteriaRange1 As Object, _
    ByVal criteria1 As Variant, _
    Optional ByVal criteriaRange2 As Variant, _
    Optional ByVal criteria2 As Variant) As Variant

    PyMaxIfs = AggregateIfs(valueRange, criteriaRange1, criteria1, criteriaRange2, criteria2, Not IsMissing(criteriaRange2), True)
End Function

Public Function PyMinIfs( _
    ByVal valueRange As Object, _
    ByVal criteriaRange1 As Object, _
    ByVal criteria1 As Variant, _
    Optional ByVal criteriaRange2 As Variant, _
    Optional ByVal criteria2 As Variant) As Variant

    PyMinIfs = AggregateIfs(valueRange, criteriaRange1, criteria1, criteriaRange2, criteria2, Not IsMissing(criteriaRange2), False)
End Function

Public Function PyUniqueRangeJoin( _
    ByVal values As Object, _
    Optional ByVal delimiter As String = "、", _
    Optional ByVal exactlyOnce As Boolean = False, _
    Optional ByVal ignoreCase As Boolean = True) As String

    PyUniqueRangeJoin = UniqueRangeResult(values, delimiter, 0, exactlyOnce, ignoreCase)
End Function

Public Function PyUniqueRangeItem( _
    ByVal values As Object, _
    ByVal itemIndex As Long, _
    Optional ByVal exactlyOnce As Boolean = False, _
    Optional ByVal ignoreCase As Boolean = True) As String

    PyUniqueRangeItem = UniqueRangeResult(values, "", itemIndex, exactlyOnce, ignoreCase)
End Function

Public Function PyFilterJoin( _
    ByVal returnRange As Object, _
    ByVal criteriaRange As Object, _
    ByVal criteria As Variant, _
    Optional ByVal delimiter As String = "、", _
    Optional ByVal uniqueOnly As Boolean = False, _
    Optional ByVal ignoreCase As Boolean = True) As String

    PyFilterJoin = FilterResult(returnRange, criteriaRange, criteria, delimiter, 0, uniqueOnly, ignoreCase)
End Function

Public Function PySortJoin( _
    ByVal values As Object, _
    Optional ByVal delimiter As String = "、", _
    Optional ByVal descending As Boolean = False, _
    Optional ByVal uniqueOnly As Boolean = False, _
    Optional ByVal ignoreCase As Boolean = True) As String

    Dim items() As Variant
    Dim itemCount As Long
    Dim cell As Object
    Dim seen As Object
    Dim key As String
    Dim index As Long
    Dim result As String

    On Error GoTo InvalidRange
    Set seen = CreateObject("Scripting.Dictionary")
    For Each cell In values.Cells
        If Len(CStr(cell.Value)) > 0 Then
            key = NormalizeKey(CStr(cell.Value), ignoreCase)
            If Not uniqueOnly Or Not seen.Exists(key) Then
                itemCount = itemCount + 1
                ReDim Preserve items(1 To itemCount)
                items(itemCount) = cell.Value
                If uniqueOnly Then
                    seen.Add key, True
                End If
            End If
        End If
    Next cell

    SortItems items, itemCount, descending, ignoreCase
    For index = 1 To itemCount
        AppendDelimited result, CStr(items(index)), delimiter
    Next index
    PySortJoin = result
    Exit Function

InvalidRange:
    PySortJoin = PY_RANGE_SIZE_ERROR
End Function

Public Function PyNthMatch( _
    ByVal returnRange As Object, _
    ByVal criteriaRange As Object, _
    ByVal criteria As Variant, _
    ByVal itemIndex As Long, _
    Optional ByVal ignoreCase As Boolean = True) As Variant

    PyNthMatch = FilterResult(returnRange, criteriaRange, criteria, "", itemIndex, False, ignoreCase)
End Function

Public Function PyCountUnique(ByVal values As Object, Optional ByVal ignoreCase As Boolean = True) As Variant
    PyCountUnique = CountDistinctValues(values, False, ignoreCase)
End Function

Public Function PyCountExactlyOnce(ByVal values As Object, Optional ByVal ignoreCase As Boolean = True) As Variant
    PyCountExactlyOnce = CountDistinctValues(values, True, ignoreCase)
End Function

Public Function PyRegexTest( _
    ByVal text As Variant, _
    ByVal pattern As String, _
    Optional ByVal ignoreCase As Boolean = True) As Variant

    Dim regex As Object

    On Error GoTo InvalidPattern
    Set regex = CreateObject("VBScript.RegExp")
    regex.IgnoreCase = ignoreCase
    regex.pattern = pattern
    PyRegexTest = regex.Test(CStr(text))
    Exit Function

InvalidPattern:
    PyRegexTest = PY_REGEX_PATTERN_ERROR
End Function

Public Function PyTextContains( _
    ByVal text As Variant, _
    ByVal searchText As Variant, _
    Optional ByVal ignoreCase As Boolean = True) As Boolean

    PyTextContains = InStr(1, NormalizeKey(CStr(text), ignoreCase), NormalizeKey(CStr(searchText), ignoreCase), vbBinaryCompare) > 0
End Function

Public Function PyTextStartsWith( _
    ByVal text As Variant, _
    ByVal prefix As Variant, _
    Optional ByVal ignoreCase As Boolean = True) As Boolean

    Dim sourceText As String
    Dim prefixText As String

    sourceText = NormalizeKey(CStr(text), ignoreCase)
    prefixText = NormalizeKey(CStr(prefix), ignoreCase)
    PyTextStartsWith = Left$(sourceText, Len(prefixText)) = prefixText
End Function

Public Function PyTextEndsWith( _
    ByVal text As Variant, _
    ByVal suffix As Variant, _
    Optional ByVal ignoreCase As Boolean = True) As Boolean

    Dim sourceText As String
    Dim suffixText As String

    sourceText = NormalizeKey(CStr(text), ignoreCase)
    suffixText = NormalizeKey(CStr(suffix), ignoreCase)
    PyTextEndsWith = Right$(sourceText, Len(suffixText)) = suffixText
End Function

Public Function PyTakeJoin( _
    ByVal values As Object, _
    ByVal count As Long, _
    Optional ByVal delimiter As String = "、") As String

    PyTakeJoin = SliceJoin(values, count, delimiter, True)
End Function

Public Function PyDropJoin( _
    ByVal values As Object, _
    ByVal count As Long, _
    Optional ByVal delimiter As String = "、") As String

    PyDropJoin = SliceJoin(values, count, delimiter, False)
End Function

Public Function PyGroupSumJoin( _
    ByVal groupRange As Object, _
    ByVal valueRange As Object, _
    Optional ByVal itemDelimiter As String = "、", _
    Optional ByVal pairDelimiter As String = "=") As String

    Dim groups As Object
    Dim labels As Object
    Dim order As Collection
    Dim index As Long
    Dim groupKey As String
    Dim groupLabel As String
    Dim numberValue As Double
    Dim result As String
    Dim item As Variant

    On Error GoTo InvalidRange
    If groupRange.Cells.Count <> valueRange.Cells.Count Then
        PyGroupSumJoin = PY_RANGE_SIZE_ERROR
        Exit Function
    End If

    Set groups = CreateObject("Scripting.Dictionary")
    Set labels = CreateObject("Scripting.Dictionary")
    Set order = New Collection
    For index = 1 To groupRange.Cells.Count
        groupLabel = Trim$(CStr(groupRange.Cells.Item(index).Value))
        If Len(groupLabel) > 0 Then
            If Not TryGetNumber(valueRange.Cells.Item(index).Value, numberValue) Then
                PyGroupSumJoin = PY_NUMBER_ERROR
                Exit Function
            End If
            groupKey = UCase$(groupLabel)
            If groups.Exists(groupKey) Then
                groups(groupKey) = groups(groupKey) + numberValue
            Else
                groups.Add groupKey, numberValue
                labels.Add groupKey, groupLabel
                order.Add groupKey
            End If
        End If
    Next index

    For Each item In order
        AppendDelimited result, CStr(labels(item)) & pairDelimiter & CStr(groups(item)), itemDelimiter
    Next item
    PyGroupSumJoin = result
    Exit Function

InvalidRange:
    PyGroupSumJoin = PY_RANGE_SIZE_ERROR
End Function

Public Function PyGroupCountJoin( _
    ByVal groupRange As Object, _
    Optional ByVal itemDelimiter As String = "、", _
    Optional ByVal pairDelimiter As String = "=") As String

    Dim groups As Object
    Dim labels As Object
    Dim order As Collection
    Dim cell As Object
    Dim groupKey As String
    Dim groupLabel As String
    Dim result As String
    Dim item As Variant

    On Error GoTo InvalidRange
    Set groups = CreateObject("Scripting.Dictionary")
    Set labels = CreateObject("Scripting.Dictionary")
    Set order = New Collection
    For Each cell In groupRange.Cells
        groupLabel = Trim$(CStr(cell.Value))
        If Len(groupLabel) > 0 Then
            groupKey = UCase$(groupLabel)
            If groups.Exists(groupKey) Then
                groups(groupKey) = groups(groupKey) + 1
            Else
                groups.Add groupKey, 1
                labels.Add groupKey, groupLabel
                order.Add groupKey
            End If
        End If
    Next cell

    For Each item In order
        AppendDelimited result, CStr(labels(item)) & pairDelimiter & CStr(groups(item)), itemDelimiter
    Next item
    PyGroupCountJoin = result
    Exit Function

InvalidRange:
    PyGroupCountJoin = PY_RANGE_SIZE_ERROR
End Function

Private Function SliceJoin( _
    ByVal values As Object, _
    ByVal count As Long, _
    ByVal delimiter As String, _
    ByVal takeItems As Boolean) As String

    Dim items() As String
    Dim itemCount As Long
    Dim cell As Object
    Dim startIndex As Long
    Dim endIndex As Long
    Dim index As Long
    Dim result As String

    On Error GoTo InvalidRange
    For Each cell In values.Cells
        If Len(CStr(cell.Value)) > 0 Then
            itemCount = itemCount + 1
            ReDim Preserve items(1 To itemCount)
            items(itemCount) = CStr(cell.Value)
        End If
    Next cell

    If takeItems Then
        If count >= 0 Then
            startIndex = 1
            endIndex = MinLong(count, itemCount)
        Else
            startIndex = MaxLong(itemCount + count + 1, 1)
            endIndex = itemCount
        End If
    Else
        If count >= 0 Then
            startIndex = MinLong(count + 1, itemCount + 1)
            endIndex = itemCount
        Else
            startIndex = 1
            endIndex = MaxLong(itemCount + count, 0)
        End If
    End If

    For index = startIndex To endIndex
        AppendDelimited result, items(index), delimiter
    Next index
    SliceJoin = result
    Exit Function

InvalidRange:
    SliceJoin = PY_RANGE_SIZE_ERROR
End Function

Private Function MinLong(ByVal leftValue As Long, ByVal rightValue As Long) As Long
    If leftValue < rightValue Then
        MinLong = leftValue
    Else
        MinLong = rightValue
    End If
End Function

Private Function MaxLong(ByVal leftValue As Long, ByVal rightValue As Long) As Long
    If leftValue > rightValue Then
        MaxLong = leftValue
    Else
        MaxLong = rightValue
    End If
End Function

Private Function AggregateIfs( _
    ByVal valueRange As Object, _
    ByVal criteriaRange1 As Object, _
    ByVal criteria1 As Variant, _
    ByVal criteriaRange2 As Variant, _
    ByVal criteria2 As Variant, _
    ByVal hasSecondCriteria As Boolean, _
    ByVal findMaximum As Boolean) As Variant

    Dim index As Long
    Dim numberValue As Double
    Dim result As Double
    Dim found As Boolean

    On Error GoTo InvalidRange
    If valueRange.Cells.Count <> criteriaRange1.Cells.Count Then
        AggregateIfs = PY_RANGE_SIZE_ERROR
        Exit Function
    End If

    If hasSecondCriteria Then
        If Not IsObject(criteriaRange2) Then
            AggregateIfs = PY_RANGE_SIZE_ERROR
            Exit Function
        End If
        If valueRange.Cells.Count <> criteriaRange2.Cells.Count Then
            AggregateIfs = PY_RANGE_SIZE_ERROR
            Exit Function
        End If
    End If

    For index = 1 To valueRange.Cells.Count
        If CriteriaMatches(criteriaRange1.Cells.Item(index).Value, criteria1, True) Then
            If Not hasSecondCriteria Then
                If TryGetNumber(valueRange.Cells.Item(index).Value, numberValue) Then
                    If Not found Then
                        result = numberValue
                        found = True
                    ElseIf findMaximum And numberValue > result Then
                        result = numberValue
                    ElseIf Not findMaximum And numberValue < result Then
                        result = numberValue
                    End If
                End If
            ElseIf CriteriaMatches(criteriaRange2.Cells.Item(index).Value, criteria2, True) Then
                If TryGetNumber(valueRange.Cells.Item(index).Value, numberValue) Then
                    If Not found Then
                        result = numberValue
                        found = True
                    ElseIf findMaximum And numberValue > result Then
                        result = numberValue
                    ElseIf Not findMaximum And numberValue < result Then
                        result = numberValue
                    End If
                End If
            End If
        End If
    Next index

    If found Then
        AggregateIfs = result
    Else
        AggregateIfs = 0
    End If
    Exit Function

InvalidRange:
    AggregateIfs = PY_RANGE_SIZE_ERROR
End Function

Private Function UniqueRangeResult( _
    ByVal values As Object, _
    ByVal delimiter As String, _
    ByVal itemIndex As Long, _
    ByVal exactlyOnce As Boolean, _
    ByVal ignoreCase As Boolean) As String

    Dim counts As Object
    Dim firstValues As Object
    Dim order As Collection
    Dim cell As Object
    Dim key As String
    Dim value As String
    Dim result As String
    Dim matchedCount As Long
    Dim item As Variant

    On Error GoTo InvalidRange
    Set counts = CreateObject("Scripting.Dictionary")
    Set firstValues = CreateObject("Scripting.Dictionary")
    Set order = New Collection

    For Each cell In values.Cells
        value = CStr(cell.Value)
        If Len(value) > 0 Then
            key = NormalizeKey(value, ignoreCase)
            If counts.Exists(key) Then
                counts(key) = counts(key) + 1
            Else
                counts.Add key, 1
                firstValues.Add key, value
                order.Add key
            End If
        End If
    Next cell

    For Each item In order
        key = CStr(item)
        If Not exactlyOnce Or counts(key) = 1 Then
            matchedCount = matchedCount + 1
            If itemIndex > 0 Then
                If matchedCount = itemIndex Then
                    UniqueRangeResult = CStr(firstValues(key))
                    Exit Function
                End If
            Else
                AppendDelimited result, CStr(firstValues(key)), delimiter
            End If
        End If
    Next item

    If itemIndex > 0 Then
        UniqueRangeResult = PY_INDEX_ERROR
    Else
        UniqueRangeResult = result
    End If
    Exit Function

InvalidRange:
    UniqueRangeResult = PY_RANGE_SIZE_ERROR
End Function

Private Function FilterResult( _
    ByVal returnRange As Object, _
    ByVal criteriaRange As Object, _
    ByVal criteria As Variant, _
    ByVal delimiter As String, _
    ByVal itemIndex As Long, _
    ByVal uniqueOnly As Boolean, _
    ByVal ignoreCase As Boolean) As Variant

    Dim index As Long
    Dim result As String
    Dim matchedCount As Long
    Dim value As String
    Dim key As String
    Dim seen As Object

    On Error GoTo InvalidRange
    If returnRange.Cells.Count <> criteriaRange.Cells.Count Then
        FilterResult = PY_RANGE_SIZE_ERROR
        Exit Function
    End If

    Set seen = CreateObject("Scripting.Dictionary")
    For index = 1 To returnRange.Cells.Count
        If CriteriaMatches(criteriaRange.Cells.Item(index).Value, criteria, ignoreCase) Then
            value = CStr(returnRange.Cells.Item(index).Value)
            key = NormalizeKey(value, ignoreCase)
            If Not uniqueOnly Or Not seen.Exists(key) Then
                matchedCount = matchedCount + 1
                If itemIndex > 0 Then
                    If matchedCount = itemIndex Then
                        FilterResult = returnRange.Cells.Item(index).Value
                        Exit Function
                    End If
                Else
                    AppendDelimited result, value, delimiter
                End If
                If uniqueOnly Then
                    seen.Add key, True
                End If
            End If
        End If
    Next index

    If itemIndex > 0 Then
        FilterResult = PY_INDEX_ERROR
    Else
        FilterResult = result
    End If
    Exit Function

InvalidRange:
    FilterResult = PY_RANGE_SIZE_ERROR
End Function

Private Function CountDistinctValues( _
    ByVal values As Object, _
    ByVal exactlyOnce As Boolean, _
    ByVal ignoreCase As Boolean) As Variant

    Dim counts As Object
    Dim cell As Object
    Dim key As String
    Dim value As String
    Dim item As Variant
    Dim result As Long

    On Error GoTo InvalidRange
    Set counts = CreateObject("Scripting.Dictionary")
    For Each cell In values.Cells
        value = CStr(cell.Value)
        If Len(value) > 0 Then
            key = NormalizeKey(value, ignoreCase)
            If counts.Exists(key) Then
                counts(key) = counts(key) + 1
            Else
                counts.Add key, 1
            End If
        End If
    Next cell

    For Each item In counts.Keys
        If Not exactlyOnce Or counts(item) = 1 Then
            result = result + 1
        End If
    Next item
    CountDistinctValues = result
    Exit Function

InvalidRange:
    CountDistinctValues = PY_RANGE_SIZE_ERROR
End Function

Private Function CriteriaMatches( _
    ByVal value As Variant, _
    ByVal criteria As Variant, _
    ByVal ignoreCase As Boolean) As Boolean

    Dim criteriaText As String
    Dim operatorText As String
    Dim operandText As String
    Dim numberValue As Double
    Dim operandValue As Double
    Dim regex As Object

    criteriaText = CStr(criteria)
    operatorText = CriteriaOperator(criteriaText)
    If Len(operatorText) > 0 Then
        operandText = Mid$(criteriaText, Len(operatorText) + 1)
        If TryGetNumber(value, numberValue) And IsNumeric(operandText) Then
            operandValue = CDbl(operandText)
            CriteriaMatches = CompareNumbers(numberValue, operandValue, operatorText)
        ElseIf operatorText = "<>" Then
            CriteriaMatches = NormalizeKey(CStr(value), ignoreCase) <> NormalizeKey(operandText, ignoreCase)
        ElseIf operatorText = "=" Then
            CriteriaMatches = NormalizeKey(CStr(value), ignoreCase) = NormalizeKey(operandText, ignoreCase)
        End If
        Exit Function
    End If

    If InStr(1, criteriaText, "*", vbBinaryCompare) > 0 Or InStr(1, criteriaText, "?", vbBinaryCompare) > 0 Then
        Set regex = CreateObject("VBScript.RegExp")
        regex.IgnoreCase = ignoreCase
        regex.pattern = "^" & WildcardPattern(criteriaText) & "$"
        CriteriaMatches = regex.Test(CStr(value))
    Else
        CriteriaMatches = NormalizeKey(CStr(value), ignoreCase) = NormalizeKey(criteriaText, ignoreCase)
    End If
End Function

Private Function CriteriaOperator(ByVal criteria As String) As String
    If Left$(criteria, 2) = ">=" Or Left$(criteria, 2) = "<=" Or Left$(criteria, 2) = "<>" Then
        CriteriaOperator = Left$(criteria, 2)
    ElseIf Left$(criteria, 1) = ">" Or Left$(criteria, 1) = "<" Or Left$(criteria, 1) = "=" Then
        CriteriaOperator = Left$(criteria, 1)
    End If
End Function

Private Function CompareNumbers(ByVal value As Double, ByVal operand As Double, ByVal operatorText As String) As Boolean
    If operatorText = ">=" Then
        CompareNumbers = value >= operand
    ElseIf operatorText = "<=" Then
        CompareNumbers = value <= operand
    ElseIf operatorText = "<>" Then
        CompareNumbers = value <> operand
    ElseIf operatorText = ">" Then
        CompareNumbers = value > operand
    ElseIf operatorText = "<" Then
        CompareNumbers = value < operand
    ElseIf operatorText = "=" Then
        CompareNumbers = value = operand
    End If
End Function

Private Function WildcardPattern(ByVal criteria As String) As String
    Dim result As String
    Dim index As Long
    Dim character As String

    For index = 1 To Len(criteria)
        character = Mid$(criteria, index, 1)
        If character = "*" Then
            result = result & ".*"
        ElseIf character = "?" Then
            result = result & "."
        ElseIf InStr(1, "\.^$+()[]{}", character, vbBinaryCompare) > 0 Then
            result = result & "\" & character
        Else
            result = result & character
        End If
    Next index
    WildcardPattern = result
End Function

Private Function DelimiterPosition(ByVal text As String, ByVal delimiter As String, ByVal instanceNum As Long) As Long
    Dim position As Long
    Dim startAt As Long
    Dim count As Long

    If Len(delimiter) = 0 Or instanceNum = 0 Then
        DelimiterPosition = -1
        Exit Function
    End If

    If instanceNum > 0 Then
        startAt = 1
        For count = 1 To instanceNum
            position = InStr(startAt, text, delimiter, vbBinaryCompare)
            If position = 0 Then
                Exit Function
            End If
            startAt = position + Len(delimiter)
        Next count
    Else
        startAt = Len(text)
        For count = -1 To instanceNum Step -1
            position = InStrRev(text, delimiter, startAt, vbBinaryCompare)
            If position = 0 Then
                Exit Function
            End If
            startAt = position - 1
        Next count
    End If
    DelimiterPosition = position
End Function

Private Function ResolveIndex(ByVal itemIndex As Long, ByVal itemCount As Long) As Long
    If itemIndex > 0 Then
        If itemIndex <= itemCount Then
            ResolveIndex = itemIndex
        End If
    ElseIf itemIndex < 0 Then
        If itemCount + itemIndex + 1 >= 1 Then
            ResolveIndex = itemCount + itemIndex + 1
        End If
    End If
End Function

Private Sub SortItems(ByRef items() As Variant, ByVal itemCount As Long, ByVal descending As Boolean, ByVal ignoreCase As Boolean)
    Dim leftIndex As Long
    Dim rightIndex As Long
    Dim temp As Variant

    For leftIndex = 1 To itemCount - 1
        For rightIndex = leftIndex + 1 To itemCount
            If ShouldSwap(items(leftIndex), items(rightIndex), descending, ignoreCase) Then
                temp = items(leftIndex)
                items(leftIndex) = items(rightIndex)
                items(rightIndex) = temp
            End If
        Next rightIndex
    Next leftIndex
End Sub

Private Function ShouldSwap( _
    ByVal leftValue As Variant, _
    ByVal rightValue As Variant, _
    ByVal descending As Boolean, _
    ByVal ignoreCase As Boolean) As Boolean

    Dim comparison As Long

    If IsNumeric(leftValue) And IsNumeric(rightValue) Then
        If CDbl(leftValue) < CDbl(rightValue) Then
            comparison = -1
        ElseIf CDbl(leftValue) > CDbl(rightValue) Then
            comparison = 1
        End If
    Else
        comparison = StrComp(NormalizeKey(CStr(leftValue), ignoreCase), NormalizeKey(CStr(rightValue), ignoreCase), vbBinaryCompare)
    End If

    If descending Then
        ShouldSwap = comparison < 0
    Else
        ShouldSwap = comparison > 0
    End If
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
