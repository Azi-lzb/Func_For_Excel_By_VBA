Option Explicit

Private Const HELP_MENU_CAPTION As String = "PyExcelUdf Help"
Private Const MENU_BAR_NAME As String = "Worksheet menu bar"

Private Sub Workbook_Open()
    CreateHelpMenu
End Sub

Private Sub Workbook_AddinInstall()
    CreateHelpMenu
End Sub

Private Sub Workbook_BeforeClose(Cancel As Boolean)
    RemoveHelpMenu
End Sub

Private Sub Workbook_AddinUninstall()
    RemoveHelpMenu
End Sub

Private Sub CreateHelpMenu()
    Dim menuBar As Object
    Dim helpMenu As Object
    Dim categoryMenu As Object

    RemoveHelpMenu
    Application.CommandBars("Worksheet menu bar").Reset
    Set menuBar = Application.CommandBars(MENU_BAR_NAME)
    Set helpMenu = menuBar.Controls.Add(Type:=10, Temporary:=True)
    helpMenu.Caption = HELP_MENU_CAPTION

    Set categoryMenu = AddCategory(helpMenu, "Regex")
    AddHelpItem categoryMenu, "PyRegexExtract", "ShowRegexExtractHelp"
    AddHelpItem categoryMenu, "PyRegexExtractAll", "ShowRegexExtractAllHelp"
    AddHelpItem categoryMenu, "PyRegexReplace", "ShowRegexReplaceHelp"

    Set categoryMenu = AddCategory(helpMenu, "Text")
    AddHelpItem categoryMenu, "PyUniqueJoin", "ShowUniqueJoinHelp"
    AddHelpItem categoryMenu, "PyContainsAny", "ShowContainsAnyHelp"
    AddHelpItem categoryMenu, "PyContainsAll", "ShowContainsAllHelp"
    AddHelpItem categoryMenu, "PyDistinctCount", "ShowDistinctCountHelp"

    Set categoryMenu = AddCategory(helpMenu, "Set")
    AddHelpItem categoryMenu, "PySetIntersection", "ShowSetIntersectionHelp"
    AddHelpItem categoryMenu, "PySetDifference", "ShowSetDifferenceHelp"

    Set categoryMenu = AddCategory(helpMenu, "Lookup")
    AddHelpItem categoryMenu, "PyLookupJoin", "ShowLookupJoinHelp"

    Set categoryMenu = AddCategory(helpMenu, "Utility")
    AddHelpItem categoryMenu, "PyNormalizeList", "ShowNormalizeListHelp"
    AddHelpItem categoryMenu, "PyExtractCodes", "ShowExtractCodesHelp"
    AddHelpItem categoryMenu, "PyMatchTerms", "ShowMatchTermsHelp"
    AddHelpItem categoryMenu, "PyGroupMatchCount", "ShowGroupMatchCountHelp"
    AddHelpItem categoryMenu, "PyJoinRange", "ShowJoinRangeHelp"
    AddHelpItem categoryMenu, "PyConvertAmountUnit", "ShowConvertAmountUnitHelp"

    Set categoryMenu = AddCategory(helpMenu, "Enterprise")
    AddHelpItem categoryMenu, "PyPrefixLookup", "ShowPrefixLookupHelp"
    AddHelpItem categoryMenu, "PyThresholdMatch", "ShowThresholdMatchHelp"
    AddHelpItem categoryMenu, "PyThresholdLower", "ShowThresholdLowerHelp"
    AddHelpItem categoryMenu, "PyThresholdUpper", "ShowThresholdUpperHelp"
    AddHelpItem categoryMenu, "PyNormalizeByMap", "ShowNormalizeByMapHelp"
    AddHelpItem categoryMenu, "PyClassifyEnterprise", "ShowClassifyEnterpriseHelp"

    Set categoryMenu = AddCategory(helpMenu, "Modern")
    AddHelpItem categoryMenu, "PyTextJoin", "ShowTextJoinHelp"
    AddHelpItem categoryMenu, "PyTextBefore", "ShowTextBeforeHelp"
    AddHelpItem categoryMenu, "PyTextAfter", "ShowTextAfterHelp"
    AddHelpItem categoryMenu, "PyTextSplitItem", "ShowTextSplitItemHelp"
    AddHelpItem categoryMenu, "PyXLookup", "ShowXLookupHelp"
    AddHelpItem categoryMenu, "PyMaxIfs", "ShowMaxIfsHelp"
    AddHelpItem categoryMenu, "PyMinIfs", "ShowMinIfsHelp"
    AddHelpItem categoryMenu, "PyUniqueRangeJoin", "ShowUniqueRangeJoinHelp"
    AddHelpItem categoryMenu, "PyUniqueRangeItem", "ShowUniqueRangeItemHelp"
    AddHelpItem categoryMenu, "PyFilterJoin", "ShowFilterJoinHelp"
    AddHelpItem categoryMenu, "PySortJoin", "ShowSortJoinHelp"
    AddHelpItem categoryMenu, "PyNthMatch", "ShowNthMatchHelp"
    AddHelpItem categoryMenu, "PyCountUnique", "ShowCountUniqueHelp"
    AddHelpItem categoryMenu, "PyCountExactlyOnce", "ShowCountExactlyOnceHelp"
    AddHelpItem categoryMenu, "PyRegexTest", "ShowRegexTestHelp"
    AddHelpItem categoryMenu, "PyTextContains", "ShowTextContainsHelp"
    AddHelpItem categoryMenu, "PyTextStartsWith", "ShowTextStartsWithHelp"
    AddHelpItem categoryMenu, "PyTextEndsWith", "ShowTextEndsWithHelp"
    AddHelpItem categoryMenu, "PyTakeJoin", "ShowTakeJoinHelp"
    AddHelpItem categoryMenu, "PyDropJoin", "ShowDropJoinHelp"
    AddHelpItem categoryMenu, "PyGroupSumJoin", "ShowGroupSumJoinHelp"
    AddHelpItem categoryMenu, "PyGroupCountJoin", "ShowGroupCountJoinHelp"

    AddHelpItem helpMenu, "About", "ShowAboutHelp"
End Sub

Private Sub RemoveHelpMenu()
    Dim menuBar As Object
    Dim control As Object

    On Error Resume Next
    Set menuBar = Application.CommandBars(MENU_BAR_NAME)
    For Each control In menuBar.Controls
        If control.Caption = HELP_MENU_CAPTION Then
            control.Delete
            Exit For
        End If
    Next control
    Application.CommandBars("Worksheet menu bar").Reset
    On Error GoTo 0
End Sub

Private Function AddCategory(ByVal parentMenu As Object, ByVal caption As String) As Object
    Set AddCategory = parentMenu.Controls.Add(Type:=10, Temporary:=True)
    AddCategory.Caption = caption
End Function

Private Sub AddHelpItem(ByVal parentMenu As Object, ByVal caption As String, ByVal macroName As String)
    Dim button As Object

    Set button = parentMenu.Controls.Add(Type:=1, Temporary:=True)
    button.Caption = caption
    button.OnAction = "'" & ThisWorkbook.Name & "'!modPyHelp." & macroName
End Sub

Public Sub ShowRegexExtractHelp()
    ShowHelp "PyRegexExtract", _
        "用途：提取第一个正则匹配结果或指定分组。" & vbCrLf & _
        "语法：PyRegexExtract(text, pattern, [groupIndex], [ignoreCase])" & vbCrLf & _
        "参数：groupIndex=0 返回完整匹配，groupIndex=1 返回第一个括号分组。" & vbCrLf & _
        "参数：ignoreCase=TRUE 忽略英文字母大小写，FALSE 区分大小写。" & vbCrLf & _
        "示例：=PyRegexExtract(O3,""([A-Z][0-9]{4})"",1)"
End Sub

Public Sub ShowRegexExtractAllHelp()
    ShowHelp "PyRegexExtractAll", _
        "用途：提取全部正则匹配结果，并按需去重后拼接。" & vbCrLf & _
        "语法：PyRegexExtractAll(text, pattern, [delimiter], [groupIndex], [uniqueOnly], [ignoreCase])" & vbCrLf & _
        "参数：uniqueOnly=TRUE 去重，FALSE 保留重复项。" & vbCrLf & _
        "参数：ignoreCase=TRUE 忽略英文字母大小写，FALSE 区分大小写。" & vbCrLf & _
        "示例：=PyRegexExtractAll(Q3,""[A-Z]{2,4}[0-9]{2,6}"")"
End Sub

Public Sub ShowRegexReplaceHelp()
    ShowHelp "PyRegexReplace", _
        "用途：使用正则表达式替换文本。" & vbCrLf & _
        "语法：PyRegexReplace(text, pattern, replacement, [replaceAll], [ignoreCase])" & vbCrLf & _
        "参数：replaceAll=TRUE 替换全部命中项，FALSE 只替换第一个。" & vbCrLf & _
        "参数：ignoreCase=TRUE 忽略英文字母大小写，FALSE 区分大小写。" & vbCrLf & _
        "示例：=PyRegexReplace(A3,""\s+"","" "")"
End Sub

Public Sub ShowUniqueJoinHelp()
    ShowHelp "PyUniqueJoin", _
        "用途：按分隔符拆分文本，删除重复项并重新拼接。" & vbCrLf & _
        "语法：PyUniqueJoin(text, [inputDelimiter], [outputDelimiter], [ignoreCase])" & vbCrLf & _
        "示例：=PyUniqueJoin(A3)"
End Sub

Public Sub ShowContainsAnyHelp()
    ShowHelp "PyContainsAny", _
        "用途：判断文本是否命中任意一个关键词。" & vbCrLf & _
        "语法：PyContainsAny(text, terms, [delimiter], [ignoreCase])" & vbCrLf & _
        "示例：=PyContainsAny(N3,""养老、护理、康复"")"
End Sub

Public Sub ShowContainsAllHelp()
    ShowHelp "PyContainsAll", _
        "用途：判断文本是否同时命中全部关键词。" & vbCrLf & _
        "语法：PyContainsAll(text, terms, [delimiter], [ignoreCase])" & vbCrLf & _
        "示例：=PyContainsAll(N3,""养老、护理"")"
End Sub

Public Sub ShowDistinctCountHelp()
    ShowHelp "PyDistinctCount", _
        "用途：统计分隔文本去重后的项目数量。" & vbCrLf & _
        "语法：PyDistinctCount(text, [delimiter], [ignoreCase])" & vbCrLf & _
        "示例：=PyDistinctCount(A3)"
End Sub

Public Sub ShowSetIntersectionHelp()
    ShowHelp "PySetIntersection", _
        "用途：返回两组分隔文本的交集。" & vbCrLf & _
        "语法：PySetIntersection(leftText, rightText, [delimiter], [outputDelimiter], [ignoreCase])" & vbCrLf & _
        "示例：=PySetIntersection(A3,B3)"
End Sub

Public Sub ShowSetDifferenceHelp()
    ShowHelp "PySetDifference", _
        "用途：返回左侧存在、右侧不存在的项目。交换参数即可分别判断多报和漏报。" & vbCrLf & _
        "语法：PySetDifference(leftText, rightText, [delimiter], [outputDelimiter], [ignoreCase])" & vbCrLf & _
        "示例：=PySetDifference(报送代码3,参照代码3)"
End Sub

Public Sub ShowLookupJoinHelp()
    ShowHelp "PyLookupJoin", _
        "用途：执行一对多查找，并将结果去重拼接。" & vbCrLf & _
        "语法：PyLookupJoin(lookupValue, lookupRange, returnRange, [outputDelimiter], [uniqueOnly], [ignoreCase])" & vbCrLf & _
        "示例：=PyLookupJoin(B3,参照表!$A$2:$A$9000,参照表!$B$2:$B$9000)"
End Sub

Public Sub ShowNormalizeListHelp()
    ShowHelp "PyNormalizeList", _
        "用途：统一常见列表分隔符，清理空项并按需去重。" & vbCrLf & _
        "语法：PyNormalizeList(text, [inputSeparators], [outputDelimiter], [uniqueOnly], [ignoreCase])" & vbCrLf & _
        "示例：=PyNormalizeList(A3)"
End Sub

Public Sub ShowExtractCodesHelp()
    ShowHelp "PyExtractCodes", _
        "用途：提取产业代码并去重，输出统一为大写。" & vbCrLf & _
        "语法：PyExtractCodes(text, [pattern], [delimiter], [uniqueOnly])" & vbCrLf & _
        "示例：=PyExtractCodes(Q3)"
End Sub

Public Sub ShowMatchTermsHelp()
    ShowHelp "PyMatchTerms", _
        "用途：返回文本中实际命中的关键词。" & vbCrLf & _
        "语法：PyMatchTerms(text, terms, [delimiter], [outputDelimiter], [ignoreCase])" & vbCrLf & _
        "示例：=PyMatchTerms(N3,""养老、护理、康复"")"
End Sub

Public Sub ShowGroupMatchCountHelp()
    ShowHelp "PyGroupMatchCount", _
        "用途：统计命中的关键词组数量。组间默认使用竖线，组内默认使用顿号。" & vbCrLf & _
        "语法：PyGroupMatchCount(text, groups, [groupDelimiter], [termDelimiter], [ignoreCase])" & vbCrLf & _
        "示例：=PyGroupMatchCount(N3,""养老、护理|康复、医疗|智慧、平台"")"
End Sub

Public Sub ShowJoinRangeHelp()
    ShowHelp "PyJoinRange", _
        "用途：拼接区域内的非空单元格，并按需去重。" & vbCrLf & _
        "语法：PyJoinRange(values, [outputDelimiter], [uniqueOnly], [ignoreCase])" & vbCrLf & _
        "示例：=PyJoinRange(R3:AA3)"
End Sub

Public Sub ShowConvertAmountUnitHelp()
    ShowHelp "PyConvertAmountUnit", _
        "用途：在元、万元和亿元之间转换金额单位。" & vbCrLf & _
        "语法：PyConvertAmountUnit(value, sourceUnit, targetUnit)" & vbCrLf & _
        "示例：=PyConvertAmountUnit(H3,""元"",""万元"")"
End Sub

Public Sub ShowPrefixLookupHelp()
    ShowHelp "PyPrefixLookup", _
        "用途：按最长前缀查找映射结果，适合行业代码分级映射。" & vbCrLf & _
        "语法：PyPrefixLookup(value, prefixRange, returnRange, [defaultValue], [ignoreCase])" & vbCrLf & _
        "示例：=PyPrefixLookup(A3,行业映射表!$A$2:$A$50,行业映射表!$B$2:$B$50,""其他未列明行业"")"
End Sub

Public Sub ShowThresholdMatchHelp()
    ShowHelp "PyThresholdMatch", _
        "用途：判断数值是否满足阈值文本。" & vbCrLf & _
        "语法：PyThresholdMatch(value, thresholdText)" & vbCrLf & _
        "示例：=PyThresholdMatch(H3,""500≤Y＜20000"")"
End Sub

Public Sub ShowThresholdLowerHelp()
    ShowHelp "PyThresholdLower", _
        "用途：提取阈值文本中的下限。" & vbCrLf & _
        "语法：PyThresholdLower(thresholdText)" & vbCrLf & _
        "示例：=PyThresholdLower(""500≤Y＜20000"")"
End Sub

Public Sub ShowThresholdUpperHelp()
    ShowHelp "PyThresholdUpper", _
        "用途：提取阈值文本中的上限。" & vbCrLf & _
        "语法：PyThresholdUpper(thresholdText)" & vbCrLf & _
        "示例：=PyThresholdUpper(""500≤Y＜20000"")"
End Sub

Public Sub ShowNormalizeByMapHelp()
    ShowHelp "PyNormalizeByMap", _
        "用途：使用工作表映射区域归一化标签。" & vbCrLf & _
        "语法：PyNormalizeByMap(value, lookupRange, returnRange, [defaultValue], [ignoreCase])" & vbCrLf & _
        "示例：=PyNormalizeByMap(B3,配置!$A$2:$A$12,配置!$B$2:$B$12)"
End Sub

Public Sub ShowClassifyEnterpriseHelp()
    ShowHelp "PyClassifyEnterprise", _
        "用途：根据行业类别、指标值和六列标准区域判定企业规模。" & vbCrLf & _
        "语法：PyClassifyEnterprise(category, employees, revenue, assets, standardRange)" & vbCrLf & _
        "示例：=PyClassifyEnterprise(B3,C3,D3,E3,划型标准表!$A$1:$F$40)"
End Sub

Public Sub ShowTextJoinHelp()
    ShowHelp "PyTextJoin", "用途：按分隔符合并区域内容，可忽略空项。" & vbCrLf & "示例：=PyTextJoin(""、"",TRUE,A2:A20)"
End Sub

Public Sub ShowTextBeforeHelp()
    ShowHelp "PyTextBefore", "用途：提取指定分隔符之前的文本。" & vbCrLf & "示例：=PyTextBefore(A2,""-"",1)"
End Sub

Public Sub ShowTextAfterHelp()
    ShowHelp "PyTextAfter", "用途：提取指定分隔符之后的文本。" & vbCrLf & "示例：=PyTextAfter(A2,""-"",-1)"
End Sub

Public Sub ShowTextSplitItemHelp()
    ShowHelp "PyTextSplitItem", "用途：返回拆分文本中的第 N 项。" & vbCrLf & "示例：=PyTextSplitItem(A2,""、"",3)"
End Sub

Public Sub ShowXLookupHelp()
    ShowHelp "PyXLookup", "用途：精确查找，可向左返回并指定未找到结果。" & vbCrLf & "示例：=PyXLookup(A2,D2:D100,B2:B100,""未找到"")"
End Sub

Public Sub ShowMaxIfsHelp()
    ShowHelp "PyMaxIfs", "用途：返回满足条件的最大值，支持第二组可选条件。" & vbCrLf & "示例：=PyMaxIfs(C2:C100,A2:A100,""工业"")"
End Sub

Public Sub ShowMinIfsHelp()
    ShowHelp "PyMinIfs", "用途：返回满足条件的最小值，支持第二组可选条件。" & vbCrLf & "示例：=PyMinIfs(C2:C100,A2:A100,""工业"")"
End Sub

Public Sub ShowUniqueRangeJoinHelp()
    ShowHelp "PyUniqueRangeJoin", "用途：区域去重后拼接，替代旧版 Excel 中无法溢出的 UNIQUE。" & vbCrLf & "示例：=PyUniqueRangeJoin(A2:A100)"
End Sub

Public Sub ShowUniqueRangeItemHelp()
    ShowHelp "PyUniqueRangeItem", "用途：返回区域去重结果中的第 N 项。" & vbCrLf & "示例：=PyUniqueRangeItem(A2:A100,3)"
End Sub

Public Sub ShowFilterJoinHelp()
    ShowHelp "PyFilterJoin", "用途：筛选后拼接结果，支持比较运算符和通配符。" & vbCrLf & "示例：=PyFilterJoin(B2:B100,A2:A100,""C*"",""、"")"
End Sub

Public Sub ShowSortJoinHelp()
    ShowHelp "PySortJoin", "用途：排序区域内容后拼接。" & vbCrLf & "示例：=PySortJoin(A2:A100,""、"",TRUE)"
End Sub

Public Sub ShowNthMatchHelp()
    ShowHelp "PyNthMatch", "用途：返回满足条件的第 N 个结果。" & vbCrLf & "示例：=PyNthMatch(B2:B100,A2:A100,""工业"",2)"
End Sub

Public Sub ShowCountUniqueHelp()
    ShowHelp "PyCountUnique", "用途：统计区域中不同非空值数量。" & vbCrLf & "示例：=PyCountUnique(A2:A100)"
End Sub

Public Sub ShowCountExactlyOnceHelp()
    ShowHelp "PyCountExactlyOnce", "用途：统计区域中仅出现一次的非空值数量。" & vbCrLf & "示例：=PyCountExactlyOnce(A2:A100)"
End Sub

Public Sub ShowRegexTestHelp()
    ShowHelp "PyRegexTest", "用途：判断文本是否命中正则表达式。" & vbCrLf & "示例：=PyRegexTest(A2,""^[A-Z][0-9]{4}"")"
End Sub

Public Sub ShowTextContainsHelp()
    ShowHelp "PyTextContains", "用途：判断文本是否包含指定内容。" & vbCrLf & "示例：=PyTextContains(A2,""护理"")"
End Sub

Public Sub ShowTextStartsWithHelp()
    ShowHelp "PyTextStartsWith", "用途：判断文本是否以指定内容开头。" & vbCrLf & "示例：=PyTextStartsWith(A2,""C39"")"
End Sub

Public Sub ShowTextEndsWithHelp()
    ShowHelp "PyTextEndsWith", "用途：判断文本是否以指定内容结尾。" & vbCrLf & "示例：=PyTextEndsWith(A2,""制造"")"
End Sub

Public Sub ShowTakeJoinHelp()
    ShowHelp "PyTakeJoin", "用途：拼接区域前 N 项或后 N 项。" & vbCrLf & "示例：=PyTakeJoin(A2:A10,3,""、"")"
End Sub

Public Sub ShowDropJoinHelp()
    ShowHelp "PyDropJoin", "用途：删除区域前 N 项或后 N 项后拼接。" & vbCrLf & "示例：=PyDropJoin(A2:A10,-3,""、"")"
End Sub

Public Sub ShowGroupSumJoinHelp()
    ShowHelp "PyGroupSumJoin", "用途：按分组汇总数值并拼接。" & vbCrLf & "示例：=PyGroupSumJoin(A2:A10,B2:B10,""、"",""="")"
End Sub

Public Sub ShowGroupCountJoinHelp()
    ShowHelp "PyGroupCountJoin", "用途：按分组统计数量并拼接。" & vbCrLf & "示例：=PyGroupCountJoin(A2:A10,""、"",""="")"
End Sub

Public Sub ShowAboutHelp()
    ShowHelp "PyExcelUdf", _
        "Excel 2010 兼容的通用函数库。" & vbCrLf & _
        "菜单中的每个函数都可以直接写入普通工作表公式。" & vbCrLf & _
        "默认列表分隔符为顿号。建议查找区域使用限定范围，不要引用整列。"
End Sub

Private Sub ShowHelp(ByVal title As String, ByVal content As String)
    MsgBox content, vbInformation, title
End Sub
