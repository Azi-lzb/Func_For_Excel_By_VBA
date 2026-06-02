$ErrorActionPreference = "Stop"

$root = Split-Path -Parent $PSScriptRoot
$distPath = Join-Path $root "dist"
$addinPath = Join-Path $distPath "PyExcelUdf.xlam"
$guidePath = Join-Path $distPath "PyExcelUdf使用说明.xlsx"
function Excel-Color {
    param(
        [int]$Red,
        [int]$Green,
        [int]$Blue
    )

    return $Red + (256 * $Green) + (65536 * $Blue)
}

function Set-Row {
    param(
        [object]$Sheet,
        [int]$Row,
        [object[]]$Values
    )

    for ($column = 0; $column -lt $Values.Count; $column++) {
        $value = [string]$Values[$column]
        if ($Sheet.Name -eq "函数目录" -and $column -eq 4 -and $value.StartsWith("=")) {
            $value = "'" + $value
        }
        $Sheet.Cells.Item($Row, $column + 1).Value2 = $value
    }
}

function Set-Title {
    param(
        [object]$Sheet,
        [string]$Title,
        [string]$Subtitle,
        [int]$LastColumn
    )

    $Sheet.Range($Sheet.Cells.Item(1, 1), $Sheet.Cells.Item(1, $LastColumn)).Merge()
    $Sheet.Cells.Item(1, 1).Value2 = $Title
    $Sheet.Cells.Item(2, 1).Value2 = $Subtitle
    $Sheet.Range($Sheet.Cells.Item(1, 1), $Sheet.Cells.Item(1, $LastColumn)).Interior.Color = Excel-Color 31 78 121
    $Sheet.Range($Sheet.Cells.Item(1, 1), $Sheet.Cells.Item(1, $LastColumn)).Font.Color = Excel-Color 255 255 255
    $Sheet.Range($Sheet.Cells.Item(1, 1), $Sheet.Cells.Item(1, $LastColumn)).Font.Bold = $true
    $Sheet.Range($Sheet.Cells.Item(1, 1), $Sheet.Cells.Item(1, $LastColumn)).Font.Size = 16
    $Sheet.Range($Sheet.Cells.Item(2, 1), $Sheet.Cells.Item(2, $LastColumn)).Interior.Color = Excel-Color 217 234 247
    $Sheet.Range($Sheet.Cells.Item(2, 1), $Sheet.Cells.Item(2, $LastColumn)).WrapText = $true
}

function Style-Headers {
    param(
        [object]$Sheet,
        [string]$RangeAddress
    )

    $range = $Sheet.Range($RangeAddress)
    $range.Interior.Color = Excel-Color 91 155 213
    $range.Font.Color = Excel-Color 255 255 255
    $range.Font.Bold = $true
    $range.WrapText = $true
}

function Add-Sheet {
    param(
        [object]$Workbook,
        [string]$Name
    )

    $missing = [Type]::Missing
    $sheet = $Workbook.Worksheets.Add($missing, $Workbook.Worksheets.Item($Workbook.Worksheets.Count), $missing, $missing)
    $sheet.Name = $Name
    $sheet.DisplayPageBreaks = $false
    $sheet.Activate()
    $sheet.Application.ActiveWindow.DisplayGridlines = $false
    return $sheet
}

if (-not (Test-Path -LiteralPath $addinPath)) {
    throw "Missing XLAM: $addinPath. Run scripts\Build-Xlam.ps1 first."
}

[void][System.IO.Directory]::CreateDirectory($distPath)
if (Test-Path -LiteralPath $guidePath) {
    Remove-Item -LiteralPath $guidePath -Force
}

$excel = $null
$addin = $null
$workbook = $null

try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $addin = $excel.Workbooks.Open($addinPath)
    $workbook = $excel.Workbooks.Add()

    $catalog = $workbook.Worksheets.Item(1)
    $catalog.Name = "函数目录"
    $catalog.Activate()
    $excel.ActiveWindow.DisplayGridlines = $false
    Set-Title $catalog "PyExcelUdf 函数使用指南" "先安装 PyExcelUdf.xlam。各示例页可直接修改浅黄色输入单元格，结果列会自动重新计算。" 6
    Set-Row $catalog 4 @("分类", "函数", "用途", "参数", "公式示例", "备注")
    Set-Row $catalog 5 @("正则", "PyRegexExtract", "提取首个正则匹配或指定分组", "text, pattern, [groupIndex], [ignoreCase]", '=PyRegexExtract(O3,"([A-Z][0-9]{4})",1)', "分组编号从 1 开始")
    Set-Row $catalog 6 @("正则", "PyRegexExtractAll", "提取全部匹配并按需去重拼接", "text, pattern, [delimiter], [groupIndex], [uniqueOnly], [ignoreCase]", '=PyRegexExtractAll(Q3,"[A-Z]{2,4}[0-9]{2,6}")', "默认分隔符为顿号")
    Set-Row $catalog 7 @("正则", "PyRegexReplace", "使用正则表达式替换文本", "text, pattern, replacement, [replaceAll], [ignoreCase]", '=PyRegexReplace(A3,"\s+"," ")', "默认替换全部命中")
    Set-Row $catalog 8 @("文本", "PyUniqueJoin", "拆分、去重并重新拼接文本", "text, [inputDelimiter], [outputDelimiter], [ignoreCase]", "=PyUniqueJoin(A3)", "保留首次出现顺序")
    Set-Row $catalog 9 @("文本", "PyContainsAny", "判断是否命中任意关键词", "text, terms, [delimiter], [ignoreCase]", '=PyContainsAny(N3,"养老、护理、康复")', "返回 TRUE 或 FALSE")
    Set-Row $catalog 10 @("文本", "PyContainsAll", "判断是否同时命中全部关键词", "text, terms, [delimiter], [ignoreCase]", '=PyContainsAll(N3,"养老、护理")', "返回 TRUE 或 FALSE")
    Set-Row $catalog 11 @("文本", "PyDistinctCount", "统计去重后的项目数量", "text, [delimiter], [ignoreCase]", "=PyDistinctCount(A3)", "忽略空项目")
    Set-Row $catalog 12 @("集合", "PySetIntersection", "返回两组文本的交集", "leftText, rightText, [delimiter], [outputDelimiter], [ignoreCase]", "=PySetIntersection(A3,B3)", "结果自动去重")
    Set-Row $catalog 13 @("集合", "PySetDifference", "返回左侧存在、右侧不存在的项目", "leftText, rightText, [delimiter], [outputDelimiter], [ignoreCase]", "=PySetDifference(A3,B3)", "交换参数可分别判断多报与漏报")
    Set-Row $catalog 14 @("查找", "PyLookupJoin", "一对多查找并拼接结果", "lookupValue, lookupRange, returnRange, [outputDelimiter], [uniqueOnly], [ignoreCase]", "=PyLookupJoin(B3,参照表!`$A`$2:`$A`$9000,参照表!`$B`$2:`$B`$9000)", "不要引用整列")
    Set-Row $catalog 15 @("通用", "PyNormalizeList", "统一常见列表分隔符并按需去重", "text, [inputSeparators], [outputDelimiter], [uniqueOnly], [ignoreCase]", "=PyNormalizeList(A3)", "默认处理逗号、顿号、竖线、分号和换行")
    Set-Row $catalog 16 @("通用", "PyExtractCodes", "提取代码、统一大写并按需去重", "text, [pattern], [delimiter], [uniqueOnly]", "=PyExtractCodes(Q3)", "默认识别 2 至 4 个字母加 2 至 6 个数字")
    Set-Row $catalog 17 @("通用", "PyMatchTerms", "返回文本中实际命中的关键词", "text, terms, [delimiter], [outputDelimiter], [ignoreCase]", '=PyMatchTerms(N3,"养老、护理、康复")', "便于保留核查依据")
    Set-Row $catalog 18 @("通用", "PyGroupMatchCount", "统计命中的关键词组数量", "text, groups, [groupDelimiter], [termDelimiter], [ignoreCase]", '=PyGroupMatchCount(N3,"养老、护理|康复、医疗|智慧、平台")', "组间默认使用竖线，组内默认使用顿号")
    Set-Row $catalog 19 @("通用", "PyJoinRange", "拼接区域内非空单元格并按需去重", "values, [outputDelimiter], [uniqueOnly], [ignoreCase]", "=PyJoinRange(R3:AA3)", "可用于合并辅助列结果")
    Set-Row $catalog 20 @("通用", "PyConvertAmountUnit", "在元、万元和亿元之间换算", "value, sourceUnit, targetUnit", '=PyConvertAmountUnit(H3,"元","万元")', "非法单位返回 #PY_UNIT!")
    Set-Row $catalog 21 @("企业规模", "PyPrefixLookup", "按最长前缀查找映射结果", "value, prefixRange, returnRange, [defaultValue], [ignoreCase]", '=PyPrefixLookup(A3,行业映射表!$A$2:$A$50,行业映射表!$B$2:$B$50,"其他未列明行业")', "适合行业代码分级映射")
    Set-Row $catalog 22 @("企业规模", "PyThresholdMatch", "判断数值是否满足阈值文本", "value, thresholdText", '=PyThresholdMatch(H3,"500≤Y＜20000")', "支持上下限区间")
    Set-Row $catalog 23 @("企业规模", "PyThresholdLower", "提取阈值文本中的下限", "thresholdText", '=PyThresholdLower("500≤Y＜20000")', "没有下限时返回空文本")
    Set-Row $catalog 24 @("企业规模", "PyThresholdUpper", "提取阈值文本中的上限", "thresholdText", '=PyThresholdUpper("500≤Y＜20000")', "没有上限时返回空文本")
    Set-Row $catalog 25 @("企业规模", "PyNormalizeByMap", "使用映射区域归一化标签", "value, lookupRange, returnRange, [defaultValue], [ignoreCase]", "=PyNormalizeByMap(B3,配置!`$A`$2:`$A`$12,配置!`$B`$2:`$B`$12)", "未命中且未指定默认值时保留原值")
    Set-Row $catalog 26 @("企业规模", "PyClassifyEnterprise", "根据行业类别和六列标准区域判定企业规模", "category, employees, revenue, assets, standardRange", "=PyClassifyEnterprise(B3,C3,D3,E3,划型标准表!`$A`$1:`$F`$40)", "所有行业共用相同公式")
    Set-Row $catalog 27 @("现代兼容", "PyTextJoin", "按分隔符合并区域内容", "delimiter, ignoreEmpty, values", '=PyTextJoin("、",TRUE,A2:A20)', "兼容 TEXTJOIN 常用场景")
    Set-Row $catalog 28 @("现代兼容", "PyTextBefore", "提取指定分隔符之前的文本", "text, delimiter, [instanceNum], [ifNotFound]", '=PyTextBefore(A2,"-",1)', "支持负数序号")
    Set-Row $catalog 29 @("现代兼容", "PyTextAfter", "提取指定分隔符之后的文本", "text, delimiter, [instanceNum], [ifNotFound]", '=PyTextAfter(A2,"-",-1)', "支持负数序号")
    Set-Row $catalog 30 @("现代兼容", "PyTextSplitItem", "返回拆分文本中的第 N 项", "text, delimiter, itemIndex, [ifNotFound]", '=PyTextSplitItem(A2,"、",3)', "旧版 Excel 单值替代 TEXTSPLIT")
    Set-Row $catalog 31 @("现代兼容", "PyXLookup", "精确查找，可向左返回并指定默认值", "value, lookupRange, returnRange, [ifNotFound], [ignoreCase]", '=PyXLookup(A2,D2:D100,B2:B100,"未找到")', "区域大小必须一致")
    Set-Row $catalog 32 @("现代兼容", "PyMaxIfs", "返回满足条件的最大值", "valueRange, criteriaRange1, criteria1, [criteriaRange2], [criteria2]", '=PyMaxIfs(C2:C100,A2:A100,"工业")', "支持第二组可选条件")
    Set-Row $catalog 33 @("现代兼容", "PyMinIfs", "返回满足条件的最小值", "valueRange, criteriaRange1, criteria1, [criteriaRange2], [criteria2]", '=PyMinIfs(C2:C100,A2:A100,"工业")', "支持第二组可选条件")
    Set-Row $catalog 34 @("现代兼容", "PyUniqueRangeJoin", "区域去重后拼接", "values, [delimiter], [exactlyOnce], [ignoreCase]", "=PyUniqueRangeJoin(A2:A100)", "旧版 Excel 文本替代 UNIQUE")
    Set-Row $catalog 35 @("现代兼容", "PyUniqueRangeItem", "返回区域去重结果中的第 N 项", "values, itemIndex, [exactlyOnce], [ignoreCase]", "=PyUniqueRangeItem(A2:A100,3)", "序号从 1 开始")
    Set-Row $catalog 36 @("现代兼容", "PyFilterJoin", "筛选后拼接返回值", "returnRange, criteriaRange, criteria, [delimiter], [uniqueOnly], [ignoreCase]", '=PyFilterJoin(B2:B100,A2:A100,"C*","、")', "支持通配符和比较运算符")
    Set-Row $catalog 37 @("现代兼容", "PySortJoin", "排序区域内容后拼接", "values, [delimiter], [descending], [uniqueOnly], [ignoreCase]", '=PySortJoin(A2:A100,"、",TRUE)', "旧版 Excel 文本替代 SORT")
    Set-Row $catalog 38 @("现代兼容", "PyNthMatch", "返回满足条件的第 N 个结果", "returnRange, criteriaRange, criteria, itemIndex, [ignoreCase]", '=PyNthMatch(B2:B100,A2:A100,"工业",2)', "旧版 Excel 单值替代 FILTER")
    Set-Row $catalog 39 @("现代兼容", "PyCountUnique", "统计区域中不同非空值数量", "values, [ignoreCase]", "=PyCountUnique(A2:A100)", "忽略空项")
    Set-Row $catalog 40 @("现代兼容", "PyCountExactlyOnce", "统计仅出现一次的非空值数量", "values, [ignoreCase]", "=PyCountExactlyOnce(A2:A100)", "对应 UNIQUE 的 exactly_once 思路")
    Set-Row $catalog 41 @("现代兼容", "PyRegexTest", "判断文本是否命中正则表达式", "text, pattern, [ignoreCase]", '=PyRegexTest(A2,"^[A-Z][0-9]{4}")', "正则非法返回 #PY_REGEX_PATTERN!")
    Set-Row $catalog 42 @("现代兼容", "PyTextContains", "判断文本是否包含指定内容", "text, searchText, [ignoreCase]", '=PyTextContains(A2,"护理")', "默认忽略大小写")
    Set-Row $catalog 43 @("现代兼容", "PyTextStartsWith", "判断文本是否以指定内容开头", "text, prefix, [ignoreCase]", '=PyTextStartsWith(A2,"C39")', "默认忽略大小写")
    Set-Row $catalog 44 @("现代兼容", "PyTextEndsWith", "判断文本是否以指定内容结尾", "text, suffix, [ignoreCase]", '=PyTextEndsWith(A2,"制造")', "默认忽略大小写")
    Set-Row $catalog 45 @("现代兼容", "PyTakeJoin", "拼接区域前 N 项或后 N 项", "values, count, [delimiter]", '=PyTakeJoin(A2:A10,3,"、")', "负数表示从末尾取")
    Set-Row $catalog 46 @("现代兼容", "PyDropJoin", "删除区域前 N 项或后 N 项后拼接", "values, count, [delimiter]", '=PyDropJoin(A2:A10,-3,"、")', "负数表示从末尾删除")
    Set-Row $catalog 47 @("现代兼容", "PyGroupSumJoin", "按分组汇总数值并拼接", "groupRange, valueRange, [itemDelimiter], [pairDelimiter]", '=PyGroupSumJoin(A2:A10,B2:B10,"、","=")', "保留分组首次出现顺序")
    Set-Row $catalog 48 @("现代兼容", "PyGroupCountJoin", "按分组统计数量并拼接", "groupRange, [itemDelimiter], [pairDelimiter]", '=PyGroupCountJoin(A2:A10,"、","=")', "忽略空分组")
    Style-Headers $catalog "A4:F4"
    $catalog.Range("A5:F48").WrapText = $true
    $catalog.Columns.Item("A").ColumnWidth = 10
    $catalog.Columns.Item("B").ColumnWidth = 24
    $catalog.Columns.Item("C").ColumnWidth = 34
    $catalog.Columns.Item("D").ColumnWidth = 62
    $catalog.Columns.Item("E").ColumnWidth = 72
    $catalog.Columns.Item("F").ColumnWidth = 28

    $regex = Add-Sheet $workbook "正则示例"
    Set-Title $regex "正则函数示例" "修改黄色输入区域。结果列使用真实 UDF 公式。" 7
    Set-Row $regex 4 @("函数", "输入文本", "正则表达式", "附加参数", "公式文本", "结果", "说明")
    Set-Row $regex 5 @("PyRegexExtract", "C3951-电视机制造", "([A-Z][0-9]{4})", 1, "'=PyRegexExtract(B5,C5,D5)", "", "提取第一个分组")
    Set-Row $regex 6 @("PyRegexExtractAll", "HTP01、HTP01、HTP02", "[A-Z]{3}[0-9]{2}", "、", "'=PyRegexExtractAll(B6,C6,D6)", "", "提取全部结果并去重")
    Set-Row $regex 7 @("PyRegexReplace", "A-01-B-02", "[0-9]+", "X", "'=PyRegexReplace(B7,C7,D7)", "", "将数字替换为 X")
    Set-Row $regex 8 @("PyRegexExtract", "abc-c3951", "([A-Z][0-9]{4})", "groupIndex=1, ignoreCase=TRUE", "'=PyRegexExtract(B8,C8,1,TRUE)", "", "TRUE：忽略大小写，小写 c 也能匹配")
    Set-Row $regex 9 @("PyRegexExtract", "abc-c3951", "([A-Z][0-9]{4})", "groupIndex=1, ignoreCase=FALSE", "'=PyRegexExtract(B9,C9,1,FALSE)", "", "FALSE：区分大小写，小写 c 不匹配 [A-Z]")
    $regex.Range("F5").Formula = "=PyRegexExtract(B5,C5,D5)"
    $regex.Range("F6").Formula = "=PyRegexExtractAll(B6,C6,D6)"
    $regex.Range("F7").Formula = "=PyRegexReplace(B7,C7,D7)"
    $regex.Range("F8").Formula = "=PyRegexExtract(B8,C8,1,TRUE)"
    $regex.Range("F9").Formula = "=PyRegexExtract(B9,C9,1,FALSE)"
    Style-Headers $regex "A4:G4"
    $regex.Range("B5:D9").Interior.Color = Excel-Color 255 242 204
    $regex.Columns.Item("A").ColumnWidth = 22
    $regex.Columns.Item("B").ColumnWidth = 30
    $regex.Columns.Item("C").ColumnWidth = 26
    $regex.Columns.Item("D").ColumnWidth = 14
    $regex.Columns.Item("E").ColumnWidth = 48
    $regex.Columns.Item("F").ColumnWidth = 28
    $regex.Columns.Item("G").ColumnWidth = 24

    $text = Add-Sheet $workbook "文本示例"
    Set-Title $text "文本函数示例" "默认分隔符为顿号。可修改黄色输入区域。" 6
    Set-Row $text 4 @("函数", "输入文本", "关键词或参数", "公式文本", "结果", "说明")
    Set-Row $text 5 @("PyUniqueJoin", "HTP01、HTP01、HTP02", "", "'=PyUniqueJoin(B5)", "", "去重并保持顺序")
    Set-Row $text 6 @("PyContainsAny", "养老护理服务", "医疗、护理", "'=PyContainsAny(B6,C6)", "", "命中任意关键词")
    Set-Row $text 7 @("PyContainsAll", "养老护理服务", "养老、护理", "'=PyContainsAll(B7,C7)", "", "同时命中全部关键词")
    Set-Row $text 8 @("PyDistinctCount", "A、a、B", "", "'=PyDistinctCount(B8)", "", "默认忽略大小写")
    Set-Row $text 9 @("PyUniqueJoin", "A、a、B", "ignoreCase=TRUE", "'=PyUniqueJoin(B9,""、"",""、"",TRUE)", "", "TRUE：A 和 a 视为同一个值")
    Set-Row $text 10 @("PyUniqueJoin", "A、a、B", "ignoreCase=FALSE", "'=PyUniqueJoin(B10,""、"",""、"",FALSE)", "", "FALSE：A 和 a 视为不同值")
    $text.Range("E5").Formula = "=PyUniqueJoin(B5)"
    $text.Range("E6").Formula = "=PyContainsAny(B6,C6)"
    $text.Range("E7").Formula = "=PyContainsAll(B7,C7)"
    $text.Range("E8").Formula = "=PyDistinctCount(B8)"
    $text.Range("E9").Formula = '=PyUniqueJoin(B9,"、","、",TRUE)'
    $text.Range("E10").Formula = '=PyUniqueJoin(B10,"、","、",FALSE)'
    Style-Headers $text "A4:F4"
    $text.Range("B5:C10").Interior.Color = Excel-Color 255 242 204
    $text.Columns.Item("A").ColumnWidth = 22
    $text.Columns.Item("B").ColumnWidth = 30
    $text.Columns.Item("C").ColumnWidth = 24
    $text.Columns.Item("D").ColumnWidth = 42
    $text.Columns.Item("E").ColumnWidth = 22
    $text.Columns.Item("F").ColumnWidth = 24

    $set = Add-Sheet $workbook "集合示例"
    Set-Title $set "集合函数示例" "差集函数可用于比较报送代码与参照代码。" 6
    Set-Row $set 4 @("场景", "左侧文本", "右侧文本", "公式文本", "结果", "说明")
    Set-Row $set 5 @("交集", "HTP01、HTP02、HTP03", "HTP02、HTP03、HTP04", "'=PySetIntersection(B5,C5)", "", "两侧共同存在")
    Set-Row $set 6 @("差集", "HTP01、HTP02、HTP03", "HTP02、HTP04", "'=PySetDifference(B6,C6)", "", "左侧存在、右侧不存在")
    Set-Row $set 7 @("多报示例", "HTP01、HTP99", "HTP01、HTP02", "'=PySetDifference(B7,C7)", "", "报送代码减去参照代码")
    Set-Row $set 8 @("漏报示例", "HTP01、HTP02", "HTP01、HTP99", "'=PySetDifference(C8,B8)", "", "参照代码减去报送代码")
    $set.Range("E5").Formula = "=PySetIntersection(B5,C5)"
    $set.Range("E6").Formula = "=PySetDifference(B6,C6)"
    $set.Range("E7").Formula = "=PySetDifference(B7,C7)"
    $set.Range("E8").Formula = "=PySetDifference(C8,B8)"
    Style-Headers $set "A4:F4"
    $set.Range("B5:C8").Interior.Color = Excel-Color 255 242 204
    $set.Columns.Item("A").ColumnWidth = 16
    $set.Columns.Item("B").ColumnWidth = 32
    $set.Columns.Item("C").ColumnWidth = 32
    $set.Columns.Item("D").ColumnWidth = 38
    $set.Columns.Item("E").ColumnWidth = 26
    $set.Columns.Item("F").ColumnWidth = 28

    $lookup = Add-Sheet $workbook "查找示例"
    Set-Title $lookup "一对多查找示例" "修改黄色查找值或参照表。查找区域和返回区域必须大小一致。" 6
    Set-Row $lookup 4 @("行业代码", "产业代码")
    Set-Row $lookup 5 @("C3951", "HTP03")
    Set-Row $lookup 6 @("C3951", "HTP03")
    Set-Row $lookup 7 @("C3951", "SE01")
    Set-Row $lookup 8 @("Q8413", "EC02")
    $lookup.Range("D4").Value2 = "查找值"
    $lookup.Range("E4").Value2 = "公式文本"
    $lookup.Range("F4").Value2 = "结果"
    $lookup.Range("D5").Value2 = "C3951"
    $lookup.Range("E5").Value2 = "'=PyLookupJoin(D5,A5:A8,B5:B8)"
    $lookup.Range("F5").Formula = "=PyLookupJoin(D5,A5:A8,B5:B8)"
    Style-Headers $lookup "A4:B4"
    Style-Headers $lookup "D4:F4"
    $lookup.Range("A5:B8").Interior.Color = Excel-Color 255 242 204
    $lookup.Range("D5").Interior.Color = Excel-Color 255 242 204
    $lookup.Columns.Item("A").ColumnWidth = 18
    $lookup.Columns.Item("B").ColumnWidth = 18
    $lookup.Columns.Item("C").ColumnWidth = 4
    $lookup.Columns.Item("D").ColumnWidth = 18
    $lookup.Columns.Item("E").ColumnWidth = 42
    $lookup.Columns.Item("F").ColumnWidth = 26

    $utility = Add-Sheet $workbook "通用示例"
    Set-Title $utility "通用函数示例" "这些函数用于清洗和组合辅助列。修改黄色输入区域，结果列会自动重新计算。" 7
    Set-Row $utility 4 @("函数", "输入文本或数值", "参数 1", "参数 2", "公式文本", "结果", "说明")
    Set-Row $utility 5 @("PyNormalizeList", "HTP01， HTP02|HTP01；SE01", "", "", "'=PyNormalizeList(B5)", "", "统一分隔符并去重")
    Set-Row $utility 6 @("PyExtractCodes", "htp01 与 SE002 重复 htp01", "", "", "'=PyExtractCodes(B6)", "", "提取代码并统一为大写")
    Set-Row $utility 7 @("PyMatchTerms", "智慧养老护理平台", "养老、医疗、护理", "", "'=PyMatchTerms(B7,C7)", "", "返回实际命中的关键词")
    Set-Row $utility 8 @("PyGroupMatchCount", "智慧养老护理平台", "养老、医疗|康复、医疗|智慧、平台", "", "'=PyGroupMatchCount(B8,C8)", "", "统计命中的关键词组")
    Set-Row $utility 9 @("PyJoinRange", "HTP01", "", "SE02", "'=PyJoinRange(B9:D9)", "", "拼接区域内非空值并去重")
    Set-Row $utility 10 @("PyConvertAmountUnit", 250000000, "元", "亿元", "'=PyConvertAmountUnit(B10,C10,D10)", "", "仅支持元、万元、亿元")
    $utility.Range("F5").Formula = "=PyNormalizeList(B5)"
    $utility.Range("F6").Formula = "=PyExtractCodes(B6)"
    $utility.Range("F7").Formula = "=PyMatchTerms(B7,C7)"
    $utility.Range("F8").Formula = "=PyGroupMatchCount(B8,C8)"
    $utility.Range("F9").Formula = "=PyJoinRange(B9:D9)"
    $utility.Range("F10").Formula = "=PyConvertAmountUnit(B10,C10,D10)"
    Style-Headers $utility "A4:G4"
    $utility.Range("B5:D10").Interior.Color = Excel-Color 255 242 204
    $utility.Columns.Item("A").ColumnWidth = 26
    $utility.Columns.Item("B").ColumnWidth = 36
    $utility.Columns.Item("C").ColumnWidth = 42
    $utility.Columns.Item("D").ColumnWidth = 18
    $utility.Columns.Item("E").ColumnWidth = 42
    $utility.Columns.Item("F").ColumnWidth = 28
    $utility.Columns.Item("G").ColumnWidth = 30

    $enterprise = Add-Sheet $workbook "企业规模示例"
    Set-Title $enterprise "企业规模配置驱动示例" "行业映射和阈值均在 Sheet 中维护。修改黄色输入和配置区域，所有数据行仍使用相同公式。" 10
    Set-Row $enterprise 4 @("待检查数据", "", "", "", "", "", "行业映射表", "", "", "")
    Set-Row $enterprise 5 @("行业代码", "标注规模", "从业人员", "营业收入", "资产总额", "映射类别", "前缀", "划型类别", "", "")
    Set-Row $enterprise 6 @("C3951-制造", "大型企业", 1100, 50000, "", "", "C", "工业", "", "")
    Set-Row $enterprise 7 @("C3951-制造", "中型企业", 500, 3000, "", "", "DEFAULT", "其他未列明行业", "", "")
    $enterprise.Range("F6").Formula = "=PyPrefixLookup(A6,G6:G7,H6:H7)"
    $enterprise.Range("F7").Formula = "=PyPrefixLookup(A7,G6:G7,H6:H7)"
    Style-Headers $enterprise "A5:H5"
    $enterprise.Range("A6:E7").Interior.Color = Excel-Color 255 242 204
    $enterprise.Range("G6:H7").Interior.Color = Excel-Color 255 242 204

    Set-Row $enterprise 10 @("划型标准表", "", "", "", "", "", "", "", "", "")
    Set-Row $enterprise 11 @("划型类别", "指标", "大型", "中型", "小型", "微型", "", "", "", "")
    Set-Row $enterprise 12 @("工业", "从业人员", "X≥1000", "300≤X＜1000", "20≤X＜300", "X＜20", "", "", "", "")
    Set-Row $enterprise 13 @("工业", "营业收入", "Y≥40000", "2000≤Y＜40000", "300≤Y＜2000", "Y＜300", "", "", "", "")
    Style-Headers $enterprise "A11:F11"
    $enterprise.Range("A12:F13").Interior.Color = Excel-Color 255 242 204

    Set-Row $enterprise 16 @("统一判定公式", "", "", "", "", "", "", "", "", "")
    Set-Row $enterprise 17 @("映射类别", "从业人员", "营业收入", "资产总额", "公式文本", "判定规模", "", "", "", "")
    Set-Row $enterprise 18 @("", 1100, 50000, "", "'=PyClassifyEnterprise(A18,B18,C18,D18,A11:F13)", "", "", "", "", "")
    Set-Row $enterprise 19 @("", 500, 3000, "", "'=PyClassifyEnterprise(A19,B19,C19,D19,A11:F13)", "", "", "", "", "")
    Set-Row $enterprise 20 @("", 10, 200, "", "'=PyClassifyEnterprise(A20,B20,C20,D20,A11:F13)", "", "", "", "", "")
    $enterprise.Range("A18").Formula = "=F6"
    $enterprise.Range("A19").Formula = "=F6"
    $enterprise.Range("A20").Formula = "=F6"
    $enterprise.Range("F18").Formula = "=PyClassifyEnterprise(A18,B18,C18,D18,A11:F13)"
    $enterprise.Range("F19").Formula = "=PyClassifyEnterprise(A19,B19,C19,D19,A11:F13)"
    $enterprise.Range("F20").Formula = "=PyClassifyEnterprise(A20,B20,C20,D20,A11:F13)"
    Style-Headers $enterprise "A17:F17"
    $enterprise.Range("B18:D20").Interior.Color = Excel-Color 255 242 204

    Set-Row $enterprise 23 @("阈值与标签辅助公式", "", "", "", "", "", "", "", "", "")
    Set-Row $enterprise 24 @("函数", "输入 1", "输入 2", "公式文本", "结果", "说明", "", "", "", "")
    Set-Row $enterprise 25 @("PyThresholdMatch", 750, "300≤X＜1000", "'=PyThresholdMatch(B25,C25)", "", "判断数值是否满足阈值", "", "", "", "")
    Set-Row $enterprise 26 @("PyThresholdLower", "300≤X＜1000", "", "'=PyThresholdLower(B26)", "", "提取下限", "", "", "", "")
    Set-Row $enterprise 27 @("PyThresholdUpper", "300≤X＜1000", "", "'=PyThresholdUpper(B27)", "", "提取上限", "", "", "", "")
    Set-Row $enterprise 28 @("PyNormalizeByMap", "大型企业", "", "'=PyNormalizeByMap(B28,H31:H34,I31:I34)", "", "使用配置区域归一化标签", "", "", "", "")
    Set-Row $enterprise 30 @("标签映射配置", "", "", "", "", "", "", "", "", "")
    Set-Row $enterprise 31 @("", "", "", "", "", "", "", "大型企业", "大型", "")
    Set-Row $enterprise 32 @("", "", "", "", "", "", "", "中型企业", "中型", "")
    Set-Row $enterprise 33 @("", "", "", "", "", "", "", "小型企业", "小型", "")
    Set-Row $enterprise 34 @("", "", "", "", "", "", "", "微型企业", "微型", "")
    $enterprise.Range("E25").Formula = "=PyThresholdMatch(B25,C25)"
    $enterprise.Range("E26").Formula = "=PyThresholdLower(B26)"
    $enterprise.Range("E27").Formula = "=PyThresholdUpper(B27)"
    $enterprise.Range("E28").Formula = "=PyNormalizeByMap(B28,H31:H34,I31:I34)"
    Style-Headers $enterprise "A24:F24"
    $enterprise.Range("B25:C28").Interior.Color = Excel-Color 255 242 204
    $enterprise.Range("H31:I34").Interior.Color = Excel-Color 255 242 204
    $enterprise.Columns.Item("A").ColumnWidth = 24
    $enterprise.Columns.Item("B").ColumnWidth = 20
    $enterprise.Columns.Item("C").ColumnWidth = 20
    $enterprise.Columns.Item("D").ColumnWidth = 20
    $enterprise.Columns.Item("E").ColumnWidth = 56
    $enterprise.Columns.Item("F").ColumnWidth = 24
    $enterprise.Columns.Item("G").ColumnWidth = 18
    $enterprise.Columns.Item("H").ColumnWidth = 24
    $enterprise.Columns.Item("I").ColumnWidth = 18

    $modern = Add-Sheet $workbook "现代函数示例"
    Set-Title $modern "Excel 2010 现代函数兼容示例" "Excel 2010 没有动态数组溢出。数组类函数采用 Join 拼接、Item 取第 N 项或 Count 计数。" 8
    Set-Row $modern 4 @("基础数据", "", "", "", "", "", "", "")
    Set-Row $modern 5 @("分类", "数值", "代码", "", "", "", "", "")
    Set-Row $modern 6 @("A", 10, "C3951", "", "", "", "", "")
    Set-Row $modern 7 @("", 30, "B0610", "", "", "", "", "")
    Set-Row $modern 8 @("B", 20, "C3999", "", "", "", "", "")
    Set-Row $modern 9 @("A", 40, "A0111", "", "", "", "", "")
    Set-Row $modern 10 @("C", 5, "C3951", "", "", "", "", "")
    Style-Headers $modern "A5:C5"
    $modern.Range("A6:C10").Interior.Color = Excel-Color 255 242 204

    Set-Row $modern 12 @("函数", "输入或参数", "附加参数", "公式文本", "结果", "说明", "", "")
    Set-Row $modern 13 @("PyTextJoin", "|", "忽略空项", "'=PyTextJoin(B13,TRUE,A6:A10)", "", "合并区域文本", "", "")
    Set-Row $modern 14 @("PyTextBefore", "A-B-C", "第 2 个 -", "'=PyTextBefore(B14,""-"",2)", "", "提取分隔符之前文本", "", "")
    Set-Row $modern 15 @("PyTextAfter", "A-B-C", "倒数第 1 个 -", "'=PyTextAfter(B15,""-"",-1)", "", "提取分隔符之后文本", "", "")
    Set-Row $modern 16 @("PyTextSplitItem", "A|B|C", "第 2 项", "'=PyTextSplitItem(B16,""|"",2)", "", "拆分后取单项", "", "")
    Set-Row $modern 17 @("PyXLookup", "B", "", "'=PyXLookup(B17,A6:A10,B6:B10,""未找到"")", "", "精确查找", "", "")
    Set-Row $modern 18 @("PyMaxIfs", "分类=A", "", "'=PyMaxIfs(B6:B10,A6:A10,""A"")", "", "条件最大值", "", "")
    Set-Row $modern 19 @("PyMinIfs", "分类<>A", "", "'=PyMinIfs(B6:B10,A6:A10,""<>A"")", "", "条件最小值", "", "")
    Set-Row $modern 20 @("PyUniqueRangeJoin", "分类列", "", "'=PyUniqueRangeJoin(A6:A10,""|"")", "", "去重后拼接", "", "")
    Set-Row $modern 21 @("PyUniqueRangeItem", "分类列", "第 2 项", "'=PyUniqueRangeItem(A6:A10,2)", "", "去重结果取单项", "", "")
    Set-Row $modern 22 @("PyFilterJoin", "代码=C*", "去重", "'=PyFilterJoin(C6:C10,C6:C10,""C*"",""|"",TRUE)", "", "筛选后拼接", "", "")
    Set-Row $modern 23 @("PySortJoin", "数值列", "降序", "'=PySortJoin(B6:B10,""|"",TRUE)", "", "排序后拼接", "", "")
    Set-Row $modern 24 @("PyNthMatch", "分类=A", "第 2 项", "'=PyNthMatch(B6:B10,A6:A10,""A"",2)", "", "返回第 N 个匹配项", "", "")
    Set-Row $modern 25 @("PyCountUnique", "分类列", "", "'=PyCountUnique(A6:A10)", "", "统计不同值数量", "", "")
    Set-Row $modern 26 @("PyCountExactlyOnce", "分类列", "", "'=PyCountExactlyOnce(A6:A10)", "", "统计仅出现一次的值", "", "")
    Set-Row $modern 27 @("PyRegexTest", "C3951-name", "^[A-Z][0-9]{4}", "'=PyRegexTest(B27,C27)", "", "判断正则是否命中", "", "")
    Set-Row $modern 28 @("PyTextContains", "Smart Care Platform", "care", "'=PyTextContains(B28,C28)", "", "判断是否包含文本", "", "")
    Set-Row $modern 29 @("PyTextStartsWith", "C3951-name", "C39", "'=PyTextStartsWith(B29,C29)", "", "判断是否以文本开头", "", "")
    Set-Row $modern 30 @("PyTextEndsWith", "C3951-name", "NAME", "'=PyTextEndsWith(B30,C30)", "", "判断是否以文本结尾", "", "")
    Set-Row $modern 31 @("PyTakeJoin", "数值列", "前 3 项", "'=PyTakeJoin(B6:B10,3,""|"")", "", "正数取前 N 项", "", "")
    Set-Row $modern 32 @("PyDropJoin", "数值列", "删除后 2 项", "'=PyDropJoin(B6:B10,-2,""|"")", "", "负数删除后 N 项", "", "")
    Set-Row $modern 33 @("PyGroupSumJoin", "分类和数值列", "", "'=PyGroupSumJoin(A6:A10,B6:B10,""|"",""="")", "", "按分组求和", "", "")
    Set-Row $modern 34 @("PyGroupCountJoin", "分类列", "", "'=PyGroupCountJoin(A6:A10,""|"",""="")", "", "按分组计数", "", "")
    Set-Row $modern 35 @("PyUniqueRangeJoin", "分类列", "exactlyOnce=TRUE", "'=PyUniqueRangeJoin(A6:A10,""|"",TRUE)", "", "只保留仅出现一次的 B 和 C", "", "")
    Set-Row $modern 36 @("PyFilterJoin", "代码=C*", "uniqueOnly=FALSE", "'=PyFilterJoin(C6:C10,C6:C10,""C*"",""|"",FALSE)", "", "FALSE：保留重复的 C3951", "", "")
    $modern.Range("E13").Formula = "=PyTextJoin(B13,TRUE,A6:A10)"
    $modern.Range("E14").Formula = '=PyTextBefore(B14,"-",2)'
    $modern.Range("E15").Formula = '=PyTextAfter(B15,"-",-1)'
    $modern.Range("E16").Formula = '=PyTextSplitItem(B16,"|",2)'
    $modern.Range("E17").Formula = '=PyXLookup(B17,A6:A10,B6:B10,"未找到")'
    $modern.Range("E18").Formula = '=PyMaxIfs(B6:B10,A6:A10,"A")'
    $modern.Range("E19").Formula = '=PyMinIfs(B6:B10,A6:A10,"<>A")'
    $modern.Range("E20").Formula = '=PyUniqueRangeJoin(A6:A10,"|")'
    $modern.Range("E21").Formula = "=PyUniqueRangeItem(A6:A10,2)"
    $modern.Range("E22").Formula = '=PyFilterJoin(C6:C10,C6:C10,"C*","|",TRUE)'
    $modern.Range("E23").Formula = '=PySortJoin(B6:B10,"|",TRUE)'
    $modern.Range("E24").Formula = '=PyNthMatch(B6:B10,A6:A10,"A",2)'
    $modern.Range("E25").Formula = "=PyCountUnique(A6:A10)"
    $modern.Range("E26").Formula = "=PyCountExactlyOnce(A6:A10)"
    $modern.Range("E27").Formula = "=PyRegexTest(B27,C27)"
    $modern.Range("E28").Formula = "=PyTextContains(B28,C28)"
    $modern.Range("E29").Formula = "=PyTextStartsWith(B29,C29)"
    $modern.Range("E30").Formula = "=PyTextEndsWith(B30,C30)"
    $modern.Range("E31").Formula = '=PyTakeJoin(B6:B10,3,"|")'
    $modern.Range("E32").Formula = '=PyDropJoin(B6:B10,-2,"|")'
    $modern.Range("E33").Formula = '=PyGroupSumJoin(A6:A10,B6:B10,"|","=")'
    $modern.Range("E34").Formula = '=PyGroupCountJoin(A6:A10,"|","=")'
    $modern.Range("E35").Formula = '=PyUniqueRangeJoin(A6:A10,"|",TRUE)'
    $modern.Range("E36").Formula = '=PyFilterJoin(C6:C10,C6:C10,"C*","|",FALSE)'
    Style-Headers $modern "A12:F12"
    $modern.Range("B13:C36").Interior.Color = Excel-Color 255 242 204
    $modern.Columns.Item("A").ColumnWidth = 28
    $modern.Columns.Item("B").ColumnWidth = 24
    $modern.Columns.Item("C").ColumnWidth = 20
    $modern.Columns.Item("D").ColumnWidth = 56
    $modern.Columns.Item("E").ColumnWidth = 28
    $modern.Columns.Item("F").ColumnWidth = 28

    $parameters = Add-Sheet $workbook "参数说明"
    Set-Title $parameters "PyExcelUdf 参数说明" "先看常见参数速查，再按函数签名确认参数顺序。方括号表示可选参数；未填写时使用默认值。" 7
    Set-Row $parameters 4 @("类型", "适用函数", "参数", "必填", "默认值", "中文说明", "示例值")
    Set-Row $parameters 5 @("常见参数", "多个函数", "ignoreCase", "否", "TRUE", "TRUE 表示忽略英文字母大小写，FALSE 表示区分大小写", "TRUE")
    Set-Row $parameters 6 @("常见参数", "多个函数", "uniqueOnly", "否", "视函数而定", "TRUE 表示去重并保留首次出现顺序，FALSE 表示保留重复项", "TRUE")
    Set-Row $parameters 7 @("常见参数", "PyUniqueRangeJoin / PyUniqueRangeItem", "exactlyOnce", "否", "FALSE", "TRUE 表示只保留仅出现一次的值，FALSE 表示普通去重", "TRUE")
    Set-Row $parameters 8 @("常见参数", "PyRegexReplace", "replaceAll", "否", "TRUE", "TRUE 表示替换全部命中项，FALSE 表示只替换第一个命中项", "FALSE")
    Set-Row $parameters 9 @("常见参数", "PySortJoin", "descending", "否", "FALSE", "TRUE 表示降序，FALSE 表示升序", "TRUE")
    Set-Row $parameters 10 @("常见参数", "文本拆分与查找函数", "ifNotFound", "否", "空文本", "查无结果或分隔符未找到时返回的文本", """未找到""")
    Set-Row $parameters 11 @("常见参数", "多个函数", "delimiter", "否", "、", "拆分或拼接使用的分隔符；可改为竖线、逗号等", """|""")
    Set-Row $parameters 12 @("常见参数", "Item / NthMatch 函数", "itemIndex", "是", "", "返回第几项，从 1 开始；部分文本拆分函数支持负数倒序", "2")
    Set-Row $parameters 13 @("常见参数", "正则提取函数", "groupIndex", "否", "0", "0 返回完整匹配；1 返回第一个括号分组；2 返回第二个括号分组", "1")
    Set-Row $parameters 14 @("常见参数", "PyTextBefore / PyTextAfter", "instanceNum", "否", "1", "指定第几个分隔符；负数表示从文本末尾倒序计数", "-1")
    Set-Row $parameters 15 @("常见参数", "PyTakeJoin / PyDropJoin", "count", "是", "", "正数表示从开头取或删；负数表示从末尾取或删", "-3")
    Style-Headers $parameters "A4:G4"

    Set-Row $parameters 17 @("分类", "函数", "完整签名", "重点参数说明", "", "", "")
    $parameterRows = @(
        @("正则", "PyRegexExtract", "text, pattern, [groupIndex], [ignoreCase]", "groupIndex 控制返回完整匹配还是括号分组；ignoreCase 控制大小写"),
        @("正则", "PyRegexExtractAll", "text, pattern, [delimiter], [groupIndex], [uniqueOnly], [ignoreCase]", "delimiter 控制拼接；uniqueOnly 控制去重"),
        @("正则", "PyRegexReplace", "text, pattern, replacement, [replaceAll], [ignoreCase]", "replaceAll=FALSE 时只替换第一个命中项"),
        @("文本", "PyUniqueJoin", "text, [inputDelimiter], [outputDelimiter], [ignoreCase]", "可分别指定输入与输出分隔符"),
        @("文本", "PyContainsAny", "text, terms, [delimiter], [ignoreCase]", "terms 中任意关键词命中即返回 TRUE"),
        @("文本", "PyContainsAll", "text, terms, [delimiter], [ignoreCase]", "terms 中全部关键词命中才返回 TRUE"),
        @("文本", "PyDistinctCount", "text, [delimiter], [ignoreCase]", "统计去重后的非空项目数"),
        @("集合", "PySetIntersection", "leftText, rightText, [delimiter], [outputDelimiter], [ignoreCase]", "返回左右两侧共同存在的值"),
        @("集合", "PySetDifference", "leftText, rightText, [delimiter], [outputDelimiter], [ignoreCase]", "返回左侧存在但右侧不存在的值"),
        @("查找", "PyLookupJoin", "lookupValue, lookupRange, returnRange, [outputDelimiter], [uniqueOnly], [ignoreCase]", "一对多查找后拼接结果"),
        @("通用", "PyNormalizeList", "text, [inputSeparators], [outputDelimiter], [uniqueOnly], [ignoreCase]", "统一多种分隔符后清理和去重"),
        @("通用", "PyExtractCodes", "text, [pattern], [delimiter], [uniqueOnly]", "默认提取 2 至 4 个字母加 2 至 6 个数字"),
        @("通用", "PyMatchTerms", "text, terms, [delimiter], [outputDelimiter], [ignoreCase]", "返回实际命中的关键词文本"),
        @("通用", "PyGroupMatchCount", "text, groups, [groupDelimiter], [termDelimiter], [ignoreCase]", "组间与组内分隔符可以分别配置"),
        @("通用", "PyJoinRange", "values, [outputDelimiter], [uniqueOnly], [ignoreCase]", "拼接区域中的非空单元格"),
        @("通用", "PyConvertAmountUnit", "value, sourceUnit, targetUnit", "仅支持元、万元和亿元"),
        @("企业规模", "PyPrefixLookup", "value, prefixRange, returnRange, [defaultValue], [ignoreCase]", "选择最长匹配前缀；可配置 DEFAULT 行"),
        @("企业规模", "PyThresholdMatch", "value, thresholdText", "判断数值是否满足阈值表达式"),
        @("企业规模", "PyThresholdLower", "thresholdText", "提取阈值下限，没有下限时返回空文本"),
        @("企业规模", "PyThresholdUpper", "thresholdText", "提取阈值上限，没有上限时返回空文本"),
        @("企业规模", "PyNormalizeByMap", "value, lookupRange, returnRange, [defaultValue], [ignoreCase]", "精确映射标签；未命中时可保留原值或返回默认值"),
        @("企业规模", "PyClassifyEnterprise", "category, employees, revenue, assets, standardRange", "标准区域使用六列结构：类别、指标、大型、中型、小型、微型"),
        @("现代兼容", "PyTextJoin", "delimiter, ignoreEmpty, values", "ignoreEmpty=TRUE 时跳过空单元格"),
        @("现代兼容", "PyTextBefore", "text, delimiter, [instanceNum], [ifNotFound]", "instanceNum 支持负数倒序"),
        @("现代兼容", "PyTextAfter", "text, delimiter, [instanceNum], [ifNotFound]", "instanceNum 支持负数倒序"),
        @("现代兼容", "PyTextSplitItem", "text, delimiter, itemIndex, [ifNotFound]", "itemIndex 从 1 开始，也支持负数倒序"),
        @("现代兼容", "PyXLookup", "value, lookupRange, returnRange, [ifNotFound], [ignoreCase]", "精确查找，可向左返回"),
        @("现代兼容", "PyMaxIfs", "valueRange, criteriaRange1, criteria1, [criteriaRange2], [criteria2]", "支持第二组可选条件"),
        @("现代兼容", "PyMinIfs", "valueRange, criteriaRange1, criteria1, [criteriaRange2], [criteria2]", "支持第二组可选条件"),
        @("现代兼容", "PyUniqueRangeJoin", "values, [delimiter], [exactlyOnce], [ignoreCase]", "exactlyOnce=TRUE 时只保留仅出现一次的值"),
        @("现代兼容", "PyUniqueRangeItem", "values, itemIndex, [exactlyOnce], [ignoreCase]", "返回去重结果中的第 N 项"),
        @("现代兼容", "PyFilterJoin", "returnRange, criteriaRange, criteria, [delimiter], [uniqueOnly], [ignoreCase]", "criteria 支持比较符和通配符"),
        @("现代兼容", "PySortJoin", "values, [delimiter], [descending], [uniqueOnly], [ignoreCase]", "descending=TRUE 时降序"),
        @("现代兼容", "PyNthMatch", "returnRange, criteriaRange, criteria, itemIndex, [ignoreCase]", "返回满足条件的第 N 个结果"),
        @("现代兼容", "PyCountUnique", "values, [ignoreCase]", "统计区域中的不同非空值"),
        @("现代兼容", "PyCountExactlyOnce", "values, [ignoreCase]", "统计仅出现一次的非空值"),
        @("现代兼容", "PyRegexTest", "text, pattern, [ignoreCase]", "判断文本是否命中正则表达式"),
        @("现代兼容", "PyTextContains", "text, searchText, [ignoreCase]", "判断是否包含指定文本"),
        @("现代兼容", "PyTextStartsWith", "text, prefix, [ignoreCase]", "判断是否以指定文本开头"),
        @("现代兼容", "PyTextEndsWith", "text, suffix, [ignoreCase]", "判断是否以指定文本结尾"),
        @("现代兼容", "PyTakeJoin", "values, count, [delimiter]", "count 正数取前 N 项，负数取后 N 项"),
        @("现代兼容", "PyDropJoin", "values, count, [delimiter]", "count 正数删前 N 项，负数删后 N 项"),
        @("现代兼容", "PyGroupSumJoin", "groupRange, valueRange, [itemDelimiter], [pairDelimiter]", "分组求和并拼接"),
        @("现代兼容", "PyGroupCountJoin", "groupRange, [itemDelimiter], [pairDelimiter]", "分组计数并拼接")
    )
    $parameterRow = 18
    foreach ($parameterDefinition in $parameterRows) {
        Set-Row $parameters $parameterRow $parameterDefinition
        $parameterRow++
    }
    Style-Headers $parameters "A17:D17"
    $parameters.Range("A5:G15").WrapText = $true
    $parameters.Range("A18:D61").WrapText = $true
    $parameters.Columns.Item("A").ColumnWidth = 14
    $parameters.Columns.Item("B").ColumnWidth = 28
    $parameters.Columns.Item("C").ColumnWidth = 72
    $parameters.Columns.Item("D").ColumnWidth = 72
    $parameters.Columns.Item("E").ColumnWidth = 16
    $parameters.Columns.Item("F").ColumnWidth = 72
    $parameters.Columns.Item("G").ColumnWidth = 18

    $install = Add-Sheet $workbook "安装说明"
    Set-Title $install "安装与使用" "安装加载项后，普通工作簿即可直接使用 PyExcelUdf 函数。" 4
    Set-Row $install 4 @("步骤", "操作", "说明", "注意事项")
    Set-Row $install 5 @(1, "打开 Excel -> 文件 -> 选项 -> 加载项", "在底部选择 Excel 加载项，然后点击转到。", "")
    Set-Row $install 6 @(2, "点击浏览", "选择 dist 文件夹中的 PyExcelUdf.xlam。", "")
    Set-Row $install 7 @(3, "勾选加载项并允许宏运行", "安装后，普通工作簿可以直接输入公式。", "现场使用不需要安装 Python。")
    Set-Row $install 8 @(4, "打开本说明文件", "修改各示例页黄色输入单元格，观察结果列。", "")
    Set-Row $install 9 @("建议", "不要使用整列引用", "例如使用 `$A`$2:`$A`$9000，不要使用 `$A:`$A。", "旧版 Excel 扫描整列会明显变慢。")
    Set-Row $install 10 @("错误", "#PY_REGEX_PATTERN!", "正则表达式非法。", "")
    Set-Row $install 11 @("错误", "#PY_RANGE_SIZE!", "查找区域和返回区域数量不一致。", "")
    Set-Row $install 12 @("错误", "#PY_DELIMITER!", "分隔符为空。", "")
    Set-Row $install 13 @("错误", "#PY_UNIT!", "金额单位不是元、万元或亿元。", "")
    Set-Row $install 14 @("错误", "#PY_NUMBER!", "待换算金额不是数值。", "")
    Set-Row $install 15 @("错误", "#PY_THRESHOLD!", "阈值文本无法解析。", "")
    Set-Row $install 16 @("错误", "#PY_STANDARD!", "标准表中找不到行业，或指标名称不受支持。", "")
    Set-Row $install 17 @("错误", "#PY_INDEX!", "序号为 0、超出可用项数量，或分隔符为空。", "")
    Style-Headers $install "A4:D4"
    $install.Range("A5:D17").WrapText = $true
    $install.Columns.Item("A").ColumnWidth = 12
    $install.Columns.Item("B").ColumnWidth = 42
    $install.Columns.Item("C").ColumnWidth = 58
    $install.Columns.Item("D").ColumnWidth = 42

    foreach ($sheet in $workbook.Worksheets) {
        $sheet.UsedRange.VerticalAlignment = -4108
    }
    $catalog.Activate()
    $workbook.SaveAs($guidePath, 51)
}
finally {
    if ($workbook -ne $null) {
        $workbook.Close($false)
    }
    if ($addin -ne $null) {
        $addin.Close($false)
    }
    if ($excel -ne $null) {
        $excel.Quit()
    }
    if ($workbook -ne $null) {
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($workbook)
    }
    if ($addin -ne $null) {
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($addin)
    }
    if ($excel -ne $null) {
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}

Write-Output "PASS: Built $guidePath"
