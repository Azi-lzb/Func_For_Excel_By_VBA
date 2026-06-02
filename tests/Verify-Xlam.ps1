$ErrorActionPreference = "Stop"

$root = Split-Path -Parent $PSScriptRoot
$addinPath = Join-Path $root "dist\PyExcelUdf.xlam"

function Assert-Equal {
    param(
        [object]$Actual,
        [object]$Expected,
        [string]$Message
    )

    if ([string]$Actual -cne [string]$Expected) {
        throw "$Message Expected=[$Expected] Actual=[$Actual]"
    }
}

function Assert-Matches {
    param(
        [string]$Actual,
        [string]$Pattern,
        [string]$Message
    )

    if ($Actual -notmatch $Pattern) {
        throw "$Message Pattern=[$Pattern] Actual=[$Actual]"
    }
}

function Find-MenuControl {
    param(
        [object]$Controls,
        [string]$Caption
    )

    foreach ($control in $Controls) {
        if ([string]$control.Caption -ceq $Caption) {
            return $control
        }
    }
    return $null
}

if (-not (Test-Path -LiteralPath $addinPath)) {
    throw "Missing XLAM: $addinPath. Run Build-Xlam.ps1."
}

$excel = $null
$addin = $null
$workbook = $null
$sheet = $null

try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $addin = $excel.Workbooks.Open($addinPath)
    $workbook = $excel.Workbooks.Add()
    $sheet = $workbook.Worksheets.Item(1)
    $separator = [string][char]0x3001

    $standardModules = @()
    foreach ($component in $addin.VBProject.VBComponents) {
        if ($component.Type -eq 1) {
            $standardModules += $component.Name
        }
    }
    Assert-Equal ($standardModules -join "|") "modPyRegex|modPyText|modPySet|modPyLookup|modPyUtility|modPyEnterprise|modPyModernCompat|modPyHelp" "XLAM standard-module inventory failed."
    $helpMenu = Find-MenuControl $excel.CommandBars.Item("Worksheet menu bar").Controls "PyExcelUdf Help"
    if ($helpMenu -eq $null) {
        throw "Missing PyExcelUdf Help menu."
    }
    Assert-Equal $helpMenu.Controls.Count "8" "Help-menu category count failed."
    Assert-Equal $helpMenu.Controls.Item(1).Caption "Regex" "Regex help category failed."
    Assert-Equal $helpMenu.Controls.Item(1).Controls.Count "3" "Regex help-item count failed."
    Assert-Matches $helpMenu.Controls.Item(1).Controls.Item(1).OnAction "!modPyHelp\.ShowRegexExtractHelp$" "Menu callback binding failed."
    Assert-Equal $helpMenu.Controls.Item(2).Caption "Text" "Text help category failed."
    Assert-Equal $helpMenu.Controls.Item(2).Controls.Count "4" "Text help-item count failed."
    Assert-Equal $helpMenu.Controls.Item(3).Caption "Set" "Set help category failed."
    Assert-Equal $helpMenu.Controls.Item(3).Controls.Count "2" "Set help-item count failed."
    Assert-Equal $helpMenu.Controls.Item(4).Caption "Lookup" "Lookup help category failed."
    Assert-Equal $helpMenu.Controls.Item(4).Controls.Count "1" "Lookup help-item count failed."
    Assert-Equal $helpMenu.Controls.Item(5).Caption "Utility" "Utility help category failed."
    Assert-Equal $helpMenu.Controls.Item(5).Controls.Count "6" "Utility help-item count failed."
    Assert-Equal $helpMenu.Controls.Item(6).Caption "Enterprise" "Enterprise help category failed."
    Assert-Equal $helpMenu.Controls.Item(6).Controls.Count "6" "Enterprise help-item count failed."
    Assert-Equal $helpMenu.Controls.Item(7).Caption "Modern" "Modern help category failed."
    Assert-Equal $helpMenu.Controls.Item(7).Controls.Count "22" "Modern help-item count failed."
    Assert-Equal $helpMenu.Controls.Item(8).Caption "About" "About help item failed."
    Assert-Equal $excel.Run("'" + $addin.FullName + "'!modPyHelp.PyHelpCallbackProbe") "OK" "Standard-module menu callback probe failed."

    $sheet.Range("A1").Formula = '=PyRegexExtract("C3951-name","([A-Z][0-9]{4})",1)'
    $sheet.Range("A2").Formula = '=PyRegexExtractAll("HTP01|HTP01|HTP02","[A-Z]{3}[0-9]{2}","|")'
    $sheet.Range("A3").Formula = '=PyRegexReplace("A-01-B-02","[0-9]+","X",TRUE)'
    $sheet.Range("A4").Formula = '=PyRegexExtract("ABC","(")'
    $sheet.Range("A5").Formula = '=PyUniqueJoin("HTP01| HTP01 |HTP02","|","|")'
    $sheet.Range("A6").Formula = '=PyContainsAny("retirement care service","medical|care","|")'
    $sheet.Range("A7").Formula = '=PyContainsAll("retirement care service","retirement|care","|")'
    $sheet.Range("A8").Formula = '=PyDistinctCount("A|a|B","|")'
    $sheet.Range("A9").Formula = '=PySetIntersection("A|B|C|A","B|C|D","|","|")'
    $sheet.Range("A10").Formula = '=PySetDifference("A|B|C|A","B|D","|","|")'

    $sheet.Range("C1").Value2 = "C3951"
    $sheet.Range("C2").Value2 = "C3951"
    $sheet.Range("C3").Value2 = "D1000"
    $sheet.Range("D1").Value2 = "HTP03"
    $sheet.Range("D2").Value2 = "HTP03"
    $sheet.Range("D3").Value2 = "DE01"
    $sheet.Range("A11").Formula = '=PyLookupJoin("C3951",C1:C3,D1:D3,"|")'
    $sheet.Range("A12").Formula = '=PyLookupJoin("C3951",C1:C2,D1:D3,"|")'
    $sheet.Range("E1").Value2 = "A${separator}A${separator}B"
    $sheet.Range("A13").Formula = '=PyUniqueJoin(E1)'
    $sheet.Range("E2").Value2 = "HTP01"
    $sheet.Range("E3").Value2 = ""
    $sheet.Range("E4").Value2 = "HTP01"
    $sheet.Range("E5").Value2 = "SE02"
    $chineseComma = [string][char]0xFF0C
    $chineseSemicolon = [string][char]0xFF1B
    $yuan = [string][char]0x5143
    $hundredMillionYuan = ([string][char]0x4EBF) + $yuan
    $sheet.Range("F1").Value2 = "A${chineseComma} B|A${chineseSemicolon}C"
    $sheet.Range("G1").Value2 = $yuan
    $sheet.Range("G2").Value2 = $hundredMillionYuan
    $sheet.Range("A14").Formula = '=PyNormalizeList(F1)'
    $sheet.Range("A15").Formula = '=PyExtractCodes("htp01 and SE002 repeat htp01")'
    $sheet.Range("A16").Formula = '=PyMatchTerms("smart care platform","care|medical|smart","|")'
    $sheet.Range("A17").Formula = '=PyGroupMatchCount("smart care platform","care|health;medical|smart;platform","|",";")'
    $sheet.Range("A18").Formula = '=PyJoinRange(E2:E5)'
    $sheet.Range("A19").Formula = '=PyConvertAmountUnit(250000000,G1,G2)'
    $sheet.Range("A20").Formula = '=PyConvertAmountUnit(1,"USD",G1)'
    $sheet.Range("A21").Formula = '=PyConvertAmountUnit("abc",G1,G2)'
    $sheet.Range("A22").Formula = '=PyNormalizeList("A|B","")'
    $sheet.Range("A23").Formula = '=PyExtractCodes("ABC","(")'
    $ge = [string][char]0x2265
    $le = [string][char]0x2264
    $fullLt = [string][char]0xFF1C
    $large = ([string][char]0x5927) + ([string][char]0x578B)
    $medium = ([string][char]0x4E2D) + ([string][char]0x578B)
    $small = ([string][char]0x5C0F) + ([string][char]0x578B)
    $micro = ([string][char]0x5FAE) + ([string][char]0x578B)
    $industry = ([string][char]0x5DE5) + ([string][char]0x4E1A)
    $employees = ([string][char]0x4ECE) + ([string][char]0x4E1A) + ([string][char]0x4EBA) + ([string][char]0x5458)
    $revenue = ([string][char]0x8425) + ([string][char]0x4E1A) + ([string][char]0x6536) + ([string][char]0x5165)
    $sheet.Range("H1").Value2 = "K"
    $sheet.Range("H2").Value2 = "K70"
    $sheet.Range("H3").Value2 = "K701"
    $sheet.Range("H4").Value2 = "DEFAULT"
    $sheet.Range("I1").Value2 = "letter"
    $sheet.Range("I2").Value2 = "major"
    $sheet.Range("I3").Value2 = "middle"
    $sheet.Range("I4").Value2 = "fallback"
    $sheet.Range("J1").Value2 = "category"
    $sheet.Range("K1").Value2 = "indicator"
    $sheet.Range("L1").Value2 = $large
    $sheet.Range("M1").Value2 = $medium
    $sheet.Range("N1").Value2 = $small
    $sheet.Range("O1").Value2 = $micro
    $sheet.Range("J2").Value2 = $industry
    $sheet.Range("K2").Value2 = $employees
    $sheet.Range("L2").Value2 = "X${ge}1000"
    $sheet.Range("M2").Value2 = "300${le}X${fullLt}1000"
    $sheet.Range("N2").Value2 = "20${le}X${fullLt}300"
    $sheet.Range("O2").Value2 = "X${fullLt}20"
    $sheet.Range("J3").Value2 = $industry
    $sheet.Range("K3").Value2 = $revenue
    $sheet.Range("L3").Value2 = "Y${ge}40000"
    $sheet.Range("M3").Value2 = "2000${le}Y${fullLt}40000"
    $sheet.Range("N3").Value2 = "300${le}Y${fullLt}2000"
    $sheet.Range("O3").Value2 = "Y${fullLt}300"
    $sheet.Range("P1").Value2 = "large corp"
    $sheet.Range("Q1").Value2 = $large
    $sheet.Range("A24").Formula = '=PyPrefixLookup("K7012",H1:H4,I1:I4,"none")'
    $sheet.Range("A25").Formula = '=PyThresholdMatch(750,M2)'
    $sheet.Range("A26").Formula = '=PyThresholdLower(M2)'
    $sheet.Range("A27").Formula = '=PyThresholdUpper(M2)'
    $sheet.Range("A28").Formula = '=PyNormalizeByMap("large corp",P1:P1,Q1:Q1,"none")'
    $sheet.Range("A29").Formula = '=PyClassifyEnterprise(J2,1100,50000,"",J1:O3)'
    $sheet.Range("A30").Formula = '=PyClassifyEnterprise(J2,500,3000,"",J1:O3)'
    $sheet.Range("A31").Formula = '=PyClassifyEnterprise(J2,10,200,"",J1:O3)'
    $sheet.Range("A32").Formula = '=PyPrefixLookup("K7012",H1:H3,I1:I4,"none")'
    $sheet.Range("R1").Value2 = "A"
    $sheet.Range("R2").Value2 = ""
    $sheet.Range("R3").Value2 = "B"
    $sheet.Range("R4").Value2 = "A"
    $sheet.Range("R5").Value2 = "C"
    $sheet.Range("S1").Value2 = 10
    $sheet.Range("S2").Value2 = 30
    $sheet.Range("S3").Value2 = 20
    $sheet.Range("S4").Value2 = 40
    $sheet.Range("S5").Value2 = 5
    $sheet.Range("T1").Value2 = "C3951"
    $sheet.Range("T2").Value2 = "B0610"
    $sheet.Range("T3").Value2 = "C3999"
    $sheet.Range("T4").Value2 = "A0111"
    $sheet.Range("T5").Value2 = "C3951"
    $sheet.Range("A33").Formula = '=PyTextJoin("|",TRUE,R1:R5)'
    $sheet.Range("A34").Formula = '=PyTextBefore("A-B-C","-",2,"none")'
    $sheet.Range("A35").Formula = '=PyTextAfter("A-B-C","-",-1,"none")'
    $sheet.Range("A36").Formula = '=PyTextSplitItem("A|B|C","|",2,"none")'
    $sheet.Range("A37").Formula = '=PyXLookup("B",R1:R5,S1:S5,"none")'
    $sheet.Range("A38").Formula = '=PyMaxIfs(S1:S5,R1:R5,"A")'
    $sheet.Range("A39").Formula = '=PyMinIfs(S1:S5,R1:R5,"<>A")'
    $sheet.Range("A40").Formula = '=PyUniqueRangeJoin(R1:R5,"|")'
    $sheet.Range("A41").Formula = '=PyUniqueRangeItem(R1:R5,2)'
    $sheet.Range("A42").Formula = '=PyFilterJoin(T1:T5,T1:T5,"C*","|",TRUE)'
    $sheet.Range("A43").Formula = '=PySortJoin(S1:S5,"|",TRUE)'
    $sheet.Range("A44").Formula = '=PyNthMatch(S1:S5,R1:R5,"A",2)'
    $sheet.Range("A45").Formula = '=PyCountUnique(R1:R5)'
    $sheet.Range("A46").Formula = '=PyCountExactlyOnce(R1:R5)'
    $sheet.Range("A47").Formula = '=PyRegexTest("C3951-name","^[A-Z][0-9]{4}")'
    $sheet.Range("A48").Formula = '=PyTextContains("Smart Care Platform","care")'
    $sheet.Range("A49").Formula = '=PyTextStartsWith("C3951-name","C39")'
    $sheet.Range("A50").Formula = '=PyTextEndsWith("C3951-name","NAME")'
    $sheet.Range("A51").Formula = '=PyTakeJoin(S1:S5,3,"|")'
    $sheet.Range("A52").Formula = '=PyTakeJoin(S1:S5,-2,"|")'
    $sheet.Range("A53").Formula = '=PyDropJoin(S1:S5,2,"|")'
    $sheet.Range("A54").Formula = '=PyDropJoin(S1:S5,-2,"|")'
    $sheet.Range("A55").Formula = '=PyGroupSumJoin(R1:R5,S1:S5,"|","=")'
    $sheet.Range("A56").Formula = '=PyGroupCountJoin(R1:R5,"|","=")'

    $excel.CalculateFull()

    Assert-Equal $sheet.Range("A1").Value2 "C3951" "Regex group extraction failed."
    Assert-Equal $sheet.Range("A2").Value2 "HTP01|HTP02" "Regex extract-all deduplication failed."
    Assert-Equal $sheet.Range("A3").Value2 "A-X-B-X" "Regex replacement failed."
    Assert-Equal $sheet.Range("A4").Value2 "#PY_REGEX_PATTERN!" "Invalid regex error text failed."
    Assert-Equal $sheet.Range("A5").Value2 "HTP01|HTP02" "Unique join failed."
    Assert-Equal $sheet.Range("A6").Value2 "True" "Contains-any failed."
    Assert-Equal $sheet.Range("A7").Value2 "True" "Contains-all failed."
    Assert-Equal $sheet.Range("A8").Value2 "2" "Distinct count failed."
    Assert-Equal $sheet.Range("A9").Value2 "B|C" "Set intersection failed."
    Assert-Equal $sheet.Range("A10").Value2 "A|C" "Set difference failed."
    Assert-Equal $sheet.Range("A11").Value2 "HTP03" "Lookup join deduplication failed."
    Assert-Equal $sheet.Range("A12").Value2 "#PY_RANGE_SIZE!" "Lookup range-size error failed."
    Assert-Equal $sheet.Range("A13").Value2 "A${separator}B" "Default Chinese delimiter failed."
    Assert-Equal $sheet.Range("A14").Value2 "A${separator}B${separator}C" "List normalization failed."
    Assert-Equal $sheet.Range("A15").Value2 "HTP01${separator}SE002" "Code extraction failed."
    Assert-Equal $sheet.Range("A16").Value2 "care${separator}smart" "Matched-term list failed."
    Assert-Equal $sheet.Range("A17").Value2 "2" "Keyword-group hit count failed."
    Assert-Equal $sheet.Range("A18").Value2 "HTP01${separator}SE02" "Range join failed."
    Assert-Equal $sheet.Range("A19").Value2 "2.5" "Amount-unit conversion failed."
    Assert-Equal $sheet.Range("A20").Value2 "#PY_UNIT!" "Invalid amount unit error failed."
    Assert-Equal $sheet.Range("A21").Value2 "#PY_NUMBER!" "Invalid amount value error failed."
    Assert-Equal $sheet.Range("A22").Value2 "#PY_DELIMITER!" "List-normalization delimiter error failed."
    Assert-Equal $sheet.Range("A23").Value2 "#PY_REGEX_PATTERN!" "Code-extraction regex error failed."
    Assert-Equal $sheet.Range("A24").Value2 "middle" "Longest-prefix lookup failed."
    Assert-Equal $sheet.Range("A25").Value2 "True" "Threshold match failed."
    Assert-Equal $sheet.Range("A26").Value2 "300" "Threshold lower-bound extraction failed."
    Assert-Equal $sheet.Range("A27").Value2 "1000" "Threshold upper-bound extraction failed."
    Assert-Equal $sheet.Range("A28").Value2 $large "Mapped normalization failed."
    Assert-Equal $sheet.Range("A29").Value2 $large "Enterprise large classification failed."
    Assert-Equal $sheet.Range("A30").Value2 $medium "Enterprise medium classification failed."
    Assert-Equal $sheet.Range("A31").Value2 $micro "Enterprise micro classification failed."
    Assert-Equal $sheet.Range("A32").Value2 "#PY_RANGE_SIZE!" "Prefix range-size error failed."
    Assert-Equal $sheet.Range("A33").Value2 "A|B|A|C" "Text join failed."
    Assert-Equal $sheet.Range("A34").Value2 "A-B" "Text-before failed."
    Assert-Equal $sheet.Range("A35").Value2 "C" "Text-after failed."
    Assert-Equal $sheet.Range("A36").Value2 "B" "Text-split item failed."
    Assert-Equal $sheet.Range("A37").Value2 "20" "XLookup compatibility failed."
    Assert-Equal $sheet.Range("A38").Value2 "40" "MaxIfs compatibility failed."
    Assert-Equal $sheet.Range("A39").Value2 "5" "MinIfs compatibility failed."
    Assert-Equal $sheet.Range("A40").Value2 "A|B|C" "Unique-range join failed."
    Assert-Equal $sheet.Range("A41").Value2 "B" "Unique-range item failed."
    Assert-Equal $sheet.Range("A42").Value2 "C3951|C3999" "Filter join wildcard failed."
    Assert-Equal $sheet.Range("A43").Value2 "40|30|20|10|5" "Sort join failed."
    Assert-Equal $sheet.Range("A44").Value2 "40" "Nth match failed."
    Assert-Equal $sheet.Range("A45").Value2 "3" "Unique count failed."
    Assert-Equal $sheet.Range("A46").Value2 "2" "Exactly-once count failed."
    Assert-Equal $sheet.Range("A47").Value2 "True" "Regex-test failed."
    Assert-Equal $sheet.Range("A48").Value2 "True" "Text-contains failed."
    Assert-Equal $sheet.Range("A49").Value2 "True" "Text-starts-with failed."
    Assert-Equal $sheet.Range("A50").Value2 "True" "Text-ends-with failed."
    Assert-Equal $sheet.Range("A51").Value2 "10|30|20" "Take-join positive failed."
    Assert-Equal $sheet.Range("A52").Value2 "40|5" "Take-join negative failed."
    Assert-Equal $sheet.Range("A53").Value2 "20|40|5" "Drop-join positive failed."
    Assert-Equal $sheet.Range("A54").Value2 "10|30|20" "Drop-join negative failed."
    Assert-Equal $sheet.Range("A55").Value2 "A=50|B=20|C=5" "Group-sum join failed."
    Assert-Equal $sheet.Range("A56").Value2 "A=2|B=1|C=1" "Group-count join failed."
}
finally {
    if ($workbook -ne $null) {
        $workbook.Close($false)
    }
    if ($addin -ne $null) {
        $addin.Close($false)
        $addin = $null
        $helpMenuAfterClose = Find-MenuControl $excel.CommandBars.Item("Worksheet menu bar").Controls "PyExcelUdf Help"
        if ($helpMenuAfterClose -ne $null) {
            throw "PyExcelUdf Help menu was not removed after closing the add-in."
        }
    }
    if ($excel -ne $null) {
        $excel.Quit()
    }
    if ($sheet -ne $null) {
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($sheet)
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

Write-Output "PASS: XLAM opened and all UDF formulas calculated correctly."
