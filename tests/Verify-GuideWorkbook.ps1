$ErrorActionPreference = "Stop"

$root = Split-Path -Parent $PSScriptRoot

function From-CodePoints {
    param([string]$Codes)

    $result = ""
    foreach ($code in $Codes.Split(",")) {
        $result += [char][Convert]::ToInt32($code, 16)
    }
    return $result
}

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

$usageGuide = From-CodePoints "4F7F,7528,8BF4,660E"
$catalogSheet = From-CodePoints "51FD,6570,76EE,5F55"
$regexSheet = From-CodePoints "6B63,5219,793A,4F8B"
$textSheet = From-CodePoints "6587,672C,793A,4F8B"
$setSheet = From-CodePoints "96C6,5408,793A,4F8B"
$lookupSheet = From-CodePoints "67E5,627E,793A,4F8B"
$utilitySheet = From-CodePoints "901A,7528,793A,4F8B"
$enterpriseSheet = From-CodePoints "4F01,4E1A,89C4,6A21,793A,4F8B"
$modernSheet = From-CodePoints "73B0,4EE3,51FD,6570,793A,4F8B"
$parameterSheet = From-CodePoints "53C2,6570,8BF4,660E"
$installSheet = From-CodePoints "5B89,88C5,8BF4,660E"
$guideTitle = "PyExcelUdf " + (From-CodePoints "51FD,6570,4F7F,7528,6307,5357")
$regexTitle = From-CodePoints "6B63,5219,51FD,6570,793A,4F8B"
$utilityTitle = From-CodePoints "901A,7528,51FD,6570,793A,4F8B"
$enterpriseTitle = From-CodePoints "4F01,4E1A,89C4,6A21,914D,7F6E,9A71,52A8,793A,4F8B"
$modernTitle = "Excel 2010 " + (From-CodePoints "73B0,4EE3,51FD,6570,517C,5BB9,793A,4F8B")
$parameterTitle = "PyExcelUdf " + (From-CodePoints "53C2,6570,8BF4,660E")
$installTitle = From-CodePoints "5B89,88C5,4E0E,4F7F,7528"
$guidePath = Join-Path $root ("dist\PyExcelUdf" + $usageGuide + ".xlsx")
$addinPath = Join-Path $root "dist\PyExcelUdf.xlam"

if (-not (Test-Path -LiteralPath $guidePath)) {
    throw "Missing guide workbook: $guidePath"
}

$excel = $null
$addin = $null
$workbook = $null

try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $addin = $excel.Workbooks.Open($addinPath)
    $workbook = $excel.Workbooks.Open($guidePath)
    $excel.CalculateFull()

    $sheetNames = @()
    foreach ($sheet in $workbook.Worksheets) {
        $sheetNames += $sheet.Name
    }
    Assert-Equal ($sheetNames -join "|") "$catalogSheet|$regexSheet|$textSheet|$setSheet|$lookupSheet|$utilitySheet|$enterpriseSheet|$modernSheet|$parameterSheet|$installSheet" "Guide sheet inventory failed."
    Assert-Equal $workbook.Worksheets.Item($catalogSheet).Range("A1").Value2 $guideTitle "Guide title failed."
    Assert-Equal $workbook.Worksheets.Item($catalogSheet).Range("B5").Value2 "PyRegexExtract" "Function catalog failed."
    Assert-Equal $workbook.Worksheets.Item($regexSheet).Range("A1").Value2 $regexTitle "Regex example sheet failed."
    Assert-Equal $workbook.Worksheets.Item($utilitySheet).Range("A1").Value2 $utilityTitle "Utility example sheet failed."
    Assert-Equal $workbook.Worksheets.Item($enterpriseSheet).Range("A1").Value2 $enterpriseTitle "Enterprise example sheet failed."
    Assert-Equal $workbook.Worksheets.Item($modernSheet).Range("A1").Value2 $modernTitle "Modern example sheet failed."
    Assert-Equal $workbook.Worksheets.Item($parameterSheet).Range("A1").Value2 $parameterTitle "Parameter guide sheet failed."
    Assert-Equal $workbook.Worksheets.Item($installSheet).Range("A1").Value2 $installTitle "Install sheet failed."
    $separator = [string][char]0x3001
    Assert-Equal $workbook.Worksheets.Item($regexSheet).Range("F5").Value2 "C3951" "Regex guide formula failed."
    Assert-Equal $workbook.Worksheets.Item($regexSheet).Range("F6").Value2 "HTP01${separator}HTP02" "Regex extract-all guide formula failed."
    Assert-Equal $workbook.Worksheets.Item($textSheet).Range("E5").Value2 "HTP01${separator}HTP02" "Text guide formula failed."
    Assert-Equal $workbook.Worksheets.Item($setSheet).Range("E7").Value2 "HTP99" "Set guide formula failed."
    Assert-Equal $workbook.Worksheets.Item($lookupSheet).Range("F5").Value2 "HTP03${separator}SE01" "Lookup guide formula failed."
    Assert-Equal $workbook.Worksheets.Item($utilitySheet).Range("F5").Value2 "HTP01${separator}HTP02${separator}SE01" "List-normalization guide formula failed."
    Assert-Equal $workbook.Worksheets.Item($utilitySheet).Range("F6").Value2 "HTP01${separator}SE002" "Code-extraction guide formula failed."
    Assert-Equal $workbook.Worksheets.Item($utilitySheet).Range("F7").Value2 ((From-CodePoints "517B,8001") + $separator + (From-CodePoints "62A4,7406")) "Matched-term guide formula failed."
    Assert-Equal $workbook.Worksheets.Item($utilitySheet).Range("F8").Value2 "2" "Keyword-group guide formula failed."
    Assert-Equal $workbook.Worksheets.Item($utilitySheet).Range("F9").Value2 "HTP01${separator}SE02" "Range-join guide formula failed."
    Assert-Equal $workbook.Worksheets.Item($utilitySheet).Range("F10").Value2 "2.5" "Amount-unit guide formula failed."
    Assert-Equal $workbook.Worksheets.Item($enterpriseSheet).Range("F6").Value2 (From-CodePoints "5DE5,4E1A") "Prefix lookup guide formula failed."
    Assert-Equal $workbook.Worksheets.Item($enterpriseSheet).Range("F18").Value2 (From-CodePoints "5927,578B") "Enterprise large guide formula failed."
    Assert-Equal $workbook.Worksheets.Item($enterpriseSheet).Range("F19").Value2 (From-CodePoints "4E2D,578B") "Enterprise medium guide formula failed."
    Assert-Equal $workbook.Worksheets.Item($enterpriseSheet).Range("F20").Value2 (From-CodePoints "5FAE,578B") "Enterprise micro guide formula failed."
    Assert-Equal $workbook.Worksheets.Item($modernSheet).Range("E13").Value2 "A|B|A|C" "Text-join guide formula failed."
    Assert-Equal $workbook.Worksheets.Item($modernSheet).Range("E18").Value2 "40" "MaxIfs guide formula failed."
    Assert-Equal $workbook.Worksheets.Item($modernSheet).Range("E22").Value2 "C3951|C3999" "Filter-join guide formula failed."
    Assert-Equal $workbook.Worksheets.Item($modernSheet).Range("E24").Value2 "40" "Nth-match guide formula failed."
    Assert-Equal $workbook.Worksheets.Item($modernSheet).Range("E27").Value2 "True" "Regex-test guide formula failed."
    Assert-Equal $workbook.Worksheets.Item($modernSheet).Range("E31").Value2 "10|30|20" "Take-join guide formula failed."
    Assert-Equal $workbook.Worksheets.Item($modernSheet).Range("E32").Value2 "10|30|20" "Drop-join guide formula failed."
    Assert-Equal $workbook.Worksheets.Item($modernSheet).Range("E33").Value2 "A=50|B=20|C=5" "Group-sum guide formula failed."
    Assert-Equal $workbook.Worksheets.Item($modernSheet).Range("E34").Value2 "A=2|B=1|C=1" "Group-count guide formula failed."
    Assert-Equal $workbook.Worksheets.Item($regexSheet).Range("F8").Value2 "c3951" "Regex ignore-case TRUE guide formula failed."
    Assert-Equal $workbook.Worksheets.Item($regexSheet).Range("F9").Value2 "" "Regex ignore-case FALSE guide formula failed."
    Assert-Equal $workbook.Worksheets.Item($parameterSheet).Range("C5").Value2 "ignoreCase" "Common parameter guide failed."
    Assert-Equal $workbook.Worksheets.Item($parameterSheet).Range("F5").Value2 (From-CodePoints "0054,0052,0055,0045,0020,8868,793A,5FFD,7565,82F1,6587,5B57,6BCD,5927,5C0F,5199,FF0C,0046,0041,004C,0053,0045,0020,8868,793A,533A,5206,5927,5C0F,5199") "ignoreCase description failed."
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

Write-Output "PASS: Guide workbook contains the expected sheets and catalog."
