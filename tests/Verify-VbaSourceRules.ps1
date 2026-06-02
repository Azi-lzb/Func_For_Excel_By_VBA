$ErrorActionPreference = "Stop"

$root = Split-Path -Parent $PSScriptRoot
$moduleNames = @("modPyRegex", "modPyText", "modPySet", "modPyLookup", "modPyUtility", "modPyEnterprise", "modPyModernCompat", "modPyHelp")
$thisWorkbookPath = Join-Path $root "VBA_Export\Documents\ThisWorkbook_utf8.txt"
$requiredFunctions = @(
    "PyRegexExtract",
    "PyRegexExtractAll",
    "PyRegexReplace",
    "PyUniqueJoin",
    "PyContainsAny",
    "PyContainsAll",
    "PyDistinctCount",
    "PySetIntersection",
    "PySetDifference",
    "PyLookupJoin",
    "PyNormalizeList",
    "PyExtractCodes",
    "PyMatchTerms",
    "PyGroupMatchCount",
    "PyJoinRange",
    "PyConvertAmountUnit",
    "PyPrefixLookup",
    "PyThresholdMatch",
    "PyThresholdLower",
    "PyThresholdUpper",
    "PyNormalizeByMap",
    "PyClassifyEnterprise",
    "PyTextJoin",
    "PyTextBefore",
    "PyTextAfter",
    "PyTextSplitItem",
    "PyXLookup",
    "PyMaxIfs",
    "PyMinIfs",
    "PyUniqueRangeJoin",
    "PyUniqueRangeItem",
    "PyFilterJoin",
    "PySortJoin",
    "PyNthMatch",
    "PyCountUnique",
    "PyCountExactlyOnce",
    "PyRegexTest",
    "PyTextContains",
    "PyTextStartsWith",
    "PyTextEndsWith",
    "PyTakeJoin",
    "PyDropJoin",
    "PyGroupSumJoin",
    "PyGroupCountJoin"
)

function Remove-VbaStringsAndComments {
    param([string]$Line)

    $result = New-Object System.Text.StringBuilder
    $inString = $false
    for ($i = 0; $i -lt $Line.Length; $i++) {
        $char = $Line[$i]
        if ($char -eq '"') {
            if ($inString -and $i + 1 -lt $Line.Length -and $Line[$i + 1] -eq '"') {
                $i++
                continue
            }
            $inString = -not $inString
            continue
        }
        if (-not $inString -and $char -eq "'") {
            break
        }
        if (-not $inString) {
            [void]$result.Append($char)
        }
    }
    return $result.ToString()
}

function Test-VbaSourceRules {
    param([string]$Path)

    foreach ($line in Get-Content -Encoding UTF8 $Path) {
        $code = (Remove-VbaStringsAndComments $line).Trim()
        if ($code -eq "") {
            continue
        }
        if ($code -match '^[A-Za-z_][A-Za-z0-9_]*:$') {
            continue
        }
        $withoutNamedArguments = $code -replace ':=', ''
        if ($withoutNamedArguments -match ':') {
            throw "Prohibited colon statement: $Path -> $line"
        }
        if ($code -match '\bIf\b.+\bThen\s+\S') {
            throw "Prohibited single-line If: $Path -> $line"
        }
    }
}

$allSource = ""
foreach ($moduleName in $moduleNames) {
    $path = Join-Path $root "VBA_Export\Modules\${moduleName}_utf8.txt"
    if (-not (Test-Path -LiteralPath $path)) {
        throw "Missing UTF-8 source: $path"
    }
    $allSource += Get-Content -Raw -Encoding UTF8 $path
    Test-VbaSourceRules $path
}

foreach ($functionName in $requiredFunctions) {
    if ($allSource -notmatch "Public Function $functionName\b") {
        throw "Missing public UDF: $functionName"
    }
}

if (-not (Test-Path -LiteralPath $thisWorkbookPath)) {
    throw "Missing UTF-8 source: $thisWorkbookPath"
}

$thisWorkbookSource = Get-Content -Raw -Encoding UTF8 $thisWorkbookPath
Test-VbaSourceRules $thisWorkbookPath
if ($thisWorkbookSource -notmatch 'Private Sub Workbook_Open\(\)') {
    throw "Missing Workbook_Open menu bootstrap."
}
if ($thisWorkbookSource -notmatch 'Private Sub Workbook_BeforeClose\(Cancel As Boolean\)') {
    throw "Missing Workbook_BeforeClose menu cleanup."
}
if ($thisWorkbookSource -notmatch 'Application\.CommandBars\("Worksheet menu bar"\)\.Reset') {
    throw "Menu lifecycle must reset Worksheet menu bar."
}
if ($thisWorkbookSource -notmatch 'PyExcelUdf Help') {
    throw "Missing PyExcelUdf help-menu caption."
}
if ($thisWorkbookSource -notmatch 'modPyHelp\.') {
    throw "Menu callbacks must target the modPyHelp standard-module bridge."
}

Write-Output "PASS: VBA source rules and public UDF inventory verified."
