$ErrorActionPreference = "Stop"

$root = Split-Path -Parent $PSScriptRoot
$utf8 = New-Object System.Text.UTF8Encoding($false, $true)
$gbk = [System.Text.Encoding]::GetEncoding(
    936,
    [System.Text.EncoderFallback]::ExceptionFallback,
    [System.Text.DecoderFallback]::ExceptionFallback
)

$pairs = @(
    @("bootstrap\vbaSync_utf8.txt", "bootstrap\vbaSync.bas"),
    @("VBA_Export\Modules\modPyRegex_utf8.txt", "VBA_Export\Modules\modPyRegex.bas"),
    @("VBA_Export\Modules\modPyText_utf8.txt", "VBA_Export\Modules\modPyText.bas"),
    @("VBA_Export\Modules\modPySet_utf8.txt", "VBA_Export\Modules\modPySet.bas"),
    @("VBA_Export\Modules\modPyLookup_utf8.txt", "VBA_Export\Modules\modPyLookup.bas"),
    @("VBA_Export\Modules\modPyUtility_utf8.txt", "VBA_Export\Modules\modPyUtility.bas"),
    @("VBA_Export\Modules\modPyEnterprise_utf8.txt", "VBA_Export\Modules\modPyEnterprise.bas"),
    @("VBA_Export\Modules\modPyModernCompat_utf8.txt", "VBA_Export\Modules\modPyModernCompat.bas"),
    @("VBA_Export\Modules\modPyHelp_utf8.txt", "VBA_Export\Modules\modPyHelp.bas"),
    @("VBA_Export\Documents\ThisWorkbook_utf8.txt", "VBA_Export\Documents\ThisWorkbook.cls")
)

function Normalize-Newlines {
    param([string]$Text)

    return ($Text -replace "`r`n", "`n") -replace "`r", "`n"
}

foreach ($pair in $pairs) {
    $sourcePath = Join-Path $root $pair[0]
    $generatedPath = Join-Path $root $pair[1]

    if (-not (Test-Path -LiteralPath $sourcePath)) {
        throw "Missing UTF-8 source: $($pair[0])"
    }
    if (-not (Test-Path -LiteralPath $generatedPath)) {
        throw "Missing generated GBK module: $($pair[1]). Run python convert.py."
    }

    $sourceText = $utf8.GetString([System.IO.File]::ReadAllBytes($sourcePath))
    $generatedText = $gbk.GetString([System.IO.File]::ReadAllBytes($generatedPath))

    if ((Normalize-Newlines $sourceText) -cne (Normalize-Newlines $generatedText)) {
        throw "Encoding bridge mismatch: $($pair[0]) -> $($pair[1]). Run python convert.py."
    }
}

Write-Output "PASS: UTF-8 to GBK bridge content matches."
