$ErrorActionPreference = "Stop"

$root = Split-Path -Parent $PSScriptRoot
$distPath = Join-Path $root "dist"
$addinPath = Join-Path $distPath "PyExcelUdf.xlam"
$thisWorkbookPath = Join-Path $root "VBA_Export\Documents\ThisWorkbook.cls"
$modulePaths = @(
    (Join-Path $root "VBA_Export\Modules\modPyRegex.bas"),
    (Join-Path $root "VBA_Export\Modules\modPyText.bas"),
    (Join-Path $root "VBA_Export\Modules\modPySet.bas"),
    (Join-Path $root "VBA_Export\Modules\modPyLookup.bas"),
    (Join-Path $root "VBA_Export\Modules\modPyUtility.bas"),
    (Join-Path $root "VBA_Export\Modules\modPyEnterprise.bas"),
    (Join-Path $root "VBA_Export\Modules\modPyModernCompat.bas"),
    (Join-Path $root "VBA_Export\Modules\modPyHelp.bas")
)

foreach ($modulePath in $modulePaths) {
    if (-not (Test-Path -LiteralPath $modulePath)) {
        throw "Missing generated BAS module: $modulePath. Run python convert.py."
    }
}
if (-not (Test-Path -LiteralPath $thisWorkbookPath)) {
    throw "Missing generated ThisWorkbook source: $thisWorkbookPath. Run python scripts\convert.py."
}

[void][System.IO.Directory]::CreateDirectory($distPath)
if (Test-Path -LiteralPath $addinPath) {
    Remove-Item -LiteralPath $addinPath -Force
}

$excel = $null
$workbook = $null

try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $workbook = $excel.Workbooks.Add()

    try {
        $vbProject = $workbook.VBProject
    }
    catch {
        throw "Cannot access Excel VBProject. Enable File -> Options -> Trust Center -> Macro Settings -> Trust access to the VBA project object model, then rerun Build-Xlam.ps1."
    }

    foreach ($modulePath in $modulePaths) {
        [void]$vbProject.VBComponents.Import($modulePath)
    }

    $gbk = [System.Text.Encoding]::GetEncoding(936)
    $thisWorkbookCode = $gbk.GetString([System.IO.File]::ReadAllBytes($thisWorkbookPath))
    $thisWorkbookComponent = $vbProject.VBComponents.Item("ThisWorkbook")
    $thisWorkbookModule = $thisWorkbookComponent.CodeModule
    if ($thisWorkbookModule.CountOfLines -gt 0) {
        $thisWorkbookModule.DeleteLines(1, $thisWorkbookModule.CountOfLines)
    }
    $thisWorkbookModule.AddFromString($thisWorkbookCode)

    $workbook.IsAddin = $true
    $workbook.SaveAs($addinPath, 55)
}
finally {
    if ($workbook -ne $null) {
        $workbook.Close($false)
    }
    if ($excel -ne $null) {
        $excel.Quit()
    }
    if ($workbook -ne $null) {
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($workbook)
    }
    if ($excel -ne $null) {
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}

Write-Output "PASS: Built $addinPath"
