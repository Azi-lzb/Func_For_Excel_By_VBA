$ErrorActionPreference = "Stop"

$root = Split-Path -Parent $PSScriptRoot
& (Join-Path $root "tests\Verify-EncodingBridge.ps1")
& (Join-Path $root "tests\Verify-VbaSourceRules.ps1")
& (Join-Path $root "tests\Verify-Xlam.ps1")
& (Join-Path $root "tests\Verify-GuideWorkbook.ps1")

Write-Output "PASS: VBA UDF library regression checks completed."
