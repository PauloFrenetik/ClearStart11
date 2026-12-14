#requires -Version 5.1
# Run from any directory using powershell.exe -NoProfile -File .\tests\Run-Tests.ps1
Set-StrictMode -Version 3.0
$ErrorActionPreference = 'Stop'
$total = 0
foreach ($suite in 'Source','Pin','Upgrade','AppRemoval','Undo','Power','OfficeMedia','UiWorker') {
    $count = & (Join-Path $PSScriptRoot "Test-$suite.ps1") -PassThru
    if ($count -isnot [int] -or $count -lt 1) { throw "$suite did not return a valid test count." }
    Write-Output ("  {0,-16} {1,4} passed" -f $suite,$count)
    $total += $count
}
Write-Output "ClearStart 11 passed $total offline checks."
