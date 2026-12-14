#requires -Version 5.1
param([switch]$PassThru)
Set-StrictMode -Version 3.0
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'Fixture.ps1')

$options = @{
    Functions = 'Install-SelectedPackage'
    Commands = 'Get-VerifiedWinGet','Get-SimulatedReport','Write-Note','Read-Answer','Invoke-CatalogCommand'
    Methods = 'Trim'
    Substitute = @{ '& $exe show' = 'Get-SimulatedReport show' }
}
. (Get-TestDefinition @options)

function Get-VerifiedWinGet {
    $script:verified++
    if ($script:verified -eq 2 -and $script:scenario -eq 'changed') { throw 'Mock source changed.' }
    return 'mock-catalog'
}
function Get-SimulatedReport {
    $script:query = $args -join ' '
    $script:LASTEXITCODE = $script:rc
    return $script:meta
}
function Invoke-CatalogCommand($Executable,$Arguments) {
    if ($Executable -cne 'mock-catalog') { throw 'Unexpected executable.' }
    $script:commands.Add(($Arguments -join ' '))
    $script:catalogExit = 0
}
function Read-Answer($Question) {
    $script:prompts.Add($Question)
    return $script:reply
}
function Write-Note($Text) {}

# These are example version strings, never queries for a current release.
$packages = @{
    '7zip.7zip' = '26.06'
    'Notepad++.Notepad++' = '8.9.9.1'
    'Microsoft.PowerShell' = '7.7.1.0'
    'VideoLAN.VLC' = '3.0.21'
}
$script:passed = 0
foreach ($action in 'install','upgrade') {
    foreach ($packageId in $packages.Keys) {
        $ver = $packages[$packageId]
        foreach ($script:scenario in 'valid','reject','wrong-id','empty','bad-version','failed','changed') {
            $script:commands = [Collections.Generic.List[string]]::new()
            $script:prompts = [Collections.Generic.List[string]]::new()
            $script:verified = 0
            $script:reply = $packageId
            $script:rc = 0
            $script:meta = @("Found [$packageId]","Version: $ver","Publisher: Test")
            $script:query = ''
            switch ($script:scenario) {
                'reject'      { $script:reply = '' }
                'wrong-id'    { $script:reply = 'Example.Other' }
                'empty'       { $script:meta = @() }
                'bad-version' { $script:meta = @('Version: 1.0 --force') }
                'failed'      { $script:rc = -1 }
            }
            $reason = ''
            try { Install-SelectedPackage -Id $packageId -UpgradeOnly:($action -eq 'upgrade') }
            catch { $reason = $_.Exception.Message }

            $label = "$action $packageId $script:scenario"
            $review = "show --id $packageId --exact --source winget --disable-interactivity --output-locale en-US"
            if ($script:query -cne $review) { throw "$label used an unexpected preview query." }
            $invalid = $script:scenario -in 'empty','bad-version','failed'
            $recheck = $script:scenario -in 'valid','changed'
            if ($script:verified -ne (1 + [int]$recheck)) { throw "$label source verification count." }
            if ($script:prompts.Count -ne [int](!$invalid)) { throw "$label confirmation count." }
            if (!$invalid -and !$script:prompts[0].Contains("$packageId to $action version $ver")) {
                throw "$label did not identify the exact action and version before confirmation."
            }
            if ($invalid -and $reason -notmatch 'verify the version') { throw "$label failed to reject bad metadata." }
            if ($script:scenario -eq 'changed' -and $reason -notmatch 'Mock source changed') { throw "$label failed to reject a changed source." }
            if ($script:scenario -in 'valid','reject','wrong-id' -and $reason) { throw "$label failed with $reason" }
            $expected = if ($script:scenario -eq 'valid') {
                "$action --id $packageId --exact --source winget --version $ver"
            } else { '' }
            if (($script:commands -join ',') -cne $expected) { throw "$label command mismatch." }
            $script:passed++
        }
    }
}
if ($PassThru) { return $script:passed }
Write-Output "Passed $script:passed offline WinGet version and confirmation checks."
