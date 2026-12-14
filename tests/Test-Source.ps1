#requires -Version 5.1
param([switch]$PassThru)
Set-StrictMode -Version 3.0
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'Fixture.ps1')

$options = @{
    Functions = 'Assert-WinGetSource','Resolve-PackageId'
    Commands = 'ConvertFrom-Json'
    Methods = 'TrimStart','StartsWith','Equals'
}
. (Get-TestDefinition @options)

$script:passed = 0
function Assert-Rejected([string]$Label, [scriptblock]$Action) {
    try { $null = & $Action }
    catch { $script:passed++; return }
    throw "Accepted an invalid input ($Label)."
}

$source = @{
    Arg        = 'https://cdn.winget.microsoft.com/cache'
    Name       = 'winget'
    Type       = 'Microsoft.PreIndexed.Package'
    Data       = 'Microsoft.Winget.Source_8wekyb3d8bbwe'
    Identifier = 'Microsoft.Winget.Source_8wekyb3d8bbwe'
    Explicit   = $false
    Priority   = 0
    TrustLevel = @('Trusted', 'StoreOrigin')
}
$valid = ConvertTo-Json -InputObject $source -Compress
$null = Assert-WinGetSource -Json $valid
$script:passed++
foreach ($field in 'Arg', 'Name', 'Type', 'Data', 'Identifier') {
    $bad = $source.Clone()
    $bad.Remove($field)
    Assert-Rejected "missing $field" { Assert-WinGetSource -Json (ConvertTo-Json -InputObject $bad) }
    $bad[$field] = $source[$field] + '.invalid'
    Assert-Rejected "different $field" { Assert-WinGetSource -Json (ConvertTo-Json -InputObject $bad) }
    $bad[$field] = @($source[$field])
    Assert-Rejected "array in $field" { Assert-WinGetSource -Json (ConvertTo-Json -InputObject $bad) }
}
foreach ($invalid in '', 'null', '{', '[]', '{}', "[$valid]", "[$valid,$valid]", "$valid$valid",
    $valid.Replace('https://', 'http://'), $valid.Replace('microsoft.com/', 'microsoft.com.invalid/')) {
    Assert-Rejected 'invalid source JSON or address' { Assert-WinGetSource -Json $invalid }
}

$expected = @{
    '7zip'                = '7zip.7zip'
    'Notepad++'           = 'Notepad++.Notepad++'
    'PowerShell'          = 'Microsoft.PowerShell'
    'Notepad++.Notepad++' = 'Notepad++.Notepad++'
    '7zip.7zip'           = '7zip.7zip'
    'VideoLAN.VLC'        = 'VideoLAN.VLC'
    'Git.Git'             = 'Git.Git'
    'Acme.My-App_2.X64'   = 'Acme.My-App_2.X64'
}
foreach ($key in $expected.Keys) {
    $result = @(Resolve-PackageId -Name $key)
    if ($result.Count -ne 1 -or $result[0] -cne $expected[$key]) { throw "Wrong ID for $key." }
    $script:passed++
}
foreach ($invalid in '', 'single', '.Vendor.App', 'Vendor.App.', 'Vendor..App', '--fake.arg',
    'Vendor.*', 'Vendor.App --force', 'Vendor.App|foo', 'Vendor.App;foo', 'Vendor.App"foo',
    'Vendor.App&foo', 'Vendor.App$(foo)', "Vendor.App'foo", "Vendor.App`nfoo", 'https://sample.invalid/x',
    'C:\file.yaml', 'Vendor.App/other', ('A.' + ('B' * 128))) {
    Assert-Rejected 'unsafe or malformed package ID' { Resolve-PackageId -Name $invalid }
}

if ($PassThru) { return $script:passed }
Write-Output "Passed $script:passed offline WinGet source and package ID checks."
