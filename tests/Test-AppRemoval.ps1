#requires -Version 5.1
param([switch]$PassThru)
Set-StrictMode -Version 3.0
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'Fixture.ps1')

$appxReady = $true
$options = @{
    Functions = 'Get-StorePackage','Invoke-AppRemoval'
    Commands = 'Get-FakePackage','Remove-FakePackage','Get-StorePackage','Write-Note'
    Substitute = @{
        'Appx\Get-AppxPackage' = 'Get-FakePackage'
        'Appx\Remove-AppxPackage' = 'Remove-FakePackage'
    }
}
. (Get-TestDefinition @options)

$news = [pscustomobject]@{
    Id = 'News'; Label = 'MSN News'; Name = 'Microsoft.BingNews'
    Family = 'Microsoft.BingNews_8wekyb3d8bbwe'
}
$expected = 'Microsoft.BingNews_1.2.3.4_x64__8wekyb3d8bbwe'
function Reset-FakeStore([string]$Fault = '') {
    $script:state = [pscustomobject]@{
        Package = [pscustomobject]@{
            Name = $news.Name; PackageFamilyName = $news.Family; PackageFullName = $script:expected
            NonRemovable = $false; IsFramework = $false; IsResourcePackage = $false
            IsDevelopmentMode = $false; SignatureKind = 'Store'; Status = 'Ok'
        }
        Fault = $Fault; Reads = 0
        Removals = [Collections.Generic.List[string]]::new()
        Notes = [Collections.Generic.List[string]]::new()
    }
}
function Write-Note([string]$Text) { $script:state.Notes.Add($Text) }
function Get-FakePackage {
    [CmdletBinding(PositionalBinding=$false)]
    param([string]$Name, [string]$PackageTypeFilter)
    if ($Name -cne $news.Name -or $PackageTypeFilter -cne 'Main' -or
        $PSBoundParameters['ErrorAction'] -ne 'Stop') { throw 'Unexpected query parameters.' }
    $script:state.Reads++
    if ($state.Fault -eq 'Duplicate') { $state.Package }
    if ($state.Reads -eq 2) {
        switch ($state.Fault) {
            'Updated' { $state.Package.PackageFullName = $script:expected.Replace('1.2.3.4', '2.0.0.0') }
            'Gone' { $state.Package = $null }
            'Protected' { $state.Package.NonRemovable = $true }
        }
    }
    if ($null -ne $state.Package) { $state.Package }
}
function Remove-FakePackage {
    [CmdletBinding(PositionalBinding=$false)]
    param([string]$Package)
    $script:state.Removals.Add($Package)
    if ($Package -cne $script:expected -or $state.Reads -ne 2 -or
        $PSBoundParameters['ErrorAction'] -ne 'Stop') { throw 'Unexpected removal parameters or sequence.' }
    if ($state.Fault -eq 'Denied') { throw 'Simulated access denied.' }
    if ($state.Fault -ne 'StillRegistered') { $state.Package = $null }
}

$script:passed = 0
function Test-RemovalCase {
    param([string]$Label, [int]$Reads, [int]$Writes, [string]$ExpectedError = '', [switch]$Preview)
    $message = ''
    try { Invoke-AppRemoval -Item $news -Commit:(-not $Preview) }
    catch { $message = $_.Exception.Message }
    if (($ExpectedError -and -not $message.StartsWith($ExpectedError)) -or
        (-not $ExpectedError -and $message) -or $state.Reads -ne $Reads -or $state.Removals.Count -ne $Writes) {
        throw "Failed $Label. Reads=$($state.Reads), removals=$($state.Removals.Count), error=$message"
    }
    if ($Writes -eq 1 -and $state.Removals[0] -cne $expected) { throw "Wrong package for $Label." }
    if ($message -and ($state.Notes -match 'Removed for this user')) { throw "Reported success on failure for $Label." }
    $script:passed++
}

Reset-FakeStore
Test-RemovalCase 'preview' 1 0 -Preview
if ($state.Notes[0] -notlike "*$expected*" -or $null -eq $state.Package) { throw 'Preview missing or mutated.' }
Reset-FakeStore
$state.Package = $null
Test-RemovalCase 'not installed' 1 0
Reset-FakeStore 'Duplicate'
Test-RemovalCase 'ambiguous' 1 0 'More than one'
$badFields = @{
    Name = 'Microsoft.BingWeather'; PackageFamilyName = 'Microsoft.BingNews_wrongpublisher'
    NonRemovable = $true; IsFramework = $true; IsResourcePackage = $true
    IsDevelopmentMode = $true; SignatureKind = 'System'; Status = 'Modified'
}
foreach ($field in $badFields.Keys) {
    Reset-FakeStore
    $state.Package.$field = $badFields[$field]
    Test-RemovalCase $field 1 0 'Protected'
}
foreach ($fault in 'Updated','Gone') {
    Reset-FakeStore $fault
    Test-RemovalCase $fault 2 0 'Package changed'
}
Reset-FakeStore 'Protected'
Test-RemovalCase 'protection changed' 2 0 'Protected'
Reset-FakeStore 'Denied'
Test-RemovalCase 'failed removal' 2 1 'Simulated access denied'
Reset-FakeStore 'StillRegistered'
Test-RemovalCase 'verification failed' 3 1 'Package is still registered'
Reset-FakeStore
Test-RemovalCase 'successful removal' 3 1
if ($null -ne $state.Package -or -not ($state.Notes -match 'Removed for this user')) { throw 'Removal was not verified.' }
Reset-FakeStore
$approved = Invoke-AppRemoval -Item $news -PassThru
if ($approved -cne $expected) { throw 'Preview identity missing.' }
$state.Package.PackageFullName = $expected.Replace('1.2.3.4','2.1.0.0')
$message=''
try { Invoke-AppRemoval -Item $news -Commit -Expected $approved } catch { $message=$_.Exception.Message }
if ($message -notmatch 'changed after review' -or $state.Removals.Count) { throw 'Updated after preview not blocked.' }
$script:passed++

if ($PassThru) { return $script:passed }
Write-Output "Passed $script:passed offline app removal checks."
