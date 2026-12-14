#requires -Version 5.1
param([switch]$PassThru)
Set-StrictMode -Version 3.0
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'Fixture.ps1')

$options = @{
    Functions = 'Invoke-AppUpgrade'
    Commands = 'Resolve-PackageId','Get-VerifiedWinGet','Get-SimulatedList','Write-Note',
               'Install-SelectedPackage','Read-Answer','Invoke-CatalogCommand'
    Methods = 'Trim','TrimEnd','Equals'
    Substitute = @{ '& $exe @listArgs' = 'Get-SimulatedList @listArgs' }
}
. (Get-TestDefinition @options)

function Write-Note($Text) { $script:notes.Add([string]$Text) }
function Read-Answer($Question) { $script:prompts++; return $script:response }
function Get-VerifiedWinGet {
    $script:verified++
    if ($script:verified -eq $script:reject) { throw 'Mock rejected source.' }
    return 'Get-SimulatedList'
}
function Resolve-PackageId($Name) {
    if ($Name -eq '7zip') { return '7zip.7zip' }
    if ($Name -ceq 'VideoLAN.VLC') { return $Name }
    throw 'Mock invalid ID.'
}
function Get-SimulatedList {
    $script:queries.Add(($args -join ' '))
    if ($script:queries.Count -eq 1) {
        $script:LASTEXITCODE = $script:firstExit
        return $script:first
    }
    $script:LASTEXITCODE = $script:secondExit
    return $script:second
}
function Invoke-CatalogCommand($Executable,$Arguments) {
    $script:commands.Add(($Arguments -join ' '))
    if ($Executable -ne 'Get-SimulatedList') { throw 'Unapproved executable.' }
    $script:catalogExit=$script:bulkExit
}
function Install-SelectedPackage([string]$Id,[switch]$UpgradeOnly) {
    if (!$UpgradeOnly) { throw 'Installation instead of upgrade.' }
    $script:commands.Add("upgrade-id $Id")
}
$script:table = @('Name          Id             Version    Available','--------------------------------------------------','7-Zip         7zip.7zip      25.0       26.0','1 upgrades available.')
$script:base = 'list --upgrade-available --source winget --disable-interactivity --output-locale en-US'
$script:bulk = 'upgrade --all --source winget'
$script:passed = 0

function Test-Case([string]$Label,[string]$Choice='All',[bool]$Commit=$true,[scriptblock]$Prepare={},[int]$Queries=1,[int]$Prompts=0,[string]$Command='',[string]$Message='',[string]$Failure='') {
    $script:notes = [Collections.Generic.List[string]]::new()
    $script:queries = [Collections.Generic.List[string]]::new()
    $script:commands = [Collections.Generic.List[string]]::new()
    $script:verified=0; $script:reject=-1; $script:prompts=0
    $script:response='UPGRADE ALL'
    $script:first=$script:table.Clone(); $script:second=$script:table.Clone()
    $script:firstExit=0; $script:secondExit=0; $script:bulkExit=0
    & $Prepare
    $why=''
    try { Invoke-AppUpgrade -Choice $Choice -Commit:$Commit }
    catch { $why=$_.Exception.Message }
    if (($Failure -and $why -notmatch $Failure) -or (!$Failure -and $why)) { throw "$Label unexpected error [$why]" }
    if ($Message -and ($script:notes -join ' ') -notmatch $Message) { throw "$Label missing note $Message" }
    if ($script:queries.Count -ne $Queries -or $script:prompts -ne $Prompts -or ($script:commands -join ',') -cne $Command) {
        throw "$Label incorrect actions. Queries $($script:queries.Count), prompts $script:prompts, commands $script:commands, notes $script:notes"
    }
    $expected=$script:base
    if ($Choice -ieq '7zip') { $expected+=' --id 7zip.7zip --exact' }
    if ($Choice -ceq 'VideoLAN.VLC') { $expected+=' --id VideoLAN.VLC --exact' }
    foreach ($query in $script:queries) { if ($query -cne $expected) { throw "$Label unexpected query $query" } }
    if ($script:verified -ne $Queries + [int]($script:reject -gt 0)) {throw "$Label verification calls $script:verified"}
    $script:passed++
}

Test-Case 'List' -Choice 'List' -Message 'Preview only'
Test-Case 'Dry run' -Commit $false -Message 'Preview only'
Test-Case 'No apps found' -Prepare { $script:firstExit=-1978335212 } -Message 'No applicable'
Test-Case 'No updates' -Prepare { $script:firstExit=-1978335189 } -Message 'No applicable'
Test-Case 'Summary alone' -Prepare { $script:first=@('No packages need an update.') } -Message 'No eligible'
Test-Case 'Empty response' -Prepare { $script:first=@() } -Message 'No eligible'
Test-Case 'Missing table rows' -Prepare { $script:first=$script:table[0..1] } -Message 'No eligible'
Test-Case 'Pinned only' -Prepare { $script:first=@('The following packages have an upgrade available, but require explicit targeting for upgrade:')+$script:first } -Message 'No eligible'
Test-Case 'List failure' -Prepare { $script:firstExit=-1 } -Failure 'list failed'
Test-Case 'Bad source' -Prepare { $script:reject=1 } -Failure 'rejected' -Queries 0
Test-Case 'Invalid ID' -Choice '--all' -Failure 'invalid ID' -Queries 0
Test-Case 'ID preview' -Choice '7zip' -Commit $false -Message 'Preview only'
Test-Case 'ID alias upgrade' -Choice '7zip' -Command 'upgrade-id 7zip.7zip'
Test-Case 'Full ID upgrade' -Choice 'VideoLAN.VLC' -Prepare { $script:first[2]='VLC       VideoLAN.VLC         1.0      2.0' } -Command 'upgrade-id VideoLAN.VLC'
Test-Case 'Not installed' -Choice 'VideoLAN.VLC' -Prepare { $script:firstExit=-1978335212 } -Message 'No applicable'
Test-Case 'ID current' -Choice '7zip' -Prepare { $script:first=@('No available upgrade found.') } -Message 'No eligible'
Test-Case 'Lowercase confirmation' -Prepare { $script:response='upgrade all' } -Prompts 1 -Message 'Cancelled'
Test-Case 'Skip' -Prepare { $script:response='' } -Prompts 1 -Message 'Cancelled'
Test-Case 'Approval with spaces' -Prepare { $script:response=' UPGRADE ALL' } -Prompts 1 -Message 'Cancelled'
Test-Case 'Changed source' -Prepare { $script:reject=2 } -Prompts 1 -Failure 'rejected'
Test-Case 'Changed list' -Prepare { $script:second[2]+='x' } -Prompts 1 -Queries 2 -Failure 'changed'
Test-Case 'Second query failed' -Prepare { $script:secondExit=5 } -Prompts 1 -Queries 2 -Failure 'list failed'
Test-Case 'No remaining updates' -Prepare { $script:secondExit=-1978335212 } -Prompts 1 -Queries 2 -Message 'No applicable'
Test-Case 'All approved' -Prompts 1 -Queries 2 -Command $script:bulk -Message 'finished'
Test-Case 'Partial results' -Prepare { $script:bulkExit=-1978335188 } -Prompts 1 -Queries 2 -Command $script:bulk -Failure 'reported failures'
Test-Case 'Unknown error' -Prepare { $script:bulkExit=55 } -Prompts 1 -Queries 2 -Command $script:bulk -Failure '55'
Test-Case 'Restart' -Prepare { $script:bulkExit=-1978334967 } -Prompts 1 -Queries 2 -Command $script:bulk -Message 'restart'
Test-Case 'No applicable upgrade' -Prepare { $script:bulkExit=-1978335189 } -Prompts 1 -Queries 2 -Command $script:bulk -Message 'No applicable'
Test-Case 'No matching applications' -Prepare { $script:bulkExit=-1978335212 } -Prompts 1 -Queries 2 -Command $script:bulk -Message 'No packages'

if ($PassThru) { return $script:passed }
Write-Output "Passed $script:passed offline WinGet upgrade checks."
