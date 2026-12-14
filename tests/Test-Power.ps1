#requires -Version 5.1
param([switch]$PassThru)
Set-StrictMode -Version 3.0
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'Fixture.ps1')

$options = @{
    Functions = 'Get-PowerPlan','Get-PowerBackup','Invoke-PowerPlan'
    Commands = 'Get-FakeList','Get-FakeActive','Set-FakeActive','Read-Answer','Write-Note',
               'Get-PowerPlan','Get-PowerBackup','Where-Object'
    Methods = 'ToLowerInvariant','Trim','ContainsKey','Split','OpenSubKey','GetValueNames','GetValueKind',
              'GetValue','CreateSubKey','SetValue','Flush','DeleteValue','Dispose'
    Substitute = @{
        '& "$systemDir\powercfg.exe" /list' = 'Get-FakeList'
        '& "$systemDir\powercfg.exe" /getactivescheme' = 'Get-FakeActive'
        '& "$systemDir\powercfg.exe" /setactive' = 'Set-FakeActive'
        '$userHive' = '$fakeHive'
    }
}
. (Get-TestDefinition @options)

$storeKey = 'test'
$script:b = '381b4222-f694-41f0-9685-ff5bb260df2e'
$script:h = '8c5e7fda-e8bf-4a96-9a85-a6e23a8c635c'
$script:p = 'a1841308-3541-4fab-bc81-f71556f20b4a'
$script:o = 'abc12345-0000-1111-2222-aaaaaaaaaaaa'
$fakeHive = [pscustomobject]@{}
$script:keyMock = [pscustomobject]@{}
$fakeHive | Add-Member ScriptMethod OpenSubKey { param($Path) if ($Path -cne 'test') { throw 'Wrong key' }; $script:keyMock }
$fakeHive | Add-Member ScriptMethod CreateSubKey { param($Path) if ($Path -cne 'test') { throw 'Wrong key' }; $script:keyMock }
$keyMock | Add-Member ScriptMethod GetValueNames { if ($null -ne $script:f.Saved) { 'PowerPlan' } }
$keyMock | Add-Member ScriptMethod GetValueKind { $script:f.Kind }
$keyMock | Add-Member ScriptMethod GetValue { $script:f.Saved }
$keyMock | Add-Member ScriptMethod SetValue {
    param($Key,$Data,$Kind)
    if ($Key -cne 'PowerPlan' -or $Kind -ne 'String') { throw 'Wrong registry value' }
    $script:f.Writes++
    if ($script:f.Fault -ne 'lost') { $script:f.Saved = $Data }
}
$keyMock | Add-Member ScriptMethod DeleteValue {
    param($Key)
    if ($Key -cne 'PowerPlan') { throw 'Wrong registry deletion' }
    $script:f.Writes++
    $script:f.Saved = $null
}
$keyMock | Add-Member ScriptMethod Dispose {}
$keyMock | Add-Member ScriptMethod Flush {}
function Get-FakeList {
    $script:LASTEXITCODE = 0
    if ($script:f.Fault -eq 'list') { $script:LASTEXITCODE = 1 }
    'Planos (* ativo)'
    foreach ($id in $script:f.Plans) {
        $label = if ($id -eq $script:o) { 'Custom (OEM)' + [char]27 } else { 'Plan' }
        "Esquema $($id.ToUpperInvariant())  ($label) *"
    }
}
function Get-FakeActive {
    $script:LASTEXITCODE = 0
    if ($script:f.Fault -eq 'active') { $script:LASTEXITCODE = 1 }
    "Aktiver Plan $($script:f.Active) (Plan)"
}
function Set-FakeActive($PlanId) {
    $script:f.Sets++
    if (!$script:f.Saved.EndsWith("|$PlanId") -or $PlanId -notin $script:f.Plans) { throw 'Missing backup or invalid ID' }
    $script:LASTEXITCODE = 0
    if ($script:f.Fault -eq 'set') { $script:LASTEXITCODE = 5; return }
    $script:f.Active = $PlanId
}
function Read-Answer($Question) {
    $script:f.Prompts++
    if ($script:f.Fault -eq 'drift') { $script:f.Active = $script:p }
    if ($script:f.Fault -eq 'cancel') { return 'power' }
    'POWER'
}
function Write-Note($Text) { $script:f.Notes.Add($Text) }
function Reset-Plan([string]$Fault='') {
    $script:f = @{ Plans=@($script:b,$script:h,$script:p,$script:o); Active=$script:b; Saved=$null
                   Kind='String'; Writes=0; Sets=0; Prompts=0; Fault=$Fault; Notes=[Collections.Generic.List[string]]::new() }
}
$script:passed = 0
function Assert-Plan($Condition,$Label) {
    if (!$Condition) { throw "Failed $Label" }
    $script:passed++
}
function Assert-Blocked($Choice,$Pattern) {
    $msg = ''
    try { Invoke-PowerPlan -Choice $Choice -Commit } catch { $msg = $_.Exception.Message }
    Assert-Plan ($msg -match $Pattern -and $script:f.Sets -eq 0) "Expected $Pattern, got '$msg'"
}

Reset-Plan
$plans = @(Get-PowerPlan)
Assert-Plan ($plans.Count -eq 4 -and $plans[0].Active -and !$plans[1].Active) 'Use active GUID, not list marker'
Assert-Plan ($plans[3].Name -ceq 'Custom (OEM)' -and $plans[3].Id -ceq $o) 'Name controls and normalized GUID'
Invoke-PowerPlan List -Commit
Invoke-PowerPlan HighPerformance
Invoke-PowerPlan Undo -Commit
Invoke-PowerPlan Balanced -Commit
Assert-Plan ($f.Sets -eq 0 -and $f.Prompts -eq 0 -and $f.Writes -eq 0) 'List, preview and no-ops'
Reset-Plan 'cancel'
Invoke-PowerPlan PowerSaver -Commit
Assert-Plan ($f.Sets -eq 0 -and $f.Prompts -eq 1 -and $f.Writes -eq 0) 'Approval is case sensitive'
Reset-Plan
Invoke-PowerPlan HighPerformance -Commit
Assert-Plan ($f.Active -eq $h -and $f.Saved -ceq "$b|$h") 'First backup'
Invoke-PowerPlan PowerSaver -Commit
Assert-Plan ($f.Active -eq $p -and $f.Saved -ceq "$b|$p") 'Repeated changes keep original'
Invoke-PowerPlan ($o.ToUpperInvariant()) -Commit
Assert-Plan ($f.Active -eq $o -and $f.Saved -ceq "$b|$o") 'Custom plan'
Invoke-PowerPlan Undo
Assert-Plan ($f.Active -eq $o -and $f.Sets -eq 3) 'Undo preview'
Invoke-PowerPlan Undo -Commit
Assert-Plan ($f.Active -eq $b -and $null -eq $f.Saved -and $f.Sets -eq 4) 'Undo'
Reset-Plan 'drift'
Assert-Blocked PowerSaver 'changed during review'
Reset-Plan 'lost'
Assert-Blocked PowerSaver 'verification failed'
Reset-Plan 'list'
Assert-Blocked List 'could not list'
Reset-Plan 'active'
Assert-Blocked List 'could not identify'
Reset-Plan
$f.Plans = @($b)
Assert-Blocked HighPerformance 'unavailable'
Assert-Blocked "$b /delete" 'exact plan GUID'
$f.Saved = 'corrupt'
Assert-Blocked Undo 'Invalid power plan backup'
$f.Kind = 'ExpandString'
Assert-Blocked Undo 'backup type'
Reset-Plan
$f.Saved = "$b|$h"
$f.Active = $p
Assert-Blocked Undo 'Another power plan'
Assert-Blocked Balanced 'Another power plan'
$f.Active = $h
$f.Plans = @($p,$h)
Assert-Blocked PowerSaver 'Original plan missing'
Reset-Plan 'set'
$msg = ''
try { Invoke-PowerPlan HighPerformance -Commit } catch { $msg = $_.Exception.Message }
Assert-Plan ($msg -match 'code 5' -and $null -eq $f.Saved -and $f.Active -eq $b) 'Set failed'
$f.Active = $h
$f.Saved = "$b|$h"
$msg = ''
try { Invoke-PowerPlan Undo -Commit } catch { $msg = $_.Exception.Message }
Assert-Plan ($msg -match 'code 5' -and $f.Saved -ceq "$b|$h") 'Undo failed, preserve backup'
Reset-Plan
$f.Saved = "$b|$p"
Invoke-PowerPlan Undo -Commit
Assert-Plan ($f.Sets -eq 0 -and $null -eq $f.Saved) 'Original restored externally'

if ($PassThru) { return $script:passed }
Write-Output "Passed $script:passed offline power plan checks."
