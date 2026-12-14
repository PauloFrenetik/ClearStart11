#requires -Version 5.1
param([switch]$PassThru)
Set-StrictMode -Version 3.0
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'Fixture.ps1')

$options = @{
    Functions = 'Invoke-PreferenceChange'
    Commands = 'Get-LiveState','Get-SavedState','Clear-SavedState','Save-OriginalState','Set-LiveState','Write-Note'
}
. (Get-TestDefinition @options)

$visual = [pscustomobject]@{
    Id = 'Transparency'; Label = 'Transparency'; Type = 'DWord'; Target = '0'
    ExistingOnly = $false; Allowed = @('1', 'Absent')
}
$existing = [pscustomobject]@{
    Id = 'RestartApps'; Label = 'App relaunch'; Type = 'DWord'; Target = '0'
    ExistingOnly = $true; Allowed = @('1')
}
$animation = [pscustomobject]@{
    Id = 'MinAnimate'; Label = 'Minimize animation'; Type = 'String'; Target = '0'
    ExistingOnly = $false; Allowed = @('1', 'Absent')
}
$fax = [pscustomobject]@{
    Id = 'Fax'; Label = 'Fax'; Type = 'Service'; Target = 'Disabled'
    ExistingOnly = $true; Allowed = @('Manual', 'Automatic', 'Delayed')
}

function Reset-Fake($Live, $Saved = $null, $Fault = '') {
    $script:fake = [pscustomobject]@{
        Live = $Live; Saved = $Saved; Fault = $Fault
        Writes = [Collections.Generic.List[string]]::new()
        Trace = [Collections.Generic.List[string]]::new()
    }
}
function Get-LiveState($Item) {
    $script:fake.Trace.Add('read-live')
    return $script:fake.Live
}
function Get-SavedState($Item) {
    $script:fake.Trace.Add('read-saved')
    return $script:fake.Saved
}
function Save-OriginalState($Item, $State) {
    $script:fake.Writes.Add("save=$State")
    $script:fake.Trace.Add('save')
    if ($script:fake.Fault -eq 'save-failed') { throw 'Backup write failed.' }
    if ($script:fake.Fault -eq 'save-lost') { return }
    $script:fake.Saved = $State
    if ($script:fake.Fault -eq 'drift') { $script:fake.Live = '1' }
}
function Clear-SavedState($Item) {
    $script:fake.Writes.Add('clear')
    $script:fake.Trace.Add('clear')
    $script:fake.Saved = $null
}
function Set-LiveState($Item, $State) {
    $script:fake.Writes.Add("set=$State")
    $script:fake.Trace.Add('set')
    if ($script:fake.Fault -eq 'set-failed') { throw 'Live write failed.' }
    if ($script:fake.Fault -ne 'set-lost') { $script:fake.Live = $State }
}

$script:passed = 0
function Write-Note($Text) {}
function Test-Case([string]$Name, [scriptblock]$Body) {
    try { & $Body | Out-Null }
    catch {
        throw "$Name failed. $($_.Exception.Message) Trace = $($script:fake.Trace -join ', ')"
    }
    $script:passed++
}
function Assert-Fake($Live, $Saved, [string]$Writes) {
    if ($script:fake.Live -cne $Live -or $script:fake.Saved -cne $Saved -or
        ($script:fake.Writes -join ',') -cne $Writes) {
        throw "Expected [$Live | $Saved | $Writes], got [$($script:fake.Live) | $($script:fake.Saved) | $($script:fake.Writes -join ',')]."
    }
}
function Invoke-Guarded($Item, [switch]$Restore) {
    # Unsafe operations can either throw or skip. The caller checks side effects.
    try { Invoke-PreferenceChange -Item $Item -Restore:$Restore -Commit }
    catch { return }
}

Test-Case 'Apply preview' {
    Reset-Fake '1'
    Invoke-PreferenceChange -Item $visual
    Assert-Fake '1' $null ''
}
Test-Case 'Restore preview' {
    Reset-Fake 'Disabled' 'Delayed'
    Invoke-PreferenceChange -Item $fax -Restore
    Assert-Fake 'Disabled' 'Delayed' ''
}
Test-Case 'Already at target, no backup' {
    Reset-Fake '0'
    Invoke-PreferenceChange -Item $visual -Commit
    Assert-Fake '0' $null ''
}
Test-Case 'Existing only, missing live value' {
    Reset-Fake 'Absent'
    Invoke-Guarded $existing
    Assert-Fake 'Absent' $null ''
}
Test-Case 'Missing service' {
    Reset-Fake 'Absent'
    Invoke-Guarded $fax
    Assert-Fake 'Absent' $null ''
}
Test-Case 'No backup to restore' {
    Reset-Fake 'Disabled'
    Invoke-Guarded $fax -Restore
    Assert-Fake 'Disabled' $null ''
}
foreach ($scenario in @(
    @{ Item = $visual; Before = 'Absent' }, @{ Item = $visual; Before = '1' },
    @{ Item = $animation; Before = '1' }, @{ Item = $existing; Before = '1' },
    @{ Item = $fax; Before = 'Manual' }, @{ Item = $fax; Before = 'Automatic' },
    @{ Item = $fax; Before = 'Delayed' }
)) {
    Test-Case "Round trip $($scenario.Item.Id) from $($scenario.Before)" {
        $item = $scenario.Item
        $before = $scenario.Before
        Reset-Fake $before
        Invoke-PreferenceChange -Item $item -Commit
        Assert-Fake $item.Target $before "save=$before,set=$($item.Target)"
        $trace = $script:fake.Trace
        foreach ($check in 'read-live', 'read-saved') {
            $index = $trace.IndexOf($check, $trace.IndexOf('save') + 1)
            if ($index -lt 0 -or $index -gt $trace.IndexOf('set')) {
                throw "Missing $check between save and set."
            }
        }
        Invoke-PreferenceChange -Item $item -Commit
        Assert-Fake $item.Target $before "save=$before,set=$($item.Target)"
        $script:fake.Trace.Clear()
        Invoke-PreferenceChange -Item $item -Restore -Commit
        Assert-Fake $before $null "save=$before,set=$($item.Target),set=$before,clear"
        if (($script:fake.Trace -join ',') -notmatch 'set,.*read-live,.*clear') {
            throw 'Backup cleared before undo verification.'
        }
    }
}
Test-Case 'Ignore invalid service backup' {
    Reset-Fake 'Disabled' 'Boot'
    Invoke-Guarded $fax -Restore
    Assert-Fake 'Disabled' 'Boot' ''
}
Test-Case 'Ignore invalid user backup' {
    Reset-Fake '0' '99'
    Invoke-Guarded $visual -Restore
    Assert-Fake '0' '99' ''
}
Test-Case 'Refuse unsupported current value' {
    Reset-Fake '99'
    Invoke-Guarded $visual
    Assert-Fake '99' $null ''
}
Test-Case 'Preserve an external change on restore' {
    Reset-Fake 'Automatic' 'Manual'
    Invoke-Guarded $fax -Restore
    Assert-Fake 'Automatic' 'Manual' ''
}
Test-Case 'Preserve an external change on reapply' {
    Reset-Fake 'Automatic' 'Manual'
    Invoke-Guarded $fax
    Assert-Fake 'Automatic' 'Manual' ''
}
Test-Case 'No overwrite if state changes during backup' {
    Reset-Fake 'Absent' $null 'drift'
    Invoke-Guarded $visual
    if ($script:fake.Live -cne '1' -or ($script:fake.Writes -match '^set=')) {
        throw 'Overwrote a concurrent change.'
    }
}
foreach ($fault in 'save-lost', 'save-failed') {
    Test-Case "Stop on $fault" {
        Reset-Fake '1' $null $fault
        Invoke-Guarded $visual
        Assert-Fake '1' $null 'save=1'
    }
}
foreach ($fault in 'set-lost', 'set-failed') {
    Test-Case "Keep backup after unsuccessful undo ($fault)" {
        Reset-Fake 'Disabled' 'Delayed' $fault
        Invoke-Guarded $fax -Restore
        Assert-Fake 'Disabled' 'Delayed' 'set=Delayed'
    }
}

if ($PassThru) { return $script:passed }
Write-Output "Passed $script:passed offline preference and service undo checks."
