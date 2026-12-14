#requires -Version 5.1
param([switch]$PassThru)
Set-StrictMode -Version 3.0
$ErrorActionPreference = 'Stop'
$passed = 0
function Assert-Worker($Ok, $Reason) {
    if (!$Ok) { throw $Reason }
    $script:passed++
}

# Run only the worker factory with an inert entry point. The real GUI, WinGet,
# Windows Update, registry and local user profile are never invoked here.
$root = Split-Path -Parent $PSScriptRoot
$path = Join-Path $root 'Win11-Optimizer.ps1'
$tokens = $errors = $null
$ast = [Management.Automation.Language.Parser]::ParseFile($path,[ref]$tokens,[ref]$errors)
Assert-Worker ($errors.Count -eq 0) 'Application failed to parse.'
$source = $ast.Extent.Text
Assert-Worker ($source.Contains('$entryAst = $MyInvocation.MyCommand.ScriptBlock.Ast')) 'Use the authorized entry point.'
Assert-Worker ($source.Contains('New-UiWorker -EntryAst $entryAst -Options $Options')) 'GUI must use the tested worker.'
Assert-Worker ($source -notmatch 'AddCommand\(\s*\$scriptFile|\bUnblock-File\b|\bSet-ExecutionPolicy\b|\.AddScript\(') 'Unexpected script reload or policy change.'
$factory = @($ast.EndBlock.Statements | Where-Object {
    $_ -is [Management.Automation.Language.FunctionDefinitionAst] -and $_.Name -ceq 'New-UiWorker'
})
Assert-Worker ($factory.Count -eq 1) 'Expected exactly one worker factory.'
$body = $factory[0].Body
$calls = @($body.FindAll({param($n) $n -is [Management.Automation.Language.CommandAst]},$true))
Assert-Worker ($calls.Count -eq 1 -and $calls[0].Extent.Text -ceq '& $Entry @Values') 'Only dispatch the test entry point.'
$create = $body.GetScriptBlock()
$fixture = {
    [CmdletBinding(SupportsShouldProcess=$true)]
    param([Parameter(Mandatory)][string]$Name,[hashtable]$Channel,[switch]$Fail)
    if ($Fail) { throw 'Worker exception' }
    $Channel.Lines.Enqueue($Name)
    [runspace]::DefaultRunspace.InstanceId
    $PSCmdlet.ShouldProcess('test','preview')
}
$channel = [hashtable]::Synchronized(@{Lines=[Collections.Concurrent.ConcurrentQueue[string]]::new()})
$literal = 'value $($x) & "quoted"'
foreach ($fail in $false,$true) {
    $params = @{ Name=$literal; Channel=$channel; Fail=$fail; WhatIf=$true }
    $job = & $create -EntryAst $fixture.Ast -Options $params
    try {
        $handle = $job.BeginInvoke()
        Assert-Worker ($handle.AsyncWaitHandle.WaitOne(15000)) 'Worker hung.'
        if ($fail) {
            $message = ''
            try { [void]$job.EndInvoke($handle) } catch { $message=$_.Exception.GetBaseException().Message }
            Assert-Worker ($message -eq 'Worker exception') 'Worker lost the original error.'
        } else {
            $output = $job.EndInvoke($handle)
            Assert-Worker (!$job.HadErrors -and $output.Count -eq 2) 'Unexpected output or trust prompt.'
            Assert-Worker ($output[0] -ne [runspace]::DefaultRunspace.InstanceId) 'Worker must be isolated.'
            Assert-Worker ($output[1] -eq $false) 'WhatIf must still work.'
            Assert-Worker ($channel.Lines.ToArray()[0] -ceq $literal) 'Input changed or UI queue was not shared.'
        }
    } finally { $job.Dispose() }
}
if ($PassThru) { return $passed }
Write-Output "Passed $passed worker checks."
