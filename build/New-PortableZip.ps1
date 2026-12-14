#requires -Version 7.0
# Build the unsigned, portable source release from a reviewed Windows checkout.
param([Parameter(Mandatory)][string]$Destination)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$scriptPath = Join-Path $root 'Win11-Optimizer.ps1'
$digest = (Get-FileHash -LiteralPath $scriptPath -Algorithm SHA256).Hash
$launcher = [IO.File]::ReadAllText((Join-Path $root 'Start-Optimizer.cmd'))
$guide = [IO.File]::ReadAllText((Join-Path $root 'Quick-Start.txt'))
if (!$launcher.Contains(('set "OptimizerHash={0}"' -f $digest)) -or
    !$guide.Contains("  $digest`r`n") -or !$guide.Contains('This is unsigned source code.')) {
    throw 'Check the launcher, guide and script hash before packaging.'
}
if ([IO.File]::ReadAllText($scriptPath).Contains('# SIG # Begin signature block')) {
    throw 'Use the signed release process for an Authenticode-signed file.'
}
$dir = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Destination)
[void][IO.Directory]::CreateDirectory($dir)
$name = 'ClearStart11-v1.0.1.zip'
$file = Join-Path $dir $name
if ([IO.File]::Exists("$file.sha256")) { throw 'Use a fresh output directory.' }
# Fixed timestamps, attributes, entry order and no compression make comparison
# between the build runner and a local checkout independent of their clocks.
$zip = [IO.Compression.ZipFile]::Open($file,[IO.Compression.ZipArchiveMode]::Create)
try {
    foreach ($item in 'LICENSE','Quick-Start.txt','Start-Optimizer.cmd','Win11-Optimizer.ps1') {
        $entry = $zip.CreateEntry($item,[IO.Compression.CompressionLevel]::NoCompression)
        $entry.LastWriteTime = [DateTimeOffset]::new(2000,1,1,0,0,0,[TimeSpan]::Zero)
        $entry.ExternalAttributes = 0
        $stream = $entry.Open()
        try {
            $bytes = [IO.File]::ReadAllBytes((Join-Path $root $item))
            $stream.Write($bytes,0,$bytes.Length)
        } finally { $stream.Dispose() }
    }
} finally { $zip.Dispose() }
$checksum = (Get-FileHash -LiteralPath $file -Algorithm SHA256).Hash
$line = "$checksum  $name"
[IO.File]::WriteAllText("$file.sha256","$line`n",[Text.Encoding]::ASCII)
Write-Output $line
