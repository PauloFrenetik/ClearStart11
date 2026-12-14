#requires -Version 7.2
# Package only a signed copy of this checkout. Never execute the downloaded file.
[CmdletBinding()]
param(
    [Parameter(Mandatory)][ValidatePattern('\A[0-9]+\.[0-9]+\.[0-9]+\z')][string]$Version,
    [Parameter(Mandatory)][ValidatePattern('\A[a-fA-F0-9]{64}\z')][string]$CertificateSha256,
    [Parameter(Mandatory)][string]$SignedFile,
    [Parameter(Mandatory)][string]$OutputDirectory
)
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
if (!$IsWindows) { throw 'Use PowerShell 7.2 or newer on Windows.' }

$source = Split-Path -Parent $PSScriptRoot
$name = 'Win11-Optimizer.ps1'
$original = Join-Path $source $name
$inputFile = Get-Item -LiteralPath $SignedFile
if ($inputFile.Name -cne $name -or $inputFile.PSIsContainer -or $inputFile.LinkType) {
    throw 'Expected a regular Win11-Optimizer.ps1 file.'
}
if (Test-Path -LiteralPath $OutputDirectory) { throw 'Choose a new output directory.' }

# Keep the script read-only throughout verification and copying.
$guard = [IO.File]::Open($inputFile.FullName, 'Open', 'Read', 'Read')
try {
    $sig = Get-AuthenticodeSignature -LiteralPath $inputFile.FullName
    if ($sig.Status -ne 'Valid' -or $sig.SignatureType -ne 'Authenticode' -or !$sig.TimeStamperCertificate) {
        throw 'A valid embedded Authenticode signature with a timestamp is required.'
    }
    $digest = $sig.SignerCertificate.GetCertHashString([Security.Cryptography.HashAlgorithmName]::SHA256)
    if ($digest -ne $CertificateSha256) { throw 'Unexpected signer certificate.' }

    # Latin1 maps each byte to a distinct character, preserving BOMs and line endings.
    $bytes = [Text.Encoding]::Latin1
    $before = $bytes.GetString([IO.File]::ReadAllBytes($original))
    $after = $bytes.GetString([IO.File]::ReadAllBytes($inputFile.FullName))
    $suffix = '\A(?:\r?\n)?# SIG # Begin signature block\r?\n(?:# [A-Za-z0-9+/=]+\r?\n)+# SIG # End signature block(?:\r?\n)?\z'
    if (!$after.StartsWith($before, [StringComparison]::Ordinal) -or
        $after.Substring($before.Length) -cnotmatch $suffix) {
        throw 'The signed file must match this checkout exactly with only the signature appended.'
    }
    $old = (Get-FileHash -LiteralPath $original -Algorithm SHA256).Hash
    $new = (Get-FileHash -LiteralPath $inputFile.FullName -Algorithm SHA256).Hash
    $cmd = $bytes.GetString([IO.File]::ReadAllBytes((Join-Path $source 'Start-Optimizer.cmd')))
    $guide = $bytes.GetString([IO.File]::ReadAllBytes((Join-Path $source 'Quick-Start.txt')))
    $notice = 'This is unsigned source code.'
    if (!$cmd.Contains(('set "OptimizerHash={0}"' -f $old)) -or !$guide.Contains($old) -or
        !$guide.Contains($notice) -or [regex]::Matches($cmd,$old).Count -ne 1 -or
        [regex]::Matches($guide,$old).Count -ne 1) {
        throw 'Review the source checksum pins and unsigned notice before packaging.'
    }
    $root = (New-Item -ItemType Directory -Path $OutputDirectory).FullName
    $stage = (New-Item -ItemType Directory -Path (Join-Path $root 'files')).FullName
    $copy = Join-Path $stage $name
    [IO.File]::Copy($inputFile.FullName, $copy)
    if ((Get-FileHash -LiteralPath $copy -Algorithm SHA256).Hash -cne $new) { throw 'Copy mismatch.' }
} finally { $guard.Dispose() }

$cmd = $cmd.Replace($old, $new)
$guide = $guide.Replace('ClearStart11-v1.0.1.zip', "ClearStart11-v$Version.zip").Replace('In v1.0.1', "In v$Version")
$guide = $guide.Replace($old, $new).Replace($notice, 'Only Win11-Optimizer.ps1 has an Authenticode signature.')
[IO.File]::WriteAllBytes((Join-Path $stage 'Start-Optimizer.cmd'), $bytes.GetBytes($cmd))
[IO.File]::WriteAllBytes((Join-Path $stage 'Quick-Start.txt'), $bytes.GetBytes($guide))
[IO.File]::Copy((Join-Path $source 'LICENSE'), (Join-Path $stage 'LICENSE'))
$file = "ClearStart11-v$Version.zip"
$zip = Join-Path $root $file
[IO.Compression.ZipFile]::CreateFromDirectory($stage, $zip)
$sha = (Get-FileHash -LiteralPath $zip -Algorithm SHA256).Hash
Set-Content -LiteralPath "$zip.sha256" -Value "$sha  $file" -Encoding ascii
Write-Output "Verified signer SHA-256 $digest"
Write-Output "Release SHA-256 $sha  $file"
