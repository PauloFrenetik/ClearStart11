#requires -Version 5.1
param([switch]$PassThru)
Set-StrictMode -Version 3.0
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'Fixture.ps1')

$options = @{
    Functions = 'Get-OfficeMedia','Test-OfficeImage','Get-OfficeSetup','Invoke-OfficeSetup'
    Tables = 'officeProducts','officeLanguages'
    Commands = 'Test-FakeFile','Open-FakeStream','Where-Object','Get-OfficeSetup','Read-Answer','Write-Note',
               'Dismount-FakeImage','Mount-FakeImage','Get-FakeSignature','Get-FakeVolume','Get-FakeHash',
               'Start-FakeProcess','Wait-FakeDelay'
    Methods = 'ToLowerInvariant','Contains','NewGuid','ToString','Substring','new','Read','GetString','Combine','Dispose'
    Substitute = [ordered]@{
        '[IO.File]::Exists($setup)' = '(Test-FakeFile $setup)'
        '[IO.File]::Open($Image.Path, ''Open'',''Read'',''Read'')' = 'Open-FakeStream $Image.Path'
        'Dismount-DiskImage' = 'Dismount-FakeImage'
        'Mount-DiskImage' = 'Mount-FakeImage'
        'Get-AuthenticodeSignature' = 'Get-FakeSignature'
        'Get-Volume' = 'Get-FakeVolume'
        'Get-FileHash' = 'Get-FakeHash'
        'Start-Process' = 'Start-FakeProcess'
        'Start-Sleep' = 'Wait-FakeDelay'
    }
}
. (Get-TestDefinition @options)

$script:passed = 0
function Assert-True([bool]$Condition,[string]$Label) {
    if (!$Condition) { throw "Failed: $Label" }
    $script:passed++
}
function Assert-Throws([scriptblock]$Action,[string]$Pattern) {
    $reason = ''
    try { $null = & $Action } catch { $reason = $_.Exception.Message }
    Assert-True ($reason -match $Pattern) "Expected $Pattern, got '$reason'"
}
$filenames = @{
    Home2024 = 'Home2024Retail'; Business2024 = 'HomeBusiness2024Retail'
    Family365 = 'O365HomePremRetail'; Business365 = 'O365BusinessRetail'; Enterprise365 = 'O365ProPlusRetail'
}
foreach ($product in $filenames.Keys) {
    foreach ($lang in $officeLanguages.Keys) {
        $media = Get-OfficeMedia -Product $product -Locale $lang.ToUpperInvariant()
        $stem = $filenames[$product]
        $expected = "https://officecdn.microsoft.com/pr/492350f6-3a01-4f97-b9c0-c7c6ddf67d60/media/$lang/$stem.img"
        Assert-True ($media.Uri.AbsoluteUri -ceq $expected) "Unexpected CDN URL for $product $lang"
        Assert-True ($media.FileName -cmatch ("^$stem-$lang-" + '[a-f0-9]{8}\.iso$')) "Unexpected filename for $product $lang"
    }
}
foreach ($bad in 'Unknown','../fake','Home2024/../','https://example.invalid','') {
    Assert-Throws { Get-OfficeMedia $bad 'en-us' } 'Unsupported Office'
}
foreach ($bad in 'en-XX','../../','pt-pt?extra=1','fr_fr','') {
    Assert-Throws { Get-OfficeMedia 'Home2024' $bad } 'Unsupported Office'
}
foreach ($header in 'good','short','wrong-id','wrong-kind','wrong-version','all-zero') {
    $size = if ($header -eq 'short') { 40000 } else { 65536 }
    $data = [byte[]]::new($size)
    if ($header -ne 'all-zero') {
        $data[32768] = 1
        [Text.Encoding]::ASCII.GetBytes('CD001').CopyTo($data,32769)
        $data[32774] = 1
    }
    if ($header -eq 'wrong-id') { $data[32772] = 65 }
    if ($header -eq 'wrong-kind') { $data[32768] = 0 }
    if ($header -eq 'wrong-version') { $data[32774] = 2 }
    $stream = [IO.MemoryStream]::new($data)
    try { Assert-True ((Test-OfficeImage $stream) -eq ($header -eq 'good')) "Image $header" }
    finally { $stream.Dispose() }
}

$script:fakeImage = [pscustomobject]@{ Path='W:\MOCK ONLY\Office.iso'; Digest=('C' * 64) }
function Reset-Media([string]$Fault = '',[string]$Approval = 'INSTALL',[string]$Eject = 'EJECT') {
    $script:state = @{
        Fault=$Fault; Approval=$Approval; Eject=$Eject; Mounted=0; Dismounted=0; Launches=0
        Questions=0; Checks=0; Volumes=0; Lock=$null; Exe=''; Signed=''; Notes=@()
    }
}
function Write-Note($Text) { $state.Notes += $Text }
function Read-Answer($Prompt) {
    $state.Questions++
    if ($Prompt -like '*INSTALL*') { return $state.Approval }
    if ($Prompt -like '*EJECT*') { return $state.Eject }
    throw "Unexpected prompt $Prompt"
}
function Open-FakeStream($Path) {
    if ($Path -cne $fakeImage.Path) { throw 'Wrong file lock path' }
    $state.Lock = [IO.MemoryStream]::new([byte[]]::new(1))
    return $state.Lock
}
function Get-FakeHash($InputStream,$Algorithm) {
    if ($Algorithm -cne 'SHA256' -or ![object]::ReferenceEquals($InputStream,$state.Lock)) { throw 'Hash inputs' }
    if ($state.Fault -eq 'digest') { return @{ Hash='changed' } }
    return @{ Hash=$fakeImage.Digest }
}
function Mount-FakeImage {
    [CmdletBinding()]param($ImagePath,$StorageType,$Access,[switch]$PassThru)
    if ($ImagePath -cne $fakeImage.Path -or $StorageType -ne 'ISO' -or $Access -ne 'ReadOnly' -or !$PassThru) {
        throw 'Unexpected mount parameters'
    }
    if ($state.Fault -eq 'mount') { throw 'Mock mount denied' }
    $state.Mounted++
    return 'mock-virtual-disk'
}
function Dismount-FakeImage {
    [CmdletBinding()]param($ImagePath,$StorageType)
    if ($ImagePath -cne $fakeImage.Path -or $StorageType -ne 'ISO') { throw 'Wrong eject target' }
    $state.Dismounted++
}
function Wait-FakeDelay($Milliseconds) {}
function Get-FakeVolume {
    [CmdletBinding()]param($DiskImage)
    if ($DiskImage -ne 'mock-virtual-disk') { throw 'Unexpected volume query' }
    $state.Volumes++
    if ($state.Fault -eq 'missing-volume') { return }
    if ($state.Fault -eq 'fixed') { return @{ DriveLetter='C'; DriveType='Fixed' } }
    if ($state.Fault -eq 'moved' -and $state.Volumes -gt 1) { return @{ DriveLetter='Y'; DriveType=5 } }
    if ($state.Fault -eq 'ambiguous') { @{ DriveLetter='E'; DriveType='CDROM' } }
    @{ DriveLetter='Z'; DriveType='CD-ROM' }
}
function Test-FakeFile($Path) {
    if ($Path -cnotmatch '^Z:\\Office\\Setup(32|64)\.exe$') { throw "Unexpected file $Path" }
    return ($state.Fault -ne 'missing')
}
function Get-FakeSignature($LiteralPath) {
    $state.Checks++
    $state.Signed = $LiteralPath
    $status = if ($state.Fault -eq 'signature' -or ($state.Fault -eq 'swapped' -and $state.Checks -gt 1)) { 'HashMismatch' } else { 'Valid' }
    $subject = if ($state.Fault -eq 'publisher') { 'CN=Foo, O=Microsoft Corporation Fake, C=US' } else { 'CN=Microsoft, O=Microsoft Corporation, C=US' }
    @{ Status=$status; SignerCertificate=@{ Subject=$subject } }
}
function Start-FakeProcess {
    [CmdletBinding()]param($FilePath,$WorkingDirectory,$WindowStyle,[switch]$Wait,[switch]$PassThru)
    $state.Launches++
    $state.Exe = $FilePath
    if (!$Wait -or !$PassThru -or $WindowStyle -ne 'Normal' -or $WorkingDirectory -cne 'Z:\' -or
        $FilePath -cne $state.Signed -or $state.Checks -ne 2 -or $state.Questions -ne 1 -or !$state.Lock.CanRead) {
        throw 'Unexpected process launch parameters or sequence'
    }
    if ($state.Fault -eq 'launch') { throw 'Mock launch refused' }
    if ($state.Fault -eq 'exit') { return @{ ExitCode=1 } }
    if ($state.Fault -eq 'restart') { return @{ ExitCode=3010 } }
    @{ ExitCode=0 }
}

Reset-Media
foreach ($invalid in 'Z:','z:\','Z:\nested\','\\server\share\','Z:/','') {
    Assert-Throws { Get-OfficeSetup $invalid '64' } 'No unique virtual'
}
Assert-Throws { Get-OfficeSetup 'Z:\' '64junk' } 'Bits'
Assert-True ($state.Checks -eq 0) 'Invalid path reached signature check'
foreach ($bits in '32','64') {
    Reset-Media
    Invoke-OfficeSetup -Image $fakeImage -Bits $bits
    Assert-True ($state.Exe -ceq "Z:\Office\Setup$bits.exe" -and $state.Launches -eq 1) "Exact installer $bits"
    Assert-True ($state.Mounted -eq 1 -and $state.Dismounted -eq 1 -and !$state.Lock.CanRead) "Cleanup $bits"
}
foreach ($decline in '','install','YES','INSTALL ') {
    Reset-Media -Approval $decline
    Invoke-OfficeSetup $fakeImage '64'
    Assert-True ($state.Launches -eq 0 -and $state.Dismounted -eq 1 -and !$state.Lock.CanRead) "Declined $decline"
}
$failures = @{
    digest='image changed'; mount='Mock mount denied'; fixed='unique virtual'; ambiguous='unique virtual'
    'missing-volume'='unique virtual'; missing='is missing'; signature='verified Microsoft'; publisher='verified Microsoft'
    moved='Virtual drive'; swapped='verified Microsoft'; exit='nonzero result'; launch='Mock launch refused'
}
foreach ($fault in $failures.Keys) {
    Reset-Media -Fault $fault
    Assert-Throws { Invoke-OfficeSetup $fakeImage '64' } $failures[$fault]
    $starts = [int]($fault -in 'exit','launch')
    $mounts = [int]($fault -notin 'digest','mount')
    $ejects = [int]($mounts -and $fault -ne 'launch')
    Assert-True ($state.Launches -eq $starts -and $state.Mounted -eq $mounts -and
        $state.Dismounted -eq $ejects -and !$state.Lock.CanRead) "Cleanup after $fault"
}
Reset-Media -Eject ''
Invoke-OfficeSetup $fakeImage '64'
Assert-True ($state.Launches -eq 1 -and $state.Dismounted -eq 0 -and !$state.Lock.CanRead) 'Leave mounted'
Reset-Media -Fault 'restart'
Invoke-OfficeSetup $fakeImage '32'
Assert-True ($state.Launches -eq 1 -and $state.Dismounted -eq 1) 'Exit 3010'

if ($PassThru) { return $script:passed }
Write-Output "Passed $script:passed offline Office media checks."
