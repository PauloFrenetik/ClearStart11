#Requires -Version 5.1
<#
.SYNOPSIS
    ClearStart 11 - guided cleanup, reversible tuning, WinGet updates and Microsoft Office.
.DESCRIPTION
    Run locally in 64-bit Windows PowerShell 5.1 or PowerShell 7. No arguments opens the graphical interface.
    -Audit is a read-only report. In command mode changes require -Apply. -Search, -Upgrade and -Updates use the network.
    Use an administrator window for service changes and Windows Update downloads or installs.
    Uninstalling an app can erase its data. Separate undo commands cover preferences, services and the active power plan.
.EXAMPLE
    .\Win11-Optimizer.ps1 -Audit
.EXAMPLE
    .\Win11-Optimizer.ps1 -Device Laptop
.EXAMPLE
    .\Win11-Optimizer.ps1 -PowerPlan List
.EXAMPLE
    .\Win11-Optimizer.ps1 -Upgrade List
.EXAMPLE
    .\Win11-Optimizer.ps1 -Office Home2024 -Language en-us
.EXAMPLE
    .\Win11-Optimizer.ps1 -Tune Transparency,Taskbar,Windows,RestartApps -Apply
.EXAMPLE
    .\Win11-Optimizer.ps1 -RemoveApps News,Solitaire
.EXAMPLE
    .\Win11-Optimizer.ps1 -DisableService Fax -Apply
.EXAMPLE
    .\Win11-Optimizer.ps1 -Search 'video player'
.EXAMPLE
    .\Win11-Optimizer.ps1 -Install '7zip,Notepad++,PowerShell' -Apply
#>
[CmdletBinding(DefaultParameterSetName='Gui', SupportsShouldProcess=$true, PositionalBinding=$false)]
param(
    [Parameter(ParameterSetName='Gui')][switch] $Gui,
    [Parameter(ParameterSetName='Gui')][ValidateSet('Overview','Performance','Apps','Services','Software','Updates','Office','Tools','PowerPlans')][string] $Page = 'Overview',
    [Parameter(ParameterSetName='Audit', Mandatory)][switch] $Audit,
    [Parameter(DontShow)][hashtable] $UiChannel,
    [Parameter(ParameterSetName='Tune', Mandatory)][string[]] $Tune,
    [Parameter(ParameterSetName='Remove', Mandatory)][string[]] $RemoveApps,
    [Parameter(ParameterSetName='Services', Mandatory)][string[]] $DisableService,
    [Parameter(ParameterSetName='Undo', Mandatory)][switch] $Undo,
    [Parameter(ParameterSetName='UndoServices', Mandatory)][switch] $UndoServices,
    [Parameter(ParameterSetName='Search', Mandatory)][string] $Search,
    [Parameter(ParameterSetName='Install', Mandatory)][string[]] $Install,
    [Parameter(ParameterSetName='Updates', Mandatory)][ValidateSet('Scan','Download','Install')][string] $Updates,
    [Parameter(ParameterSetName='Upgrade', Mandatory)][string] $Upgrade,
    [Parameter(ParameterSetName='Office', Mandatory)][ValidateSet('Home2024','Business2024','Family365','Business365','Enterprise365')][string] $Office,
    [Parameter(ParameterSetName='Office', Mandatory)][string] $Language,
    [Parameter(ParameterSetName='Office')][ValidateSet('32','64')][string] $OfficeBitness = '64',
    [Parameter(ParameterSetName='Office')][switch] $DownloadOnly,
    [Parameter(ParameterSetName='Device', Mandatory)][Alias('Profile')][ValidateSet('Laptop','Workstation','VM')][string] $Device,
    [Parameter(ParameterSetName='Plans', Mandatory)][string] $PowerPlan,
    [Parameter(ParameterSetName='Load', Mandatory)][switch] $MeasureLoad,
    [Parameter(ParameterSetName='Device')]
    [Parameter(ParameterSetName='Plans')]
    [Parameter(ParameterSetName='Office')]
    [Parameter(ParameterSetName='Upgrade')]
    [Parameter(ParameterSetName='Tune')]
    [Parameter(ParameterSetName='Remove')]
    [Parameter(ParameterSetName='Services')]
    [Parameter(ParameterSetName='Undo')]
    [Parameter(ParameterSetName='UndoServices')]
    [Parameter(ParameterSetName='Install')]
    [Parameter(ParameterSetName='Updates')]
    [switch] $Apply
)

Set-StrictMode -Version 3.0
$ErrorActionPreference = 'Stop'
if ([Environment]::OSVersion.Platform -ne 'Win32NT' -or ![Environment]::Is64BitProcess -or
    ($PSVersionTable.PSEdition -eq 'Core' -and $PSVersionTable.PSVersion.Major -lt 7)) {
    throw 'Open 64-bit Windows PowerShell 5.1 or PowerShell 7 on Windows 11.'
}
$machine = [Microsoft.Win32.Registry]::LocalMachine
$userHive = [Microsoft.Win32.Registry]::CurrentUser
$osKey = 'SOFTWARE\Microsoft\Windows NT\CurrentVersion'
$build = [int][Microsoft.Win32.Registry]::GetValue("HKEY_LOCAL_MACHINE\$osKey",'CurrentBuildNumber',0)
if ($build -lt 22000 -or [Microsoft.Win32.Registry]::GetValue("HKEY_LOCAL_MACHINE\$osKey",'InstallationType','') -ne 'Client') {
    throw 'This utility requires a Windows 11 client PC.'
}
$identity = [Security.Principal.WindowsIdentity]::GetCurrent()
if ($identity.IsSystem -or $identity.IsAnonymous -or $identity.User.Value -in 'S-1-5-19','S-1-5-20') {
    throw 'Use an interactive Windows account.'
}
$isAdmin = ([Security.Principal.WindowsPrincipal]::new($identity)).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
$systemDir = [Environment]::SystemDirectory
$storeKey = 'Software\Win11Optimizer\V1'
$script:failed = $false
$scriptFile = $PSCommandPath
$appxReady = $false
if ($PSCmdlet.ParameterSetName -in 'Gui','Audit','Remove','Search','Install','Upgrade') {
    try {
        Import-Module -Name "$systemDir\WindowsPowerShell\v1.0\Modules\Appx\Appx.psd1" -Scope Local -ErrorAction Stop
        $appxReady = $true
    } catch {
        if ($PSVersionTable.PSEdition -eq 'Core') {
            # Older builds may expose Appx only through the local Windows PowerShell compatibility session.
            try {
                Import-Module -Name "$systemDir\WindowsPowerShell\v1.0\Modules\Appx\Appx.psd1" -UseWindowsPowerShell -Scope Local -ErrorAction Stop
                $appxReady = $true
            } catch { $appxReady = $false }
        }
    }
}

function Write-Note([string] $Text) {
    if ($null -ne $UiChannel) { $UiChannel.Lines.Enqueue($Text) }
    else { Write-Information -MessageData $Text -InformationAction Continue }
}
function Read-Answer([string]$Question) {
    if ($null -eq $UiChannel) { return Read-Host $Question }
    $UiChannel.Ready.Reset()
    $UiChannel.Question = $Question
    $UiChannel.Ready.Wait()
    return $UiChannel.Answer
}
function Write-Problem([string]$Text) {
    $script:failed = $true
    Write-Note "Could not complete  |  $Text"
}

# These tables are the entire list of permitted settings, services and removals.
$versionKey = 'Software\Microsoft\Windows\CurrentVersion'
$explorer = "$versionKey\Explorer\Advanced"
function Get-PreferenceDefinition($Id, $Label, $Path, $Name, $Type = 'DWord', [switch] $ExistingOnly, [switch] $TurnOn) {
    $from = if ($TurnOn) { '0' } else { '1' }
    [pscustomobject]@{
        Id = $Id; Label = $Label; Path = $Path; Name = $Name; Type = $Type
        Target = $(if ($TurnOn) { '1' } else { '0' }); ExistingOnly = [bool]$ExistingOnly
        Allowed = $(if ($ExistingOnly) { @($from) } else { @($from,'Absent') })
    }
}
$preferences = @(
    Get-PreferenceDefinition -Id 'Transparency' -Label 'Turn off transparency effects' -Path "$versionKey\Themes\Personalize" -Name 'EnableTransparency'
    Get-PreferenceDefinition -Id 'Taskbar' -Label 'Reduce taskbar animations' -Path $explorer -Name 'TaskbarAnimations'
    Get-PreferenceDefinition -Id 'Windows' -Label 'Skip minimize and maximize animations' -Path 'Control Panel\Desktop\WindowMetrics' -Name 'MinAnimate' -Type 'String'
    Get-PreferenceDefinition -Id 'RestartApps' -Label 'Stop reopening restartable apps at sign-in' -Path "$osKey\Winlogon" -Name 'RestartApps' -ExistingOnly
    Get-PreferenceDefinition -Id 'RestoreFolders' -Label 'Stop restoring File Explorer windows at sign-in' -Path $explorer -Name 'PersistBrowsers' -ExistingOnly
    Get-PreferenceDefinition -Id 'DragOutline' -Label 'Show outlines while dragging windows' -Path 'Control Panel\Desktop' -Name 'DragFullWindows' -Type 'String' -ExistingOnly
    Get-PreferenceDefinition -Id 'FolderTips' -Label 'Skip folder size details when hovering in Explorer' -Path $explorer -Name 'FolderContentsInfoTip'
    Get-PreferenceDefinition -Id 'GameMode' -Label 'Enable Game Mode for gaming sessions' -Path 'Software\Microsoft\GameBar' -Name 'AutoGameModeEnabled' -TurnOn
    Get-PreferenceDefinition -Id 'Recording' -Label 'Turn off background game clips (Record what happened)' -Path "$versionKey\GameDVR" -Name 'HistoricalCaptureEnabled' -ExistingOnly
    Get-PreferenceDefinition -Id 'IconsOnly' -Label 'Show icons instead of file thumbnails in Explorer' -Path $explorer -Name 'IconsOnly' -TurnOn
    Get-PreferenceDefinition -Id 'Extensions' -Label 'Show known file extensions in Explorer' -Path $explorer -Name 'HideFileExt'
    Get-PreferenceDefinition -Id 'StartTips' -Label 'Reduce tips and app recommendations in Start' -Path $explorer -Name 'Start_IrisRecommendations'
)
# Names only. A profile never changes power plans, services or installed software.
$deviceProfiles = [ordered]@{
    Laptop = @('Transparency','Taskbar','Windows','Recording','RestartApps','RestoreFolders')
    Workstation = @('RestartApps','RestoreFolders','Recording','FolderTips','StartTips','Extensions')
    VM = @('Taskbar','Windows','Transparency','DragOutline','IconsOnly','FolderTips','RestartApps','RestoreFolders','Recording')
}
function Get-ServiceDefinition($Id, $Label) {
    [pscustomobject]@{
        Id = $Id; Label = $Label; Type = 'Service'; Target = 'Disabled'
        ExistingOnly = $true; Allowed = @('Automatic','Delayed','Manual')
    }
}
$services = @(
    Get-ServiceDefinition 'Fax' 'Fax sending and receiving'
    Get-ServiceDefinition 'MapsBroker' 'Downloaded maps used by apps'
    Get-ServiceDefinition 'WMPNetworkSvc' 'Windows Media Player library sharing over the network'
    Get-ServiceDefinition 'RetailDemo' 'Retail store demonstration mode'
)
function Get-AppDefinition($Id, $Label, $Family) {
    [pscustomobject]@{ Id = $Id; Label = $Label; Family = $Family; Name = $Family.Split('_')[0] }
}
$apps = @(
    Get-AppDefinition -Id 'News' -Label 'MSN News' -Family 'Microsoft.BingNews_8wekyb3d8bbwe'
    Get-AppDefinition -Id 'Weather' -Label 'MSN Weather' -Family 'Microsoft.BingWeather_8wekyb3d8bbwe'
    Get-AppDefinition -Id 'Solitaire' -Label 'Microsoft Solitaire Collection' -Family 'Microsoft.MicrosoftSolitaireCollection_8wekyb3d8bbwe'
    Get-AppDefinition -Id 'FeedbackHub' -Label 'Windows Feedback Hub' -Family 'Microsoft.WindowsFeedbackHub_8wekyb3d8bbwe'
    Get-AppDefinition -Id 'Clipchamp' -Label 'Clipchamp video editor' -Family 'Clipchamp.Clipchamp_yxz26nhyzhsrt'
    Get-AppDefinition -Id 'PhoneLink' -Label 'Phone Link' -Family 'Microsoft.YourPhone_8wekyb3d8bbwe'
    Get-AppDefinition -Id 'Copilot' -Label 'Microsoft Copilot (standalone)' -Family 'Microsoft.Copilot_8wekyb3d8bbwe'
)

# Undo is stored separately for each scope. Never execute saved data or use it as
# a registry path, service name or command. An absent value differs from zero.
function Get-BackupHive($Item) {
    if ($Item.Type -eq 'Service') { return $machine }
    return $userHive
}
function Get-SavedState($Item) {
    $key = (Get-BackupHive $Item).OpenSubKey($storeKey)
    if ($null -eq $key) { return }
    try {
        if ($key.GetValueNames() -notcontains $Item.Id) { return }
        if ($key.GetValueKind($Item.Id) -ne 'String') { throw 'Unexpected backup type.' }
        return $key.GetValue($Item.Id)
    } finally { $key.Dispose() }
}
function Save-OriginalState($Item, $State) {
    $key = (Get-BackupHive $Item).CreateSubKey($storeKey)
    try {
        if ($key.GetValueNames() -contains $Item.Id) { throw 'A backup already exists. Review Undo first.' }
        $key.SetValue($Item.Id, $State, [Microsoft.Win32.RegistryValueKind]::String)
        $key.Flush()
    } finally { $key.Dispose() }
}
function Clear-SavedState($Item) {
    $key = (Get-BackupHive $Item).OpenSubKey($storeKey, $true)
    try { $key.DeleteValue($Item.Id) } finally { $key.Dispose() }
}

function Get-ServiceState($Item) {
    # Query the exact service only. Do not stop services or disable dependents.
    $service = Get-Service -Name $Item.Id -ErrorAction Ignore
    if ($null -eq $service) { return 'Missing or unavailable' }
    try {
        if ($service.Status -ne 'Stopped') { return "Busy ($($service.Status))" }
        if ($service.DependentServices.Count -gt 0) { return 'Has dependent services' }
        $mode = $service.StartType.ToString()
        if ($mode -eq 'AutomaticDelayedStart') { return 'Delayed' }
        if ($mode -eq 'Automatic') {
            $path = "HKEY_LOCAL_MACHINE\SYSTEM\CurrentControlSet\Services\$($Item.Id)"
            $delay = [Microsoft.Win32.Registry]::GetValue($path, 'DelayedAutoStart', 0)
            if ($delay -eq 1) { return 'Delayed' }
            if ($delay -ne 0) { throw 'Unexpected delayed start value.' }
        }
        return $mode
    } finally { $service.Dispose() }
}
function Get-LiveState($Item) {
    if ($Item.Type -eq 'Service') { return Get-ServiceState $Item }
    $key = $userHive.OpenSubKey($Item.Path)
    if ($null -eq $key) { return 'Key unavailable' }
    try {
        if ($key.GetValueNames() -notcontains $Item.Name) { return 'Absent' }
        if ($key.GetValueKind($Item.Name).ToString() -cne $Item.Type) { return 'Unexpected type' }
        $value = [string]$key.GetValue($Item.Name)
        if ($value -cnotin '0','1') { return 'Unexpected value' }
        return $value
    } finally { $key.Dispose() }
}
function Set-LiveState {
    [CmdletBinding(SupportsShouldProcess=$true)]
    param($Item, $State)
    if (!$PSCmdlet.ShouldProcess($Item.Id, "Set state to $State")) { return }
    if ($Item.Type -eq 'Service') {
        $mode = switch -CaseSensitive ($State) {
            'Disabled'  { 'disabled' }
            'Manual'    { 'demand' }
            'Automatic' { 'auto' }
            'Delayed'   { 'delayed-auto' }
            default     { throw 'Invalid start mode.' }
        }
        # The Windows service controller preserves delayed start on restoration.
        & "$systemDir\sc.exe" config $Item.Id 'start=' $mode
        if ($LASTEXITCODE -ne 0) { throw "Windows service controller returned $LASTEXITCODE." }
        return
    }
    $key = $userHive.OpenSubKey($Item.Path, $true)
    try {
        if ($State -ceq 'Absent') { $key.DeleteValue($Item.Name) }
        elseif ($State -cin '0','1') {
            if ($Item.Type -eq 'String') { $key.SetValue($Item.Name, [string]$State, 'String') }
            else { $key.SetValue($Item.Name, [int]$State, 'DWord') }
        } else { throw 'Invalid preference value.' }
    } finally { $key.Dispose() }
}

function Invoke-PreferenceChange($Item, [switch]$Restore, [switch]$Commit) {
    $current = Get-LiveState $Item
    $saved = Get-SavedState $Item
    $prefix = "  $($Item.Id)  |  $($Item.Label)"
    if ($null -ne $saved -and $saved -cnotin $Item.Allowed) { throw 'Invalid original state. No changes made.' }
    if ($Restore) {
        if ($null -eq $saved) { Write-Note "$prefix  |  No backup"; return }
        if ($current -ceq $saved) {
            Write-Note "$prefix  |  Already restored. Undo clears the saved entry."
            if ($Commit) { Clear-SavedState $Item }
            return
        }
        if ($current -cne $Item.Target) { throw "Current state is '$current'. Leaving it and the backup alone." }
        $desired = $saved
    } else {
        $desired = $Item.Target
        if ($current -ceq $desired) { Write-Note "$prefix  |  Already set"; return }
        if ($Item.ExistingOnly -and $current -ceq 'Absent') { Write-Note "$prefix  |  No explicit setting. Skipped."; return }
        if ($current -cnotin $Item.Allowed) { Write-Note "$prefix  |  Skipped ($current)"; return }
        if ($null -ne $saved -and $saved -cne $current) { throw 'Changed since backup. Review Undo first.' }
    }
    Write-Note "$prefix  |  $current -> $desired"
    if (-not $Commit) { return }
    if (-not $Restore -and $null -eq $saved) {
        Save-OriginalState $Item $current
        $saved = $current
    }
    if ((Get-SavedState $Item) -cne $saved) { throw 'Backup verification failed.' }
    if ((Get-LiveState $Item) -cne $current) { throw 'State changed during review. Skipped.' }
    Set-LiveState $Item $desired
    if ((Get-LiveState $Item) -cne $desired) { throw 'Change could not be verified. Backup retained. Check Undo.' }
    if ($Restore) { Clear-SavedState $Item }
    Write-Note '    Verified.'
}


# App removal is restricted to this user's exact, removable Store packages.
function Get-StorePackage($Item) {
    if (!$appxReady) { throw 'Windows Appx is unavailable.' }
    $packages = @(Appx\Get-AppxPackage -Name $Item.Name -PackageTypeFilter Main -ErrorAction Stop)
    if ($packages.Count -eq 0) { return }
    if ($packages.Count -ne 1) { throw 'More than one registered package. Review it in Settings.' }
    $p = $packages[0]
    if ($p.Name -cne $Item.Name -or $p.PackageFamilyName -cne $Item.Family -or
        $p.NonRemovable -ne $false -or $p.IsFramework -ne $false -or $p.IsResourcePackage -ne $false -or
        $p.IsDevelopmentMode -ne $false -or $p.SignatureKind -ne 'Store' -or $p.Status -ne 'Ok') {
        throw 'Protected, unhealthy or unexpected package. Skipped.'
    }
    return $p
}
function Invoke-AppRemoval($Item, [switch]$Commit, [switch]$PassThru, [string]$Expected) {
    $package = Get-StorePackage $Item
    $prefix = "  $($Item.Id)  |  $($Item.Label)"
    if ($null -eq $package) { Write-Note "$prefix  |  Not installed"; return }
    $fullName = $package.PackageFullName
    Write-Note "$prefix  |  $fullName"
    if (-not $Commit) { if ($PassThru) { return $fullName }; return }
    if ($Expected -and $fullName -cne $Expected) { throw 'Package changed after review. Skipped.' }
    $check = Get-StorePackage $Item
    if ($null -eq $check -or $check.PackageFullName -cne $fullName) { throw 'Package changed. Review it again.' }
    Appx\Remove-AppxPackage -Package $fullName -ErrorAction Stop
    if ($null -ne (Get-StorePackage $Item)) { throw 'Package is still registered.' }
    Write-Note "    Removed for this user. For reinstallation, look for $($Item.Label) in Microsoft Store."
}

# WinGet is the only software catalog. No direct installer URLs or PATH lookup.
function Assert-WinGetSource([string]$Json) {
    if (-not $Json.TrimStart().StartsWith('{')) { throw 'No unique WinGet source record.' }
    $source = ConvertFrom-Json -InputObject $Json -ErrorAction Stop
    $expected = @{
        Name = 'winget'
        Type = 'Microsoft.PreIndexed.Package'
        Arg = 'https://cdn.winget.microsoft.com/cache'
        Data = 'Microsoft.Winget.Source_8wekyb3d8bbwe'
        Identifier = 'Microsoft.Winget.Source_8wekyb3d8bbwe'
    }
    foreach ($field in $expected.Keys) {
        if ($source.$field -isnot [string] -or -not [string]::Equals($source.$field, $expected[$field], [StringComparison]::Ordinal)) {
            throw 'Unexpected WinGet source. No source was changed. Check App Installer and your organization policy.'
        }
    }
}
function Get-VerifiedWinGet {
    if (!$appxReady) { throw 'Windows Appx is unavailable. Cannot verify App Installer.' }
    $packages = @(Appx\Get-AppxPackage -Name Microsoft.DesktopAppInstaller -PackageTypeFilter Main -ErrorAction Stop)
    if ($packages.Count -ne 1) { throw 'Get or update Microsoft App Installer through Microsoft Store.' }
    $p = $packages[0]
    if ($p.PackageFamilyName -cne 'Microsoft.DesktopAppInstaller_8wekyb3d8bbwe' -or
        $p.SignatureKind -notin 'Store','System' -or $p.Status -ne 'Ok' -or $p.IsDevelopmentMode -ne $false) {
        throw 'Could not verify Microsoft App Installer.'
    }
    $exe = [IO.Path]::Combine($p.InstallLocation, 'winget.exe')
    $sig = Get-AuthenticodeSignature -LiteralPath $exe
    if ($sig.Status -ne 'Valid' -or $sig.SignerCertificate.Subject -notmatch '(^|, )O=Microsoft Corporation(,|$)') {
        throw 'WinGet must have a valid Microsoft signature.'
    }
    $json = & $exe source export --name winget
    if ($LASTEXITCODE -ne 0) { throw 'WinGet could not verify its source. Check the App Installer version.' }
    Assert-WinGetSource ($json -join [Environment]::NewLine)
    return $exe
}
function Resolve-PackageId([string]$Name) {
    switch ($Name) {
        '7zip'       { return '7zip.7zip' }
        'Notepad++'  { return 'Notepad++.Notepad++' }
        'PowerShell' { return 'Microsoft.PowerShell' }
    }
    if ($Name -cnotmatch '\A(?=.{1,128}\z)[A-Za-z0-9][A-Za-z0-9_+-]{0,31}(?:\.[A-Za-z0-9_+-]{1,32}){1,7}\z') {
        throw 'Enter a complete package ID, such as VideoLAN.VLC. Paths, options and wildcards are not allowed.'
    }
    return $Name
}
function Invoke-CatalogCommand([string]$Executable, [string[]]$Arguments) {
    if ($null -ne $UiChannel) {
        # The GUI has no native console for license prompts. Do not consent on the user's behalf.
        $Arguments += '--disable-interactivity'
        & $Executable @Arguments | ForEach-Object {
            $line = [string]$_ -replace '[\x00-\x1f\x7f-\x9f]', ''
            if ($line.Trim().Length -gt 1) { Write-Note $line }
        }
    } else { & $Executable @Arguments | Out-Host }
    $script:catalogExit = $LASTEXITCODE
}
function Find-WinGetPackage([string]$Query) {
    if ($Query -cnotmatch '\A[\p{L}\p{N}][\p{L}\p{N} ._+#-]{0,79}\z') {
        throw 'Search with letters, numbers, spaces or . _ + # - and start with a letter or number.'
    }
    $exe = Get-VerifiedWinGet
    Invoke-CatalogCommand -Executable $exe -Arguments @('search','--query',$Query,'--source','winget','--count','30')
    if ($script:catalogExit -eq -1978335212) { Write-Note 'No match. Try a shorter search.'; return $false }
    if ($script:catalogExit -ne 0) { throw "WinGet search failed ($script:catalogExit)." }
    return $true
}
function Install-SelectedPackage([string]$Id, [switch]$UpgradeOnly) {
    $verb = if ($UpgradeOnly) { 'upgrade' } else { 'install' }
    $exe = Get-VerifiedWinGet
    # Use a fixed output language and reject ambiguous or unsafe version strings.
    $report = @(& $exe show --id $Id --exact --source winget --disable-interactivity --output-locale en-US)
    $code = $LASTEXITCODE
    $version = $null
    foreach ($line in $report) {
        $plain = [string]$line -replace '[\x00-\x1f\x7f-\x9f]', ''
        if ($plain.Trim().Length -gt 1) { Write-Note $plain }
        if (!$version -and $plain -cmatch '\AVersion:\s+([A-Za-z0-9][A-Za-z0-9._+-]{0,127})\s*\z') {
            $version = $Matches[1]
        }
    }
    if ($code -ne 0 -or !$version) {
        throw "Could not verify the version for $Id. Check the ID and update App Installer from Microsoft Store."
    }
    Write-Note 'Check the publisher, installer address and version. Only proceed if you trust this software.'
    if ((Read-Answer "Type $Id to $verb version $version, or press Enter to skip") -cne $Id) {
        Write-Note "Skipped $Id."
        return
    }
    # Recheck the source after the prompt. Let WinGet enforce hashes and present license terms.
    $exe = Get-VerifiedWinGet
    Invoke-CatalogCommand -Executable $exe -Arguments @($verb,'--id',$Id,'--exact','--source','winget','--version',$version)
    switch ($script:catalogExit) {
        0            { Write-Note "WinGet completed $Id." }
        -1978335189  { Write-Note "No applicable upgrade for $Id." }
        -1978334967  { Write-Note "$Id needs a restart to finish. Save work and restart when ready." }
        default      { throw "WinGet returned $script:catalogExit for $Id. See its messages above." }
    }
}

function Invoke-AppUpgrade([string]$Choice, [switch]$Commit) {
    $choiceText = $Choice.Trim()
    $listArgs = @('list','--upgrade-available','--source','winget','--disable-interactivity','--output-locale','en-US')
    $id = $null
    if ($choiceText -notin 'List','All') {
        $id = Resolve-PackageId -Name $choiceText
        $listArgs += @('--id',$id,'--exact')
    }
    # Revalidate the source and compare the entire visible list before a bulk upgrade.
    # No package name from the table is ever executed or used as an argument.
    $reviewed = $null
    for ($pass = 0; $pass -lt 2; $pass++) {
        $exe = Get-VerifiedWinGet
        $report = @(& $exe @listArgs)
        $code = $LASTEXITCODE
        $lines = @(foreach ($line in $report) {
            $plain = ([string]$line -replace '[\x00-\x1f\x7f-\x9f]', ' ').TrimEnd()
            if ($plain.Trim().Length -gt 1) { $plain }
        })
        if ($pass -eq 0) { foreach ($line in $lines) { Write-Note $line } }
        if ($code -in -1978335212,-1978335189) { Write-Note 'No applicable upgrades found.'; return }
        if ($code -ne 0) { throw "WinGet list failed ($code). No upgrades requested." }
        $snapshot = $lines -join [Environment]::NewLine
        if ($pass -eq 1) {
            if (![string]::Equals($reviewed,$snapshot,[StringComparison]::Ordinal)) {
                throw 'The available upgrades changed during review. Check the list again. No upgrades requested.'
            }
            break
        }
        # A successful query may still show only skipped, pinned or up-to-date packages.
        $header = '(?im)^[ \t]*Name[ \t]+Id[ \t]+Version[ \t]+Available(?:[ \t]+Source)?\r?\n-+\r?\n\S'
        $visible = if ($id) { $snapshot } else { ($snapshot -split '(?im)^The following packages have an upgrade available, but require explicit targeting',2)[0] }
        if ($visible -notmatch $header) {
            Write-Note 'No eligible upgrade rows could be verified. No upgrades requested.'
            return
        }
        if ($choiceText -eq 'List' -or !$Commit) { Write-Note 'Preview only. No upgrades requested.'; return }
        if ($id) { Install-SelectedPackage -Id $id -UpgradeOnly; return }
        $reviewed = $snapshot
        Write-Note 'Close apps and save your work. WinGet will try all eligible upgrades from the winget source.'
        Write-Note 'Results can be partial. Some apps need individual approval. Optimizer undo cannot reverse upgrades.'
        if (![string]::Equals((Read-Answer 'Type UPGRADE ALL to continue, or press Enter to cancel'),'UPGRADE ALL',[StringComparison]::Ordinal)) {
            Write-Note 'Cancelled. No upgrades requested.'
            return
        }
    }
    Invoke-CatalogCommand -Executable $exe -Arguments @('upgrade','--all','--source','winget')
    switch ($script:catalogExit) {
        0 { Write-Note 'WinGet finished. Check the output for skipped apps and refresh the list.' }
        -1978335212 { Write-Note 'No packages matched.' }
        -1978335189 { Write-Note 'No applicable upgrades found.' }
        -1978334967 { Write-Note 'A restart is needed to finish an upgrade. Restart when ready and check again.' }
        -1978335188 { throw "WinGet reported failures ($script:catalogExit). Some apps may have upgraded. Check the output and refresh the list." }
        default { throw "WinGet returned $script:catalogExit. Some upgrades may have completed. Check the output and refresh the list." }
    }
}



# Microsoft retail offline media. No free-form download URL, local ISO or product key is accepted.
$officeLanguages = [ordered]@{
    'en-us' = 'English (United States)'; 'en-gb' = 'English (United Kingdom)'
    'pt-pt' = 'Portuguese (Portugal)'; 'pt-br' = 'Portuguese (Brazil)'
    'es-es' = 'Spanish (Spain)'; 'fr-fr' = 'French (France)'; 'de-de' = 'German (Germany)'
    'it-it' = 'Italian (Italy)'; 'nl-nl' = 'Dutch (Netherlands)'; 'pl-pl' = 'Polish (Poland)'
    'ja-jp' = 'Japanese (Japan)'; 'zh-cn' = 'Chinese (Simplified)'
}
$officeProducts = [ordered]@{
    Home2024      = @('Office Home 2024', 'Home2024Retail')
    Business2024  = @('Office Home & Business 2024', 'HomeBusiness2024Retail')
    Family365     = @('Microsoft 365 Personal or Family', 'O365HomePremRetail')
    Business365   = @('Microsoft 365 Apps for business', 'O365BusinessRetail')
    Enterprise365 = @('Microsoft 365 Apps for enterprise', 'O365ProPlusRetail')
}
$officeFolder = [IO.Path]::Combine([Environment]::GetFolderPath('LocalApplicationData'),'Win11Optimizer','Office')
function Get-OfficeMedia([string]$Product,[string]$Locale) {
    $lang = $Locale.ToLowerInvariant()
    if (!$officeProducts.Contains($Product) -or !$officeLanguages.Contains($lang)) { throw 'Unsupported Office edition or language.' }
    $entry = $officeProducts[$Product]
    $base = 'https://officecdn.microsoft.com/pr/492350f6-3a01-4f97-b9c0-c7c6ddf67d60/media'
    [pscustomobject]@{
        Name = $entry[0]; Language = $officeLanguages[$lang]
        Uri = [uri]"$base/$lang/$($entry[1]).img"
        FileName = "$($entry[1])-$lang-$([guid]::NewGuid().ToString('N').Substring(0,8)).iso"
    }
}
function Test-OfficeImage([IO.Stream]$Stream) {
    # ISO 9660 volume descriptors begin at sector 16. Never treat an arbitrary IMG as an ISO.
    if (!$Stream.CanSeek -or $Stream.Length -lt 65536) { return $false }
    $Stream.Position = 32768
    $descriptor = [byte[]]::new(7)
    if ($Stream.Read($descriptor,0,7) -ne 7) { return $false }
    return ($descriptor[0] -eq 1 -and [Text.Encoding]::ASCII.GetString($descriptor,1,5) -ceq 'CD001' -and $descriptor[6] -eq 1)
}
function Receive-OfficeImage($Media) {
    if ($Media.Uri.Scheme -cne 'https' -or $Media.Uri.Host -cne 'officecdn.microsoft.com' -or !$Media.Uri.IsDefaultPort) {
        throw 'Unexpected Office media source.'
    }
    $root = [IO.Path]::GetPathRoot($officeFolder)
    $drive = [IO.DriveInfo]::new($root)
    if ($drive.DriveType -ne 'Fixed' -or $drive.DriveFormat -ne 'NTFS') { throw 'The local Office cache needs an NTFS system profile.' }
    $path = [IO.Path]::Combine($officeFolder,$Media.FileName)
    $part = "$path.partial"
    $created = $false
    $response = $null
    $data = $null
    $file = $null
    $hash = [Security.Cryptography.SHA256]::Create()
    try {
        $request = [Net.HttpWebRequest]::Create($Media.Uri)
        $request.AllowAutoRedirect = $false
        $request.Timeout = 30000
        $request.ReadWriteTimeout = 45000
        $response = $request.GetResponse()
        $size = $response.ContentLength
        if ($response.StatusCode -ne 200 -or $size -lt 1GB -or $size -gt 12GB -or $size % 2048 -ne 0) {
            throw 'Microsoft did not return a complete Office disk image. Check the edition and try again.'
        }
        if ($drive.AvailableFreeSpace -lt ($size + 5GB)) { throw 'Free up space for the image plus 5 GB of working space before continuing.' }
        Write-Note ('Downloading {0:N2} GB from officecdn.microsoft.com' -f ($size / 1GB))
        [void][IO.Directory]::CreateDirectory($officeFolder)
        $file = [IO.File]::Open($part,'CreateNew','ReadWrite','None')
        $created = $true
        $data = $response.GetResponseStream()
        $buffer = [byte[]]::new(256KB)
        $percent = 0
        if ($null -ne $UiChannel) { $UiChannel.Downloading = $true }
        while (($bytes = $data.Read($buffer,0,$buffer.Length)) -gt 0) {
            if ($null -ne $UiChannel -and $UiChannel.StopDownload) { Write-Note 'Download cancelled. No installation started.'; return }
            if ($file.Length + $bytes -gt $size) { throw 'Unexpected extra download data.' }
            $file.Write($buffer,0,$bytes)
            [void]$hash.TransformBlock($buffer,0,$bytes,$buffer,0)
            $done = [Math]::Floor(100.0 * $file.Length / $size)
            if ($done -ge $percent + 5 -or $done -eq 100) {
                $percent = $done
                Write-Note "Office media   $percent%"
                if ($null -ne $UiChannel) { $UiChannel.Percent = $percent }
            }
        }
        if ($null -ne $UiChannel -and $UiChannel.StopDownload) { Write-Note 'Download cancelled.'; return }
        if ($file.Length -ne $size -or !(Test-OfficeImage $file)) { throw 'Incomplete download or invalid ISO format. Installation cancelled.' }
        [void]$hash.TransformFinalBlock([byte[]]::new(0),0,0)
        $digest = [BitConverter]::ToString($hash.Hash).Replace('-','')
        $file.Dispose()
        $file = $null
        # Preserve the Internet security zone for this downloaded file.
        Set-Content -LiteralPath $part -Stream 'Zone.Identifier' -Value @('[ZoneTransfer]','ZoneId=3') -Encoding Ascii
        [IO.File]::Move($part,$path)
        $created = $false
        Write-Note "Saved Microsoft disk image   $path"
        Write-Note "SHA-256   $digest"
        return [pscustomobject]@{ Path=$path; Digest=$digest }
    } finally {
        if ($null -ne $UiChannel) { $UiChannel.Downloading = $false }
        if ($null -ne $data) { $data.Dispose() }
        if ($null -ne $response) { $response.Dispose() }
        if ($null -ne $file) { $file.Dispose() }
        $hash.Dispose()
        if ($created) { [IO.File]::Delete($part) }
    }
}
function Get-OfficeSetup([string]$Root,[ValidateSet('32','64')][string]$Bits) {
    if ($Root -cnotmatch '\A[A-Z]:\\\z') { throw 'No unique virtual DVD drive found.' }
    $setup = [IO.Path]::Combine($Root,'Office',"Setup$Bits.exe")
    if (![IO.File]::Exists($setup)) { throw "Microsoft Office Setup$Bits.exe is missing. Nothing was run." }
    $signature = Get-AuthenticodeSignature -LiteralPath $setup
    if ($signature.Status -ne 'Valid' -or $signature.SignerCertificate.Subject -notmatch '(^|, )O=Microsoft Corporation(,|$)') {
        throw 'The Office installer does not have a verified Microsoft signature. Nothing was run.'
    }
    return $setup
}
function Invoke-OfficeSetup($Image,[ValidateSet('32','64')][string]$Bits) {
    $lock = [IO.File]::Open($Image.Path, 'Open','Read','Read')
    $mounted = $null
    $detach = $true
    try {
        Write-Note 'Verifying the saved image before mounting it read-only...'
        if ((Get-FileHash -InputStream $lock -Algorithm SHA256).Hash -cne $Image.Digest) { throw 'Downloaded image changed. Setup cancelled.' }
        $mounted = Mount-DiskImage -ImagePath $Image.Path -StorageType ISO -Access ReadOnly -PassThru -ErrorAction Stop
        $volumes = @()
        for ($i=0; $i -lt 15; $i++) {
            $volumes = @(Get-Volume -DiskImage $mounted -ErrorAction SilentlyContinue | Where-Object { $_.DriveLetter -and ($_.DriveType -in 'CD-ROM','CDROM',5) })
            if ($volumes.Count) { break }
            Start-Sleep -Milliseconds 500
        }
        if ($volumes.Count -ne 1) { throw 'Windows did not assign a unique virtual DVD drive.' }
        $root = "$($volumes[0].DriveLetter):\"
        $setup = Get-OfficeSetup -Root $root -Bits $Bits
        Write-Note "Microsoft signature verified   $setup"
        Write-Note 'Save work and close Office apps. Use a valid license for the selected edition. Setup may request administrator approval.'
        if ((Read-Answer 'Type INSTALL to open Office Setup or press Enter to keep only the ISO') -cne 'INSTALL') {
            Write-Note 'Installation skipped.'
            return
        }
        $check = @(Get-Volume -DiskImage $mounted -ErrorAction Stop)
        if ($check.Count -ne 1 -or $check[0].DriveType -notin 'CD-ROM','CDROM',5 -or $check[0].DriveLetter -ne $volumes[0].DriveLetter -or
            (Get-OfficeSetup -Root $root -Bits $Bits) -cne $setup) { throw 'Virtual drive or setup changed. Cancelled.' }
        $detach = $false
        Write-Note 'Follow the prompts in Microsoft Office Setup. Leave the image mounted until setup finishes.'
        $proc = Start-Process -FilePath $setup -WorkingDirectory $root -WindowStyle Normal -Wait -PassThru -ErrorAction Stop
        Write-Note "Office Setup exited with code $($proc.ExitCode). Check the installer for the final outcome."
        $detach = (Read-Answer 'When Office Setup is completely finished, type EJECT. Press Enter to leave the ISO mounted.') -ceq 'EJECT'
        if ($proc.ExitCode -notin 0,3010) { throw 'Office Setup reported a nonzero result. Check Microsoft Office Setup.' }
        Write-Note 'Open Word and choose File > Account to verify the edition, sign in and check for updates.'
    } finally {
        $lock.Dispose()
        if ($null -ne $mounted) {
            if ($detach) {
                Dismount-DiskImage -ImagePath $Image.Path -StorageType ISO -ErrorAction Stop
                Write-Note 'Virtual DVD ejected. The downloaded ISO is still available.'
            } else { Write-Note 'Eject the virtual DVD in File Explorer after setup completes.' }
        }
    }
}

# Activate existing Windows power plans only. Power mode is a separate Windows setting.
function Get-PowerPlan {
    $guidText = '[0-9a-f]{8}-(?:[0-9a-f]{4}-){3}[0-9a-f]{12}'
    $list = @(& "$systemDir\powercfg.exe" /list)
    if ($LASTEXITCODE -ne 0) { throw 'Windows could not list power plans.' }
    $active = @(& "$systemDir\powercfg.exe" /getactivescheme)
    if ($LASTEXITCODE -ne 0 -or ($active -join ' ') -notmatch "\b($guidText)\b") {
        throw 'Windows could not identify the active power plan.'
    }
    $current = $Matches[1].ToLowerInvariant()
    $seen = @{}
    $plans = @(foreach ($line in $list) {
        if ($line -notmatch "\b($guidText)\b(.*)$") { continue }
        $id = $Matches[1].ToLowerInvariant()
        $name = ($Matches[2] -replace '[\p{Cc}\p{Cf}]',' ' -replace '\s*\*\s*$','').Trim()
        $name = ($name -replace '^\((.*)\)$','$1').Trim()
        if (!$name) { $name = $id }
        if ($seen.ContainsKey($id)) { throw 'Duplicate Windows power plan ID. Refresh and retry.' }
        $seen[$id] = $true
        [pscustomobject]@{ Id = $id; Name = $name; Active = ($id -ceq $current) }
    })
    if (!$seen.ContainsKey($current)) { throw 'The active plan is missing from the list. Refresh and retry.' }
    $plans
}

function Get-PowerBackup {
    $key = $userHive.OpenSubKey($storeKey)
    if ($null -eq $key) { return }
    try {
        if ($key.GetValueNames() -notcontains 'PowerPlan') { return }
        if ($key.GetValueKind('PowerPlan') -ne 'String') { throw 'Invalid power plan backup type.' }
        $saved = $key.GetValue('PowerPlan')
        $guidText = '[0-9a-f]{8}-(?:[0-9a-f]{4}-){3}[0-9a-f]{12}'
        if ($saved -cnotmatch "\A$guidText\|$guidText\z") { throw 'Invalid power plan backup.' }
        return $saved
    } finally { $key.Dispose() }
}

function Invoke-PowerPlan([string]$Choice, [switch]$Commit) {
    $plans = @(Get-PowerPlan)
    $active = $plans | Where-Object { $_.Active }
    if ($Choice -eq 'List') {
        foreach ($plan in $plans) {
            $mark = if ($plan.Active) { ' [active]' } else { '' }
            Write-Note "$($plan.Name)$mark   /   $($plan.Id)"
        }
        Write-Note 'Some devices offer only Balanced. Check Power mode in Windows Settings for other options.'
        return
    }

    $saved = Get-PowerBackup
    $original = $active.Id
    if ($saved) {
        $original, $last = $saved.Split('|')
        if ($active.Id -cne $last -and $active.Id -cne $original) {
            throw "Another power plan is active. Restore the last selection ($last) in Windows before using Undo."
        }
    }
    $id = switch ($Choice) {
        'Undo'            { $original }
        'Balanced'        { '381b4222-f694-41f0-9685-ff5bb260df2e' }
        'HighPerformance' { '8c5e7fda-e8bf-4a96-9a85-a6e23a8c635c' }
        'PowerSaver'      { 'a1841308-3541-4fab-bc81-f71556f20b4a' }
        default {
            if ($Choice -notmatch '\A[0-9a-f]{8}-(?:[0-9a-f]{4}-){3}[0-9a-f]{12}\z') {
                throw 'Choose List, Undo, Balanced, HighPerformance, PowerSaver or an exact plan GUID.'
            }
            $Choice.ToLowerInvariant()
        }
    }
    if ($Choice -eq 'Undo' -and !$saved) { Write-Note 'No saved power plan to restore.'; return }
    $target = $plans | Where-Object { $_.Id -ceq $id }
    if (!$target) { throw 'That plan is unavailable. Use List or check Power mode in Windows Settings.' }
    if ($original -notin $plans.Id) { throw 'Original plan missing. Check Power Options. Backup retained.' }
    $switchPlan = $target.Id -cne $active.Id
    if (!$switchPlan -and !($saved -and $id -ceq $original)) {
        Write-Note "$($target.Name) is already active."
        return
    }
    Write-Note "Current plan   $($active.Name)   /   $($active.Id)"
    Write-Note "Selected plan  $($target.Name)   /   $($target.Id)"
    if (!$switchPlan) { Write-Note 'The original is active. Undo will clear its saved entry.' }
    Write-Note 'This affects the whole PC. Higher performance can increase heat and battery use. Power saving can reduce speed.'
    if (!$Commit) { Write-Note 'Preview only. No changes made.'; return }
    if ((Read-Answer 'Type POWER to confirm, or press Enter to cancel') -cne 'POWER') {
        Write-Note 'Cancelled. No changes made.'
        return
    }

    $fresh = @(Get-PowerPlan)
    if (($fresh | Where-Object { $_.Active }).Id -cne $active.Id -or $id -notin $fresh.Id -or
        $original -notin $fresh.Id -or (Get-PowerBackup) -cne $saved) {
        throw 'Power plans or backup changed during review. Check the list again.'
    }
    # Keep the first original across successive changes. Never execute saved strings.
    $key = $userHive.CreateSubKey($storeKey)
    try {
        if ($switchPlan) {
            $pending = "$original|$id"
            $key.SetValue('PowerPlan',$pending,'String')
            $key.Flush()
            if ((Get-PowerBackup) -cne $pending) { throw 'Power plan backup verification failed.' }
            $null = & "$systemDir\powercfg.exe" /setactive $target.Id
            $code = $LASTEXITCODE
            $after = Get-PowerPlan | Where-Object { $_.Active }
            if ((Get-PowerBackup) -cne $pending) { throw 'Backup changed. Review the current plan in Windows.' }
            if ($after.Id -cne $id) {
                if ($after.Id -ceq $active.Id) {
                    if ($saved) { $key.SetValue('PowerPlan',$saved,'String') } else { $key.DeleteValue('PowerPlan') }
                }
                throw "Windows did not activate the selected plan (code $code). Check Power Options or organization policy."
            }
            if ($code -ne 0) { Write-Note "Windows reported code $code but the selected plan is active." }
        }
        if ($id -ceq $original) { $key.DeleteValue('PowerPlan') }
        Write-Note "Verified active plan   $($target.Name)"
    } finally { $key.Dispose() }
}


function Invoke-UpdateTask {
    param([ValidateSet('Scan','Download','Install')] [string] $Mode = 'Scan')

    $ErrorActionPreference = 'Stop'
    try {
        Write-Note 'Scanning online using the Windows Update source configured on this PC. This can take several minutes.'
        $session = New-Object -ComObject Microsoft.Update.Session
        $session.ClientApplicationID = 'ClearStart 11'
        $searcher = $session.CreateUpdateSearcher()
        $searcher.Online = $true
        # A query without DeploymentAction implicitly requests Installation alone.
        $query = "(IsInstalled=0 and IsHidden=0 and DeploymentAction='Installation') or " +
                 "(IsInstalled=0 and IsHidden=0 and DeploymentAction='OptionalInstallation')"
        $found = $searcher.Search($query)
        if ($found.ResultCode -notin 2,3) { throw "Scan failed (result $($found.ResultCode))." }
        if ($found.ResultCode -eq 3) {
            Write-Note 'Incomplete scan. Showing partial results only. Retry before downloading or installing.'
            $script:failed = $true
            $Mode = 'Scan'
        }
        $count = $found.Updates.Count
        Write-Note "Windows Update returned $count offer(s)."
        $items = @()
        for ($i = 0; $i -lt $count; $i++) {
            $u = $found.Updates.Item($i)
            $number = $i + 1
            $title = "Offer $number"
            try {
                $title = $u.Title -replace '[\x00-\x1f\x7f-\x9f]', ' '
                $driver = $u.Type -eq 2
                $optional = $u.DeploymentAction -eq 4 -or $u.BrowseOnly
                $recommended = !$driver -and !$optional -and $u.AutoSelectOnWebSites
                $label = if ($optional) { 'Optional' } elseif ($recommended) { 'Recommended' } else { 'Standard' }
                if ($driver) { $label += ' driver' }
                if ($u.IsDownloaded) { $label += ', cached' }
                $upgrade = $false
                for ($c = 0; $c -lt $u.Categories.Count; $c++) {
                    if ($u.Categories.Item($c).CategoryID -eq '3689bdc8-b205-4af4-8d4a-a63924c5e9d5') {
                        $upgrade = $true
                    }
                }
                $reason = ''
                if ($upgrade) { $reason = 'OS upgrade' }
                elseif ($u.IsBeta) { $reason = 'beta release' }
                elseif ($u.DeploymentAction -notin 1,4 -or $u.Type -notin 1,2) { $reason = 'unknown update type' }
                elseif ($driver -and ($u.DriverClass -eq 'Firmware' -or $title -match '\b(Firmware|BIOS|UEFI)\b')) {
                    $reason = 'possible firmware'
                }
                elseif ($u.InstallationBehavior.CanRequestUserInput) { $reason = 'may require interaction' }
                $downloadOnly = $reason -in 'possible firmware','may require interaction'
                if ($reason) {
                    if ($downloadOnly) { $label += ", download only ($reason)" }
                    else { $label += ", review in Settings ($reason)" }
                }
                Write-Note "[$number] $title [$label]"
                if ($reason -and !($downloadOnly -and $Mode -eq 'Download')) { continue }
                $items += [pscustomobject]@{
                    Number = $number; Title = $title; Update = $u; Recommended = $recommended
                }
            }
            catch {
                Write-Note "[$number] $title [unreadable metadata, skipped] $($_.Exception.Message)"
                $script:failed = $true
            }
        }
        if ($Mode -eq 'Scan') { return }
        if (!$items.Count) { Write-Note "No eligible updates for $Mode."; return }
        Write-Note 'R = recommended software only. A = all eligible offers, including optional previews and drivers.'
        Write-Note 'Optional drivers can be alternatives for the same device. Select only the ones you need.'
        $answer = ([string](Read-Answer 'Choose R, A, or numbers separated by commas (Enter cancels)')).Trim()
        if (!$answer) { return }
        if ($answer -eq 'R') { $items = @($items | Where-Object { $_.Recommended }) }
        elseif ($answer -ne 'A') {
            if ($answer -notmatch '^[1-9][0-9]{0,5}(\s*,\s*[1-9][0-9]{0,5})*$') { throw 'Invalid selection.' }
            $numbers = [int[]]($answer -split ',')
            foreach ($n in $numbers) {
                if ($n -notin $items.Number) { throw "Update $n is unavailable for $Mode. No changes made." }
            }
            $items = @($items | Where-Object { $_.Number -in $numbers })
        }
        if (!$items.Count) { Write-Note 'No recommended software updates are eligible.'; return }
        Write-Note "$Mode selected for $($items.Count) update(s). Downloads may use metered data and disk space."
        foreach ($item in $items) { Write-Note "  [$($item.Number)] $($item.Title)" }
        if ($Mode -eq 'Install') {
            Write-Note 'Save work now. Updates are outside optimizer rollback. Windows may schedule a restart under existing policy.'
            $installer = $session.CreateUpdateInstaller()
            $systemInfo = New-Object -ComObject Microsoft.Update.SystemInfo
            if ($installer.IsBusy) { throw 'Another installation is running. Try again later.' }
            if ($installer.RebootRequiredBeforeInstallation -or $systemInfo.RebootRequired) {
                throw 'Restart Windows before installing more updates.'
            }
        }
        $confirm = $Mode.ToUpperInvariant()
        if ((Read-Answer "Type $confirm to proceed (anything else cancels)") -cne $confirm) { return }

        # Download the entire reviewed selection before a possible restart interrupts installation.
        $ready = @()
        foreach ($item in $items) {
            $u = $item.Update
            try {
                if (!$u.EulaAccepted) {
                    $terms = $u.EulaText
                    if ([string]::IsNullOrWhiteSpace($terms)) { throw 'License text unavailable.' }
                    Write-Note "License terms for $($item.Title)"
                    Write-Note ($terms -replace '[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]', ' ')
                    if ((Read-Answer 'Type ACCEPT to agree to these terms, or Enter to skip') -cne 'ACCEPT') {
                        Write-Note "Skipped $($item.Title) (license declined)."
                        continue
                    }
                    $u.AcceptEula()
                }
                if (!$u.IsDownloaded) {
                    Write-Note "Downloading $($item.Title)"
                    $one = New-Object -ComObject Microsoft.Update.UpdateColl
                    [void]$one.Add($u)
                    $downloader = $session.CreateUpdateDownloader()
                    $downloader.Updates = $one
                    $result = $downloader.Download()
                    $detail = $result.GetUpdateResult(0)
                    if ($result.ResultCode -ne 2 -or $detail.ResultCode -ne 2 -or !$u.IsDownloaded) {
                        throw ('Download result {0}, HRESULT 0x{1:X8}' -f $detail.ResultCode, $detail.HResult)
                    }
                }
                Write-Note "Cached by Windows Update - $($item.Title)"
                $ready += $item
            }
            catch {
                Write-Note "Skipped $($item.Title) - $($_.Exception.Message)"
                $script:failed = $true
            }
        }
        if ($Mode -eq 'Download') { Write-Note 'Download step complete. No installations requested.'; return }
        if (!$ready.Count) { Write-Note 'No updates ready to install.'; return }

        # A separate collection per update respects exclusive installation requirements.
        foreach ($item in $ready) {
            if ($installer.IsBusy) { throw 'Another installation started. Remaining updates deferred.' }
            if ($installer.RebootRequiredBeforeInstallation -or $systemInfo.RebootRequired) {
                Write-Note 'Restart Windows and scan again for remaining updates.'
                break
            }
            Write-Note "Installing $($item.Title)"
            $one = New-Object -ComObject Microsoft.Update.UpdateColl
            [void]$one.Add($item.Update)
            $installer.Updates = $one
            $installer.AllowSourcePrompts = $false
            $result = $installer.Install()
            $detail = $result.GetUpdateResult(0)
            if ($result.ResultCode -eq 2 -and $detail.ResultCode -eq 2) {
                Write-Note "Installed - $($item.Title)"
            }
            else {
                Write-Note ('Installation incomplete. Result {0}, HRESULT 0x{1:X8}' -f $detail.ResultCode, $detail.HResult)
                $script:failed = $true
            }
            if ($result.RebootRequired -or $detail.RebootRequired) {
                Write-Note 'Restart required. Save work, restart when ready and scan again for remaining updates.'
                break
            }
        }
    }
    catch {
        Write-Note "Windows Update stopped - $($_.Exception.Message)"
        $script:failed = $true
    }
}



# Read registry value names only. A Run entry may already be disabled in Task Manager.
function Get-StartupRegistration {
    foreach ($path in @("HKEY_CURRENT_USER\$versionKey\Run","HKEY_LOCAL_MACHINE\$versionKey\Run",
                        'HKEY_LOCAL_MACHINE\Software\WOW6432Node\Microsoft\Windows\CurrentVersion\Run')) {
        $base, $sub = $path.Split('\', 2)
        $hive = if ($base -eq 'HKEY_LOCAL_MACHINE') { $machine } else { $userHive }
        $key = $hive.OpenSubKey($sub)
        if ($null -eq $key) { continue }
        try {
            foreach ($valueName in $key.GetValueNames()) {
                if ($valueName) { $valueName -replace '[\x00-\x1f\x7f-\x9f]', ' ' }
            }
        } finally { $key.Dispose() }
    }
}
function Get-StartupShortcut {
    foreach ($folder in 'Startup','CommonStartup') {
        $path = [Environment]::GetFolderPath($folder)
        if (!$path -or ![IO.Directory]::Exists($path)) { continue }
        try {
            foreach ($file in [IO.Directory]::EnumerateFiles($path)) {
                $name = [IO.Path]::GetFileName($file)
                if ($name -ne 'desktop.ini') { $name -replace '[\p{Cc}\p{Cf}]','?' }
            }
        } catch { continue }
    }
}
function Get-Summary {
    $drive = [IO.DriveInfo]::new([IO.Path]::GetPathRoot($systemDir))
    $disk = '{0:N1} GB free' -f ($drive.AvailableFreeSpace / 1GB)
    $memory = 'Unavailable'
    try {
        $os = Get-CimInstance -ClassName Win32_OperatingSystem -Property TotalVisibleMemorySize,FreePhysicalMemory
        $memory = '{0:N1} / {1:N1} GB' -f (($os.TotalVisibleMemorySize - $os.FreePhysicalMemory) / 1MB), ($os.TotalVisibleMemorySize / 1MB)
    } catch { $memory = 'See Task Manager' }
    $names = @(Get-StartupRegistration | Sort-Object -Unique)
    [pscustomobject]@{ Drive = $drive.Name; Disk = $disk; Memory = $memory; Startup = $names }
}
function Show-Audit {
    $info = Get-Summary
    Write-Note "WINDOWS 11   /   Build $build   /   Read-only review"
    Write-Note "System disk $($info.Drive)   $($info.Disk)     |     RAM in use   $($info.Memory)"
    Write-Note 'Startup registrations (Run keys only, may include disabled items)'
    Write-Note ('  ' + ($info.Startup -join ', '))
    $startupFiles = @(Get-StartupShortcut)
    if ($startupFiles.Count) {
        Write-Note 'Startup folder files for this account and all users'
        Write-Note ('  ' + ($startupFiles -join ', '))
    }
    Write-Note 'Ctrl+Shift+Esc > Startup apps shows enabled status and impact. Keep security and backup tools running.'
    Write-Note ' '
    Write-Note 'PERFORMANCE   /   Current user, optional changes'
    foreach ($item in $preferences) {
        try { Invoke-PreferenceChange $item } catch { Write-Problem $_.Exception.Message }
    }
    Write-Note ' '
    Write-Note 'APPS   /   Optional removal candidates, current user'
    foreach ($item in $apps) {
        try { Invoke-AppRemoval $item } catch { Write-Note "  $($item.Id)  |  $($_.Exception.Message)" }
    }
    Write-Note ' '
    Write-Note 'SERVICES   /   All users, only disable features no one needs'
    foreach ($item in $services) {
        try { Invoke-PreferenceChange $item } catch { Write-Problem $_.Exception.Message }
    }
    Write-Note 'Review complete. No changes were requested.'
}
function Get-Selection([string[]]$Names, $Table) {
    $seen = @{}
    foreach ($value in ($Names -split ',')) {
        $id = $value.Trim()
        if (!$id) { throw 'Empty selection.' }
        if ($null -eq $Table) { $entry = Resolve-PackageId $id }
        else {
            $entry = $Table | Where-Object { $_.Id -eq $id }
            if ($null -eq $entry) { throw "Unknown choice. Supported names are $($Table.Id -join ', ')." }
        }
        $key = if ($null -eq $Table) { $entry } else { $entry.Id }
        if (!$seen.ContainsKey($key)) { $seen[$key] = $true; $entry }
    }
}

function Show-ResourceUse {
    Write-Note 'Measuring local activity for about two seconds. Keep your usual apps open.'
    $clock = [Diagnostics.Stopwatch]::StartNew()
    $cores = [Environment]::ProcessorCount
    $first = @{}
    $rows = [Collections.Generic.List[object]]::new()
    foreach ($pass in 1,2) {
        if ($pass -eq 2) { Start-Sleep -Seconds 2 }
        foreach ($proc in [Diagnostics.Process]::GetProcesses()) {
            try {
                if ($proc.Id -eq 0 -or $proc.ProcessName -eq 'Idle') { continue }
                # The creation time distinguishes processes that reuse the same PID.
                $key = '{0}/{1}' -f $proc.Id,$proc.StartTime.ToUniversalTime().Ticks
                $cpu = $proc.TotalProcessorTime.TotalSeconds
                $now = $clock.Elapsed.TotalSeconds
                if ($pass -eq 1) {
                    $first[$key] = @($cpu,$now)
                    continue
                }
                if (!$first.ContainsKey($key) -or $proc.HasExited) { continue }
                $elapsed = $now - $first[$key][1]
                if ($elapsed -le 0 -or $cpu -lt $first[$key][0]) { continue }
                $rows.Add([pscustomobject]@{
                    Label = ('{0} (PID {1})' -f ($proc.ProcessName -replace '[\p{Cc}\p{Cf}]','?'),$proc.Id)
                    Load = [Math]::Min(100.0,100.0 * ($cpu - $first[$key][0]) / ($cores * $elapsed))
                    MiB = $proc.WorkingSet64 / 1MB
                })
            } catch { continue } finally { $proc.Dispose() }
        }
    }
    if (!$rows.Count) { Write-Note 'No processes could be sampled. Check the Processes tab in Task Manager.' }
    Write-Note ' '
    Write-Note 'CPU   /   Estimated share of computer capacity during this sample'
    foreach ($row in ($rows | Sort-Object -Property Load -Descending | Select-Object -First 5)) {
        Write-Note ('  {0,6:N1}%   {1}' -f $row.Load,$row.Label)
    }
    Write-Note ' '
    Write-Note 'RAM   /   Working set at the end of the sample'
    foreach ($row in ($rows | Sort-Object -Property MiB -Descending | Select-Object -First 5)) {
        Write-Note ('  {0,9:N1} MiB   {1}' -f $row.MiB,$row.Label)
    }
    Write-Note 'Only readable processes seen twice are ranked. CPU varies and working sets can share memory.'
    try {
        $os = Get-CimInstance -ClassName Win32_OperatingSystem -Property FreePhysicalMemory,TotalVisibleMemorySize -ErrorAction Stop
        Write-Note ('RAM available   {0:N1} of {1:N1} GiB' -f ($os.FreePhysicalMemory / 1MB),($os.TotalVisibleMemorySize / 1MB))
    } catch { Write-Note 'RAM totals unavailable. Check Task Manager > Performance > Memory.' }
    try {
        $disk = [IO.DriveInfo]::new([IO.Path]::GetPathRoot([Environment]::SystemDirectory))
        Write-Note ('Windows drive {0}   {1:N1} of {2:N1} GiB free' -f $disk.Name,($disk.AvailableFreeSpace / 1GB),($disk.TotalSize / 1GB))
    } catch { Write-Note 'Drive totals unavailable. Check Settings > System > Storage.' }
    Write-Note 'Repeat during a slowdown. If usage stays high, save work and close unused apps or tabs.'
    Write-Note 'If space is low, review Cleanup recommendations in Settings > System > Storage.'
}



# All visuals are local WPF controls. No remote resources or third-party UI libraries.
function New-UiWorker {
    param([Management.Automation.Language.ScriptBlockAst]$EntryAst, [hashtable]$Options)
    # Windows has already authorized the script in the interactive host. A second
    # file invocation in a hostless runspace could ask an unanswerable trust question.
    # Bind fresh instances of the loaded code to this worker. Never parse UI text.
    $dispatch = { param([scriptblock]$Entry, [hashtable]$Values) & $Entry @Values }
    $job = [PowerShell]::Create()
    try {
        [void]$job.AddCommand('Microsoft.PowerShell.Core\Invoke-Command').
            AddParameter('ScriptBlock', $dispatch.Ast.GetScriptBlock()).
            AddParameter('ArgumentList', @($EntryAst.GetScriptBlock(), $Options))
        return $job
    } catch { $job.Dispose(); throw }
}

function Show-Optimizer([string]$InitialPage) {
    if ([Threading.Thread]::CurrentThread.ApartmentState -ne 'STA') {
        throw 'Use pwsh.exe or powershell.exe with -NoProfile -STA -File .\Win11-Optimizer.ps1'
    }
    Add-Type -AssemblyName PresentationFramework,PresentationCore,WindowsBase
    $markup = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="ClearStart 11  |  Windows 11 optimization" Width="1050" Height="770" MinWidth="800" MinHeight="570"
        WindowStartupLocation="CenterScreen" ResizeMode="CanResize" Background="#F3F6FA"
        FontFamily="Segoe UI" FontSize="14" Foreground="#162941" UseLayoutRounding="True"
        TextOptions.TextFormattingMode="Display" SnapsToDevicePixels="True">
  <Window.Resources>
    <Style x:Key="Secondary" TargetType="Button">
      <Setter Property="Background" Value="White"/>
      <Setter Property="Foreground" Value="#223952"/>
      <Setter Property="BorderBrush" Value="#BDCCDA"/>
      <Setter Property="BorderThickness" Value="1"/>
      <Setter Property="Padding" Value="17,8"/>
      <Setter Property="MinHeight" Value="44"/>
      <Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="FocusVisualStyle" Value="{x:Null}"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="Button">
            <Border x:Name="FocusRing" BorderThickness="2" CornerRadius="10">
              <Border Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}"
                      BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="8" Padding="{TemplateBinding Padding}">
                <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center" RecognizesAccessKey="True"/>
              </Border>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsKeyboardFocused" Value="True">
                <Setter TargetName="FocusRing" Property="BorderBrush" Value="#2084CF"/>
              </Trigger>
              <Trigger Property="IsEnabled" Value="False">
                <Setter Property="Opacity" Value="0.52"/>
                <Setter Property="Cursor" Value="Arrow"/>
              </Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
      <Style.Triggers>
        <Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="#EDF4F7"/></Trigger>
        <Trigger Property="IsPressed" Value="True"><Setter Property="Background" Value="#DCE8EF"/></Trigger>
      </Style.Triggers>
    </Style>
    <Style TargetType="Button" BasedOn="{StaticResource Secondary}"/>
    <Style x:Key="Primary" TargetType="Button" BasedOn="{StaticResource Secondary}">
      <Setter Property="Background" Value="#007568"/>
      <Setter Property="Foreground" Value="White"/>
      <Setter Property="BorderThickness" Value="0"/>
      <Style.Triggers>
        <Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="#006157"/></Trigger>
        <Trigger Property="IsPressed" Value="True"><Setter Property="Background" Value="#004B46"/></Trigger>
      </Style.Triggers>
    </Style>
    <Style TargetType="TextBox">
      <Setter Property="Foreground" Value="#162941"/>
      <Setter Property="Background" Value="White"/>
      <Setter Property="BorderBrush" Value="#B4C4D5"/>
      <Setter Property="Padding" Value="11,8"/>
      <Setter Property="MinHeight" Value="40"/>
      <Setter Property="CaretBrush" Value="#00695E"/>
      <Setter Property="SelectionBrush" Value="#199F94"/>
      <Setter Property="FocusVisualStyle" Value="{x:Null}"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="TextBox">
            <Border x:Name="Field" CornerRadius="7" BorderThickness="1" Padding="1"
                    BorderBrush="{TemplateBinding BorderBrush}" Background="{TemplateBinding Background}">
              <ScrollViewer x:Name="PART_ContentHost" Focusable="False"/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True">
                <Setter TargetName="Field" Property="BorderBrush" Value="#638497"/>
              </Trigger>
              <Trigger Property="IsKeyboardFocusWithin" Value="True">
                <Setter TargetName="Field" Property="BorderBrush" Value="#00796C"/>
                <Setter TargetName="Field" Property="BorderThickness" Value="2"/>
                <Setter TargetName="Field" Property="Padding" Value="0"/>
              </Trigger>
              <Trigger Property="IsEnabled" Value="False"><Setter Property="Opacity" Value="0.55"/></Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <Style x:Key="NavItem" TargetType="ListBoxItem">
      <Setter Property="Margin" Value="0,1"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="FocusVisualStyle" Value="{x:Null}"/>
      <Setter Property="Foreground" Value="#C9D6E4"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="ListBoxItem">
            <Border x:Name="Tile" CornerRadius="8" Background="Transparent" BorderThickness="1" Height="37">
              <StackPanel Orientation="Horizontal" VerticalAlignment="Center">
                <Border x:Name="Mark" Width="3" Height="20" CornerRadius="1.5" Margin="0,0,13,0"/>
                <TextBlock x:Name="Glyph" FontFamily="Segoe MDL2 Assets" FontSize="16" Width="29" VerticalAlignment="Center"/>
                <ContentPresenter VerticalAlignment="Center"/>
              </StackPanel>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="Tag" Value="Overview"><Setter TargetName="Glyph" Property="Text" Value="&#xE80F;"/></Trigger>
              <Trigger Property="Tag" Value="Performance"><Setter TargetName="Glyph" Property="Text" Value="&#xE9D9;"/></Trigger>
              <Trigger Property="Tag" Value="Apps"><Setter TargetName="Glyph" Property="Text" Value="&#xE74D;"/></Trigger>
              <Trigger Property="Tag" Value="Services"><Setter TargetName="Glyph" Property="Text" Value="&#xE713;"/></Trigger>
              <Trigger Property="Tag" Value="Software"><Setter TargetName="Glyph" Property="Text" Value="&#xE896;"/></Trigger>
              <Trigger Property="Tag" Value="Office"><Setter TargetName="Glyph" Property="Text" Value="&#xE8A5;"/></Trigger>
              <Trigger Property="Tag" Value="PowerPlans"><Setter TargetName="Glyph" Property="Text" Value="&#xE945;"/></Trigger>
              <Trigger Property="Tag" Value="Tools"><Setter TargetName="Glyph" Property="Text" Value="&#xE90F;"/></Trigger>
              <Trigger Property="Tag" Value="Updates"><Setter TargetName="Glyph" Property="Text" Value="&#xE895;"/></Trigger>
              <Trigger Property="IsMouseOver" Value="True">
                <Setter TargetName="Tile" Property="Background" Value="#20354E"/>
                <Setter Property="Foreground" Value="White"/>
              </Trigger>
              <Trigger Property="IsSelected" Value="True">
                <Setter TargetName="Tile" Property="Background" Value="#1B4053"/>
                <Setter TargetName="Mark" Property="Background" Value="#56E2CB"/>
                <Setter TargetName="Glyph" Property="Foreground" Value="#65E7D2"/>
                <Setter Property="Foreground" Value="White"/>
                <Setter Property="FontWeight" Value="SemiBold"/>
              </Trigger>
              <Trigger Property="IsKeyboardFocusWithin" Value="True">
                <Setter TargetName="Tile" Property="BorderBrush" Value="#81EBDB"/>
              </Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
  </Window.Resources>
  <Grid>
    <Grid.ColumnDefinitions><ColumnDefinition Width="212"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
    <Grid Background="#102038">
      <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="*"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
      <StackPanel Orientation="Horizontal" Margin="24,17,8,17">
        <Canvas Width="36" Height="36" Margin="0,0,11,0" VerticalAlignment="Center">
          <Path Fill="#51E0C8" Data="M0,18 L12,3 22,3 10,18 22,33 12,33 Z"/>
          <Path Fill="#AFEFE8" Data="M15,18 L27,3 36,3 24,18 36,33 27,33 Z"/>
        </Canvas>
        <StackPanel>
          <TextBlock Text="WINDOWS TOOLS" Foreground="#BCD0E2" FontSize="13" FontWeight="SemiBold"/>
          <TextBlock Text="ClearStart 11" Foreground="White" FontSize="19" FontWeight="SemiBold" Margin="0,-2,0,0"/>
        </StackPanel>
      </StackPanel>
      <ListBox x:Name="Nav" Grid.Row="1" Margin="12,0" BorderThickness="0" Background="Transparent"
               ScrollViewer.HorizontalScrollBarVisibility="Disabled" ItemContainerStyle="{StaticResource NavItem}"
               AutomationProperties.Name="Sections" SelectedIndex="0">
        <ListBox.Template><ControlTemplate TargetType="ListBox"><ItemsPresenter/></ControlTemplate></ListBox.Template>
        <ListBoxItem Tag="Overview" Content="Overview"/>
        <ListBoxItem Tag="Performance" Content="Performance"/>
        <ListBoxItem Tag="Apps" Content="Remove apps"/>
        <ListBoxItem Tag="Services" Content="Services"/>
        <ListBoxItem Tag="Software" Content="Get software"/>
        <ListBoxItem Tag="Updates" Content="Updates"/>
        <ListBoxItem Tag="Office" Content="Microsoft Office"/>
        <ListBoxItem Tag="PowerPlans" Content="Power plans"/>
        <ListBoxItem Tag="Tools" Content="Windows tools"/>
      </ListBox>
      <Border Grid.Row="2" BorderThickness="0,1,0,0" BorderBrush="#2C4059" Margin="23,6,23,11" Padding="0,10,0,0">
        <StackPanel>
          <TextBlock x:Name="Role" Text="Standard session" FontWeight="SemiBold" Foreground="#E4EDF7" TextWrapping="Wrap"/>
          <TextBlock x:Name="Build" Margin="0,4,0,0" Foreground="#B0C4D9" FontSize="12" TextWrapping="Wrap"/>
        </StackPanel>
      </Border>
    </Grid>
    <Grid Grid.Column="1">
      <Grid.RowDefinitions>
        <RowDefinition Height="Auto"/><RowDefinition Height="*"/><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/>
      </Grid.RowDefinitions>
      <StackPanel Margin="30,25,30,18">
        <TextBlock x:Name="TitleText" Text="Overview" FontWeight="SemiBold" FontSize="28" TextWrapping="Wrap"/>
        <TextBlock x:Name="Subtitle" Margin="0,5,0,0" Foreground="#4D6178" TextWrapping="Wrap" LineHeight="21"/>
      </StackPanel>
      <ScrollViewer x:Name="BodyScroll" Grid.Row="1" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled">
        <StackPanel x:Name="Body" Margin="30,2,30,20"/>
      </ScrollViewer>
      <Border Grid.Row="2" Background="White" BorderBrush="#D9E3EC" BorderThickness="0,1,0,0" Padding="28,12">
        <WrapPanel x:Name="Actions" Orientation="Horizontal" MinHeight="44"/>
      </Border>
      <DockPanel Grid.Row="3" Background="White" LastChildFill="True">
        <Ellipse Width="7" Height="7" Fill="#008578" Margin="31,0,9,15"/>
        <TextBlock x:Name="Status" Text="Ready" Margin="0,0,30,15" Foreground="#4D6178" FontSize="13"
                   TextTrimming="CharacterEllipsis" ToolTip="{Binding Text, RelativeSource={RelativeSource Self}}"/>
      </DockPanel>
      <Grid x:Name="Overlay" Grid.RowSpan="4" Visibility="Collapsed" Background="#F3F6FA" KeyboardNavigation.TabNavigation="Cycle">
        <Border Background="White" CornerRadius="13" Margin="22" Padding="22" BorderBrush="#D9E3EC" BorderThickness="1">
          <Grid>
            <Grid.RowDefinitions>
              <RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="*"/>
              <RowDefinition Height="Auto"/><RowDefinition Height="Auto"/>
            </Grid.RowDefinitions>
            <TextBlock x:Name="TaskTitle" FontSize="23" FontWeight="SemiBold" TextWrapping="Wrap"/>
            <ProgressBar x:Name="Progress" Grid.Row="1" Height="5" Margin="0,16,0,18" Minimum="0" Maximum="100"
                         Background="#E2EEEF" Foreground="#008578" BorderThickness="0"/>
            <TextBox x:Name="Log" Grid.Row="2" FontFamily="Consolas" FontSize="14" Background="#F7F9FC" Padding="13"
                     IsReadOnly="True" TextWrapping="Wrap" AcceptsReturn="True" VerticalContentAlignment="Top"
                     HorizontalScrollBarVisibility="Disabled" VerticalScrollBarVisibility="Auto" AutomationProperties.Name="Activity log"/>
            <StackPanel x:Name="PromptPanel" Grid.Row="3" Visibility="Collapsed" Margin="0,17,0,0">
              <TextBlock x:Name="PromptText" FontWeight="SemiBold" TextWrapping="Wrap" Margin="0,0,0,8"/>
              <DockPanel LastChildFill="True">
                <Button x:Name="SubmitPrompt" Content="Continue" Style="{StaticResource Primary}" DockPanel.Dock="Right" IsDefault="True"/>
                <Button x:Name="CancelPrompt" Content="Skip" DockPanel.Dock="Right" Margin="8,0,5,0"/>
                <TextBox x:Name="Answer" VerticalContentAlignment="Center" Margin="0,2" AutomationProperties.LabeledBy="{Binding ElementName=PromptText}"/>
              </DockPanel>
            </StackPanel>
            <StackPanel Grid.Row="4" Orientation="Horizontal" Margin="-2,14,0,-2">
              <Button x:Name="StopDownload" Margin="0,0,8,0" Content="Cancel download" Visibility="Collapsed"/>
              <Button x:Name="CloseLog" Content="Back"/>
              <Button x:Name="UseId" Margin="8,0,0,0" Style="{StaticResource Primary}" Content="Use selected ID" Visibility="Collapsed"/>
              <TextBlock x:Name="IdHint" VerticalAlignment="Center" FontSize="13" Foreground="#425974" Margin="10,0" Visibility="Collapsed" Text="Highlight the exact ID first."/>
            </StackPanel>
          </Grid>
        </Border>
      </Grid>
    </Grid>
  </Grid>
</Window>
'@
    $window = [Windows.Markup.XamlReader]::Parse($markup)
    $window.Content.Background = $window.Background
    $window.Height = [Math]::Min($window.Height, [Windows.SystemParameters]::WorkArea.Height)
    $window.Width = [Math]::Min($window.Width, [Windows.SystemParameters]::WorkArea.Width)
    $ui = @{ Job = $null; Checks = @(); SearchBox = $null; IdBox = $null }
    foreach ($name in 'Nav','TitleText','Subtitle','Body','BodyScroll','Actions','Status','Role','Build',
        'StopDownload','UseId','IdHint','Overlay','TaskTitle','Progress','Log','CloseLog','PromptPanel','PromptText','Answer','SubmitPrompt','CancelPrompt') {
        $ui[$name] = $window.FindName($name)
    }
    $ui.Role.Text = if ($isAdmin) { 'Administrator' } else { 'Standard session' }
    $ui.Build.Text = "Win 11   /   $build   /   PS $($PSVersionTable.PSVersion.Major).$($PSVersionTable.PSVersion.Minor)"
    $ui.Hash = (Get-FileHash -LiteralPath $scriptFile -Algorithm SHA256).Hash
    $timer = [Windows.Threading.DispatcherTimer]::new()
    $timer.Interval = [TimeSpan]::FromMilliseconds(120)

    function Get-Caption($Text, $Size = 14, $Color = '#425974', $Weight = 'Normal') {
        $t = [Windows.Controls.TextBlock]::new()
        $t.Text = $Text
        $t.FontSize = $Size
        $t.Foreground = $Color
        $t.FontWeight = $Weight
        $t.TextWrapping = 'Wrap'
        $t.VerticalAlignment = 'Center'
        return $t
    }
    function Get-Tile($Color = 'White') {
        $tile = [Windows.Controls.Border]::new()
        $tile.Background = $Color
        $tile.BorderThickness = '1'
        $tile.BorderBrush = '#D9E3EC'
        $tile.CornerRadius = '10'
        $tile.Padding = '16,12'
        $tile.Margin = '0,0,0,8'
        $tile.Child = [Windows.Controls.StackPanel]::new()
        return $tile
    }
    function Add-InfoTile($Heading, $Detail, $Tint = 'White') {
        $box = Get-Tile $Tint
        [void]$box.Child.Children.Add((Get-Caption -Text $Heading -Size 15 -Color '#162941' -Weight 'SemiBold'))
        $line = Get-Caption $Detail
        $line.Margin = '0,5,0,1'
        [void]$box.Child.Children.Add($line)
        [void]$ui.Body.Children.Add($box)
    }
    function Add-Choice($Id, $Label, $Status, [bool]$Enabled = $true) {
        $tile = Get-Tile
        $tile.Padding = '13,10'
        $row = [Windows.Controls.DockPanel]::new()
        $badge = Get-Caption -Text $Status -Size 13 -Color $(if ($Enabled) { '#00685E' } else { '#536980' })
        $badge.Margin = '14,0,0,0'
        $badge.MaxWidth = 210
        [Windows.Controls.DockPanel]::SetDock($badge,'Right')
        [void]$row.Children.Add($badge)
        $check = [Windows.Controls.CheckBox]::new()
        $check.Content = Get-Caption -Text $Label -Size 14 -Color '#152C46' -Weight 'SemiBold'
        $check.Tag = $Id
        $check.IsEnabled = $Enabled
        $check.VerticalContentAlignment = 'Center'
        $check.VerticalAlignment = 'Center'
        $check.MinHeight = 24
        $check.Padding = '9,2,0,2'
        $check.Cursor = if ($Enabled) { 'Hand' } else { 'Arrow' }
        [Windows.Automation.AutomationProperties]::SetName($check, "$Label $Status")
        [void]$row.Children.Add($check)
        $ui.Checks += $check
        $tile.Child = $row
        [void]$ui.Body.Children.Add($tile)
    }
    function Add-Action($Label, $Code, [switch]$Primary, $Panel = $ui.Actions) {
        $button = [Windows.Controls.Button]::new()
        $button.Content = $Label
        $button.Tag = $Code
        $button.Margin = '0,0,6,0'
        if ($Primary) { $button.Style = $window.FindResource('Primary') }
        $button.Add_Click({
            try { Invoke-UiAction $this.Tag }
            catch { $ui.Status.Text = $_.Exception.Message }
        })
        [void]$Panel.Children.Add($button)
    }
    function Add-Input($Label) {
        $nameBlock = Get-Caption -Text $Label -Size 14 -Color '#162941' -Weight 'SemiBold'
        $nameBlock.Margin = '1,10,0,6'
        [void]$ui.Body.Children.Add($nameBlock)
        $box = [Windows.Controls.TextBox]::new()
        $box.VerticalContentAlignment = 'Center'
        [Windows.Automation.AutomationProperties]::SetLabeledBy($box,$nameBlock)
        [void]$ui.Body.Children.Add($box)
        return $box
    }


    function Add-Picker($Caption, $Choices) {
        $label = Get-Caption -Text $Caption -Size 14 -Color '#162941' -Weight 'SemiBold'
        $label.Margin = '0,5,0,6'
        [void]$ui.Body.Children.Add($label)
        $combo = [Windows.Controls.ComboBox]::new()
        $combo.MinHeight = 38
        $combo.Padding = '12,7'
        $combo.FontSize = 15
        $combo.Margin = '0,0,0,12'
        $combo.Background = 'White'
        $combo.BorderBrush = '#A9BECE'
        $combo.VerticalContentAlignment = 'Center'
        [Windows.Automation.AutomationProperties]::SetLabeledBy($combo,$label)
        foreach ($key in $Choices.Keys) {
            $entry = [Windows.Controls.ComboBoxItem]::new()
            $entry.Tag = $key
            $entry.Content = $Choices[$key]
            [void]$combo.Items.Add($entry)
        }
        [void]$ui.Body.Children.Add($combo)
        return $combo
    }
    function Add-ToolTile($Heading,$Detail,$Code) {
        $tile = Get-Tile
        $dock = [Windows.Controls.DockPanel]::new()
        $link = [Windows.Controls.StackPanel]::new()
        $link.VerticalAlignment = 'Center'
        $link.Margin = '15,0,0,0'
        Add-Action -Label 'Open' -Code $Code -Panel $link
        [Windows.Automation.AutomationProperties]::SetName($link.Children[0],"Open $Heading")
        [Windows.Controls.DockPanel]::SetDock($link,'Right')
        [void]$dock.Children.Add($link)
        $left = [Windows.Controls.StackPanel]::new()
        [void]$left.Children.Add((Get-Caption -Text $Heading -Size 15 -Color '#162941' -Weight 'SemiBold'))
        $line = Get-Caption $Detail
        $line.Margin = '0,4,0,0'
        [void]$left.Children.Add($line)
        [void]$dock.Children.Add($left)
        $tile.Child = $dock
        [void]$ui.Body.Children.Add($tile)
    }
    function Select-QuickPick([string[]]$Names) {
        $count = 0
        foreach ($check in $ui.Checks) {
            $check.IsChecked = ($check.IsEnabled -and $check.Tag -in $Names)
            if ($check.IsChecked) { $count++ }
        }
        $ui.Status.Text = "$count available choices selected. Review them before applying."
    }
    function Show-ChoiceFile([switch]$Save) {
        $dialog = if ($Save) { [Microsoft.Win32.SaveFileDialog]::new() } else { [Microsoft.Win32.OpenFileDialog]::new() }
        $dialog.Filter = 'ClearStart choices (*.txt)|*.txt'
        $dialog.DefaultExt = '.txt'
        if ($Save) { $dialog.FileName = 'ClearStart-choices.txt' }
        if ($dialog.ShowDialog($window) -ne $true) { return }
        if ([IO.Path]::GetExtension($dialog.FileName) -ine '.txt') { throw 'Use a plain .txt file.' }
        if ($Save) {
            $names = @($ui.Checks | Where-Object { $_.IsChecked } | ForEach-Object { $_.Tag })
            [IO.File]::WriteAllText($dialog.FileName,($names -join ','),[Text.Encoding]::ASCII)
            $ui.Status.Text = 'Saved only the names of the selected preferences.'
        } else {
            $file = [IO.File]::OpenRead($dialog.FileName)
            try {
                if ($file.Length -gt 1024) { throw 'Choice files must be under 1 KB.' }
                $reader = [IO.StreamReader]::new($file)
                $text = $reader.ReadToEnd().Trim()
                $reader.Dispose()
            } finally { $file.Dispose() }
            $items = @(Get-Selection -Names $text -Table $preferences)
            if (!$items.Count) { throw 'This file does not list any performance preferences.' }
            Select-QuickPick $items.Id
        }
    }

    function Show-Page {
        $currentPage = $ui.Nav.SelectedItem.Tag
        $ui.Body.Children.Clear()
        $ui.Actions.Children.Clear()
        $ui.BodyScroll.ScrollToTop()
        $ui.Checks = @()
        $ui.TitleText.Text = $ui.Nav.SelectedItem.Content
        $ui.Status.Text = 'Ready. You can review changes before applying them.'
        $ui.Subtitle.Text = switch ($currentPage) {
            'Overview'    { 'Review this PC before choosing changes. The overview runs locally.' }
            'Performance' { 'Adjust visual effects, sign-in behavior and Explorer for this account.' }
            'Apps'        { 'Select only apps you no longer use. Other Windows accounts keep their copies.' }
            'Services'    { 'Changes affect everyone on this PC. Select a feature only if nobody needs it.' }
            'Software'    { 'Install or upgrade from the WinGet catalog. Review the publisher and exact ID first.' }
            'Updates'     { 'Check Windows and installed applications separately. Both checks use your internet connection.' }
            'Office'      { 'Choose your language, then the edition that matches your Office license.' }
            'PowerPlans'  { 'Select a power plan already available on this PC. Switching affects the whole computer.' }
            'Tools'       { 'Use Windows controls to manage startup, storage, background activity and power.' }
        }
        if ($isAdmin -and $currentPage -in 'Performance','Apps','Software','Office','Tools','PowerPlans') {
            Add-InfoTile -Heading 'Use a standard session' -Detail 'Return to your original window or open the script without administrator rights to work with personal apps and settings.' -Tint '#E9F6F4'
            Add-Action 'Overview' 'Home' -Primary
            return
        }
        if ($currentPage -eq 'Overview') {
            $info = Get-Summary
            $cards = [Windows.Controls.Primitives.UniformGrid]::new()
            $cards.Columns = 3
            foreach ($pair in @(@('SYSTEM DISK', $info.Disk), @('MEMORY IN USE',$info.Memory), @('STARTUP ENTRIES',"$($info.Startup.Count) listed"))) {
                $stat = Get-Tile
                $stat.Margin = '0,0,7,12'
                [void]$stat.Child.Children.Add((Get-Caption -Text $pair[0] -Size 12 -Color '#43607A' -Weight 'SemiBold'))
                $figure = Get-Caption -Text $pair[1] -Size 20 -Color '#102A42' -Weight 'SemiBold'
                $figure.Margin = '0,5,0,3'
                [void]$stat.Child.Children.Add($figure)
                [void]$cards.Children.Add($stat)
            }
            [void]$ui.Body.Children.Add($cards)
            Add-InfoTile -Heading 'Start with apps that slow down sign-in' -Detail 'In Task Manager, open Startup apps and sort by Startup impact. Turn off only apps you recognize and can open later. Keep security, backup and hardware utilities enabled.' -Tint '#E9F6F4'
            $names = $info.Startup -join '   /   '
            if (!$names) { $names = 'No entries found in the standard Run keys.' }
            Add-InfoTile 'Startup registrations' $names
            Add-InfoTile 'What the report covers' 'The report lists optional changes, installed apps and service start modes. The report also checks both Startup folders. Run entries can include disabled items. Task Manager shows their status.'
            Add-Action 'View full report' 'Audit' -Primary
            Add-Action 'Measure load' 'Measure'
            Add-Action 'Task Manager' 'TaskManager'
            Add-Action 'Refresh' 'Refresh'
        }
        elseif ($currentPage -in 'Performance','Services') {
            $svc = $currentPage -eq 'Services'
            $table = if ($svc) { $services } else { $preferences }
            if (!$svc) {
                $ui.DevicePicker = Add-Picker 'Device profile' ([ordered]@{Custom='Custom selection';Laptop='Laptop';Workstation='Workstation';VM='Virtual machine'})
                $ui.DevicePicker.SelectedIndex = 0
                $ui.ProfileHint = Get-Caption -Text 'A profile or quick pick replaces the checked items below. Nothing is applied yet.' -Size 14 -Color '#335771'
                $ui.ProfileHint.Margin = '0,0,0,8'
                [void]$ui.Body.Children.Add($ui.ProfileHint)
                $ui.DevicePicker.Add_SelectionChanged({
                    $id = $ui.DevicePicker.SelectedItem.Tag
                    if ($id -ne 'Custom') { Select-QuickPick $deviceProfiles[$id] }
                    $ui.ProfileHint.Text = switch ($id) {
                        'Laptop' { 'Reduces visual effects, automatic reopening and background clips. Use Power plans for battery settings. Existing sleep and hibernation settings stay intact.' }
                        'Workstation' { 'Reduces sign-in load, game recording and folder size lookups. Keeps thumbnail previews for creative work. Use Measure load while running a heavy task.' }
                        'VM' { 'Reduces redraws, window motion and thumbnail generation. Run inside the guest. Host resources, virtualization drivers and integration services stay unchanged.' }
                        default { 'Customize the checked items below. Nothing is applied yet.' }
                    }
                })
                $quick = [Windows.Controls.WrapPanel]::new()
                $quick.Margin = '0,0,0,10'
                [void]$ui.Body.Children.Add($quick)
                Add-Action -Label 'Faster sign-in' -Code 'SignIn' -Panel $quick
                Add-Action -Label 'Less motion' -Code 'Motion' -Panel $quick
                Add-Action -Label 'Gaming' -Code 'Gaming' -Panel $quick
                Add-Action -Label 'Clear' -Code 'Clear' -Panel $quick
                Add-Action -Label 'Power plans' -Code 'ShowPlans' -Panel $quick
            }
            $hasUndo = $false
            foreach ($item in $table) {
                try {
                    $current = Get-LiveState $item
                    $enabled = $current -cin $item.Allowed
                    $caption = switch ($current) {
                        '0'         { if ($enabled) { 'Available' } else { 'Already set' } }
                        '1'         { if ($enabled) { 'Available' } else { 'Already set' } }
                        'Absent'    { if ($enabled) { 'Windows default' } else { 'No active setting' } }
                        'Delayed'   { 'Delayed start' }
                        default     { $current }
                    }
                    if ($null -ne (Get-SavedState $item)) { $hasUndo = $true }
                    if ($svc) { $label = "$($item.Id)  /  $($item.Label)" } else { $label = $item.Label }
                    Add-Choice -Id $item.Id -Label $label -Status $caption -Enabled $enabled
                } catch { Add-Choice -Id $item.Id -Label $item.Label -Status 'Unavailable' -Enabled $false }
            }
            if ($svc) {
                Add-InfoTile 'No forced stops' 'Only stopped services without dependents can be disabled. A stopped service uses no CPU while idle. Disabling it may offer little performance benefit.'
                if ($isAdmin) {
                    Add-Action 'Review services' 'DisableService' -Primary
                    if ($hasUndo) { Add-Action 'Undo service changes' 'UndoServices' }
                } else { Add-Action 'Open admin window' 'Admin' -Primary; Add-Action 'Preview' 'ServicePreview' }
            } else {
                Add-InfoTile 'Reversible preferences' 'Original values are saved for this account. Sign out and back in if changes are not visible. The file extensions option makes filename endings visible.'
                Add-Action 'Review changes' 'Tune' -Primary
                Add-Action 'Save choices' 'SaveChoices'
                Add-Action 'Load choices' 'LoadChoices'
                if ($hasUndo) { Add-Action 'Undo preferences' 'Undo' }
            }
        }
        elseif ($currentPage -eq 'Apps') {
            foreach ($item in $apps) {
                try {
                    $p = Get-StorePackage $item
                    if ($null -eq $p) { Add-Choice -Id $item.Id -Label $item.Label -Status 'Not installed' -Enabled $false }
                    else { Add-Choice -Id $item.Id -Label $item.Label -Status 'Installed' }
                } catch { Add-Choice -Id $item.Id -Label $item.Label -Status 'Unavailable' -Enabled $false }
            }
            Add-InfoTile -Heading 'Back up app data first' -Detail 'Removing apps can erase local projects, saves and settings. Undo cannot recover them. Some apps may be available again from Microsoft Store.' -Tint '#FFF5E5'
            Add-Action 'Review removal' 'RemoveApps' -Primary
        }
        elseif ($currentPage -eq 'Software') {
            Add-Choice -Id '7zip' -Label '7-Zip' -Status '7zip.7zip'
            Add-Choice -Id 'Notepad++' -Label 'Notepad++' -Status 'Notepad++.Notepad++'
            Add-Choice -Id 'PowerShell' -Label 'PowerShell 7  /  Stable' -Status 'Microsoft.PowerShell'
            $ui.SearchBox = Add-Input 'Search the catalog by name'
            $ui.SearchBox.Add_KeyDown({ if ($_.Key -eq 'Return') { try { Invoke-UiAction 'Search' } catch { $ui.Status.Text = $_.Exception.Message } } })
            $ui.IdBox = Add-Input 'Additional package ID from search results (optional)'
            $ui.IdBox.Margin = '0,0,0,12'
            Add-InfoTile -Heading 'Check before installing' -Detail 'Search returns up to 30 matches. Highlight an exact ID and choose Use selected ID. WinGet checks installer hashes. Only install software and publishers you trust.' -Tint '#E9F6F4'
            Add-Action 'Search' 'Search'
            Add-Action 'Review installation' 'Install' -Primary
        }
        elseif ($currentPage -eq 'Updates') {
            Add-InfoTile -Heading 'Windows Update' -Detail 'Scan for security patches, software updates and drivers. In the admin window you can download or install a reviewed selection.' -Tint '#E9F6F4'
            $winButtons = [Windows.Controls.WrapPanel]::new()
            $winButtons.Margin = '0,0,0,17'
            [void]$ui.Body.Children.Add($winButtons)
            Add-Action -Label 'Check Windows' -Code 'Scan' -Panel $winButtons -Primary
            if ($isAdmin) {
                Add-Action -Label 'Download' -Code 'Download' -Panel $winButtons
                Add-Action -Label 'Install updates' -Code 'UpdateInstall' -Panel $winButtons
                Add-InfoTile 'Review optional updates carefully' 'Use Windows Settings for upgrades, firmware and updates that need interaction. Connect laptops to power and avoid running two update sessions at once.'
                Add-InfoTile 'WinGet app updates' 'Return to the standard window to update installed applications.'
            } else {
                Add-Action -Label 'Open admin window' -Code 'Admin' -Panel $winButtons
                Add-InfoTile 'Application updates with WinGet' 'Check installed apps and highlight a package ID to update one. Choose Review all to recheck the list and confirm eligible upgrades.'
                $ui.UpgradeId = Add-Input 'Exact WinGet ID for a single update'
                $ui.UpgradeId.Margin = '0,0,0,12'
                Add-Action 'Check apps' 'ListUpgrades' -Primary
                Add-Action 'Review one' 'UpgradeOne'
                Add-Action 'Review all' 'UpgradeAll'
            }
            Add-InfoTile 'Before you update' 'Save work and close affected apps. Updates are outside optimizer undo. ClearStart never requests a restart. Windows policy may schedule one.'
            if ($isAdmin) { Add-Action 'Refresh' 'Refresh' }
        }
        elseif ($currentPage -eq 'Office') {
            Add-InfoTile -Heading 'Microsoft offline installer' -Detail 'Download a disk image directly from Microsoft. Setup runs only after a separate confirmation and a Microsoft signature check.' -Tint '#E9F6F4'
            $ui.Locale = Add-Picker '1    Language' $officeLanguages
            $editions = [ordered]@{}
            foreach ($key in $officeProducts.Keys) { $editions[$key] = $officeProducts[$key][0] }
            $ui.Edition = Add-Picker '2    Office edition' $editions
            $ui.Edition.IsEnabled = $false
            $ui.Bits = Add-Picker '3    Setup architecture' ([ordered]@{'64'='64-bit'; '32'='32-bit'})
            $ui.Bits.IsEnabled = $false
            $ui.Bits.SelectedIndex = 0
            $ui.Locale.Add_SelectionChanged({
                $ui.Edition.SelectedIndex = -1
                $ui.Edition.IsEnabled = ($ui.Locale.SelectedIndex -ge 0)
                $ui.Status.Text = 'Next, select your licensed Office edition.'
            })
            $ui.Edition.Add_SelectionChanged({
                $ui.Bits.IsEnabled = ($ui.Edition.SelectedIndex -ge 0)
                if ($ui.Bits.IsEnabled) { $ui.Status.Text = 'Choose a download option. Setup must match any existing Office architecture.' }
            })
            Add-InfoTile 'License and storage' 'Use your own Office license or subscription. The ISO contains both architectures. Allow about 11 GB free for the download and installation. Each download creates a new file.'
            Add-Action 'Download & install' 'OfficeInstall' -Primary
            Add-Action 'Download ISO' 'OfficeDownload'
            Add-Action 'Open folder' 'OfficeFolder'
            $ui.Status.Text = 'Select your language to begin.'
        }
        elseif ($currentPage -eq 'PowerPlans') {
            try {
                $plans = @(Get-PowerPlan)
                $active = @($plans | Where-Object { $_.Active })
                if ($active.Count -ne 1) { throw 'The active plan is unavailable.' }
                Add-InfoTile -Heading "Active plan   /   $($active[0].Name)" -Detail 'Windows and device manufacturers determine which plans are available. Switching plans can affect battery life, heat and sleep timeouts.' -Tint '#E9F6F4'
                $planChoices = [ordered]@{}
                foreach ($plan in $plans) { $planChoices[$plan.Id] = $plan.Name }
                $ui.Plan = Add-Picker 'Existing power plan' $planChoices
                foreach ($entry in $ui.Plan.Items) { if ($entry.Tag -eq $active[0].Id) { $ui.Plan.SelectedItem = $entry } }
                if ($plans.Count -gt 1) { Add-Action 'Review switch' 'ChangePlan' -Primary }
                else { $ui.Status.Text = 'One plan is installed. Open Power mode to review efficiency and performance options.' }
                if (Get-PowerBackup) { Add-Action 'Undo plan' 'UndoPlan' }
            } catch { Add-InfoTile 'Power plans unavailable' $_.Exception.Message }
            Add-ToolTile -Heading 'Laptop' -Detail 'Review brightness, screen timeouts and energy recommendations. Try Best power efficiency on battery.' -Code 'Energy'
            Add-ToolTile -Heading 'Workstation' -Detail 'Use Balanced for routine work. Consider Best performance on AC for demanding jobs if heat and noise are acceptable.' -Code 'Power'
            Add-InfoTile 'Virtual machine' 'The host controls physical power and CPU scheduling. Start with Balanced in the guest. If controls are unavailable, review host or hypervisor policy.'
            Add-Action 'Power mode' 'Power'
            Add-Action 'Refresh' 'Refresh'
        }
        elseif ($currentPage -eq 'Tools') {
            Add-ToolTile -Heading 'Startup apps' -Detail 'Disable optional launchers you can start later. Keep security and backup utilities running.' -Code 'Startup'
            Add-ToolTile -Heading 'Background app permissions' -Detail 'Choose an app, then Advanced options if available. Limiting background use can delay notifications and sync.' -Code 'Background'
            Add-ToolTile -Heading 'Cleanup recommendations' -Detail 'Review large and temporary files. Check each selection before deleting anything.' -Code 'Cleanup'
            Add-ToolTile -Heading 'Storage Sense' -Detail 'Review cleanup schedules, Recycle Bin retention and cloud file settings before enabling automatic cleanup.' -Code 'Storage'
            Add-ToolTile -Heading 'Power and battery' -Detail 'Best performance may help plugged-in workloads. It can increase heat and battery use.' -Code 'Power'
            Add-ToolTile -Heading 'Windowed game optimizations' -Detail 'Try this for compatible DirectX 10 and 11 games in windowed or borderless mode. Restart the game to test it.' -Code 'Graphics'
            Add-ToolTile -Heading 'Search indexing' -Detail 'Review indexed locations. Narrowing the index can reduce disk use and leave some files out of search results.' -Code 'Indexing'
            Add-ToolTile -Heading 'Optimize drives' -Detail 'Review the built-in optimization schedule. Windows chooses the appropriate method for each drive type.' -Code 'Drives'
            Add-ToolTile -Heading 'Visual effects' -Detail 'Adjust animations, shadows and thumbnail previews with the classic Performance Options dialog.' -Code 'Visual'
            Add-ToolTile -Heading 'Game Mode' -Detail 'Review gaming optimizations. If frame pacing changes, compare the same game with this setting on and off.' -Code 'GameSettings'
            Add-ToolTile -Heading 'Game capture' -Detail 'Review recording duration, frame rate and quality. Recording consumes disk space and processing time.' -Code 'Capture'
            Add-ToolTile -Heading 'Update bandwidth' -Detail 'Limit background update traffic on slower connections. Lower limits can delay downloads.' -Code 'Bandwidth'
            Add-ToolTile -Heading 'Optional updates' -Detail 'Look for relevant driver fixes. Install only updates appropriate for your hardware.' -Code 'Drivers'
            Add-ToolTile -Heading 'Windows Security' -Detail 'Check protection status and use Virus & threat protection to scan for unwanted software.' -Code 'Security'
            Add-ToolTile -Heading 'Resource Monitor' -Detail 'Identify sustained CPU, memory, network or disk activity when an application feels slow.' -Code 'Monitor'
            Add-Action 'Measure load' 'Measure' -Primary
            Add-Action 'Task Manager' 'TaskManager'
            $ui.Status.Text = 'Open launches a Windows Settings page. You control what changes there.'
        }
    }


    # A worker runspace keeps Windows responsive while WinGet or Windows Update runs.
    # Check the locked file before each action, including read-only requests.
    function Invoke-UiTask($Title, [hashtable]$Options) {
        if ($null -ne $ui.Job) { return }
        if ((Get-FileHash -LiteralPath $scriptFile -Algorithm SHA256).Hash -cne $ui.Hash) {
            throw 'The script changed on disk. Close this window and verify your copy.'
        }
        $ui.Channel = [hashtable]::Synchronized(@{
            Lines = [Collections.Concurrent.ConcurrentQueue[string]]::new()
            Ready = [Threading.ManualResetEventSlim]::new($false)
            Question = ''; Answer = ''; Downloading = $false; StopDownload = $false; Percent = 0
        })
        $Options.UiChannel = $ui.Channel
        $job = $null
        try {
            $job = New-UiWorker -EntryAst $entryAst -Options $Options
            $ui.Handle = $job.BeginInvoke()
        } catch {
            if ($job) { $job.Dispose() }
            $ui.Channel.Ready.Dispose()
            throw
        }
        $ui.Job = $job
        $ui.Title = $Title
        $ui.Nav.IsEnabled = $false
        $ui.Body.IsEnabled = $false
        $ui.Actions.IsEnabled = $false
        $ui.TaskTitle.Text = $Title
        $ui.Log.Clear()
        $ui.UseId.Visibility = 'Collapsed'
        $ui.IdHint.Visibility = 'Collapsed'
        $ui.Log.TextWrapping = if ($Title -in 'WinGet search','Available app upgrades') { 'NoWrap' } else { 'Wrap' }
        $ui.Log.HorizontalScrollBarVisibility = if ($Title -in 'WinGet search','Available app upgrades') { 'Auto' } else { 'Disabled' }
        $ui.Progress.IsIndeterminate = $true
        $ui.Progress.Value = 0
        $ui.CloseLog.IsEnabled = $false
        $ui.Overlay.Visibility = 'Visible'
        $ui.PromptPanel.Visibility = 'Collapsed'
        [void]$ui.Log.Focus()
        $timer.Start()
    }
    function Invoke-UiAction([string]$Code) {
        $chosen = @($ui.Checks | Where-Object { $_.IsChecked -eq $true } | ForEach-Object { $_.Tag })
        if ($Code -eq 'Install' -and $ui.IdBox.Text.Trim()) { $chosen += $ui.IdBox.Text.Trim() }
        if (!$chosen.Count -and $Code -in 'Tune','RemoveApps','Install','DisableService','ServicePreview','SaveChoices') {
            $ui.Status.Text = 'Select at least one available option first.'
            return
        }
        if ($Code -in 'SignIn','Motion','Gaming','Clear','LoadChoices') { $ui.DevicePicker.SelectedIndex = 0 }
        switch ($Code) {
            'SignIn'      { Select-QuickPick @('RestartApps','RestoreFolders') }
            'Motion'      { Select-QuickPick @('Transparency','Taskbar','Windows','DragOutline') }
            'Gaming'      { Select-QuickPick @('GameMode','Recording','Taskbar','Windows') }
            'Clear'       { Select-QuickPick @() }
            'SaveChoices' { Show-ChoiceFile -Save }
            'LoadChoices' { Show-ChoiceFile }
            'Measure'     { Invoke-UiTask 'Resource use' @{ MeasureLoad = $true } }
            'ShowPlans'   { $ui.Nav.SelectedItem = $ui.Nav.Items | Where-Object { $_.Tag -eq 'PowerPlans' } }
            'ChangePlan'  { Invoke-UiTask 'Switch power plan' @{ PowerPlan=$ui.Plan.SelectedItem.Tag; Apply=$true } }
            'UndoPlan'    { Invoke-UiTask 'Restore power plan' @{ PowerPlan='Undo'; Apply=$true } }
            'Drives'      { Start-Process -FilePath "$systemDir\dfrgui.exe" -WindowStyle Normal }
            'Monitor'     { Start-Process -FilePath "$systemDir\resmon.exe" -WindowStyle Normal }
            'Visual'      { Start-Process -FilePath "$systemDir\SystemPropertiesPerformance.exe" -WindowStyle Normal }
            'Capture'     { Start-Process -FilePath 'ms-settings:gaming-gamedvr' }
            'GameSettings'{ Start-Process -FilePath 'ms-settings:gaming-gamemode' }
            'Energy'      { Start-Process -FilePath 'ms-settings:energyrecommendations' }
            'Bandwidth'   { Start-Process -FilePath 'ms-settings:delivery-optimization-advanced' }
            'Drivers'     { Start-Process -FilePath 'ms-settings:windowsupdate-optionalupdates' }
            'Security'    { Start-Process -FilePath 'ms-settings:windowsdefender' }
            'Startup'     { Start-Process -FilePath 'ms-settings:startupapps' }
            'Background'  { Start-Process -FilePath 'ms-settings:appsfeatures' }
            'Cleanup'     { Start-Process -FilePath 'ms-settings:storagerecommendations' }
            'Storage'     { Start-Process -FilePath 'ms-settings:storagepolicies' }
            'Power'       { Start-Process -FilePath 'ms-settings:powersleep' }
            'Graphics'    { Start-Process -FilePath 'ms-settings:display-advancedgraphics' }
            'Indexing'    { Start-Process -FilePath 'ms-settings:search' }
            'Home'        { $ui.Nav.SelectedIndex = 0 }
            'Refresh'     { Show-Page }
            'TaskManager' { Start-Process -FilePath "$systemDir\Taskmgr.exe" -WindowStyle Normal }
            'Admin' {
                $destination = $ui.Nav.SelectedItem.Tag
                if ($destination -notin 'Services','Updates' -or $isAdmin) { return }
                if ((Get-FileHash -LiteralPath $scriptFile -Algorithm SHA256).Hash -cne $ui.Hash) {
                    throw 'Script changed. Verify your copy before opening another window.'
                }
                # Explicit user click and Windows UAC. The new window starts with no selections.
                $launch = '-NoLogo -NoProfile -STA -File "{0}" -Page {1}' -f $scriptFile,$destination
                Start-Process -FilePath "$systemDir\WindowsPowerShell\v1.0\powershell.exe" -ArgumentList $launch -Verb RunAs -WindowStyle Normal
                $ui.Status.Text = 'Make your selection in the new administrator window.'
            }
            'Audit'          { Invoke-UiTask 'PC report' @{ Audit = $true } }
            'Tune'           { Invoke-UiTask 'Review preferences' @{ Tune = $chosen; Apply = $true } }
            'Undo'           { Invoke-UiTask 'Restore preferences' @{ Undo = $true; Apply = $true } }
            'RemoveApps'     { Invoke-UiTask 'Review removal' @{ RemoveApps = $chosen; Apply = $true } }
            'ServicePreview' { Invoke-UiTask 'Service preview' @{ DisableService = $chosen } }
            'DisableService' { Invoke-UiTask 'Review services' @{ DisableService = $chosen; Apply = $true } }
            'UndoServices'   { Invoke-UiTask 'Restore services' @{ UndoServices = $true; Apply = $true } }
            'Install'        { Invoke-UiTask 'Review software' @{ Install = $chosen; Apply = $true } }
            'Search' {
                if (!$ui.SearchBox.Text.Trim()) { $ui.Status.Text = 'Enter a search term first.'; return }
                Invoke-UiTask 'WinGet search' @{ Search = $ui.SearchBox.Text.Trim() }
            }
            'ListUpgrades'   { Invoke-UiTask 'Available app upgrades' @{ Upgrade = 'List' } }
            'UpgradeOne' {
                $id = Resolve-PackageId $ui.UpgradeId.Text.Trim()
                Invoke-UiTask 'Review app upgrade' @{ Upgrade = $id; Apply = $true }
            }
            'UpgradeAll' { Invoke-UiTask 'Review all upgrades' @{ Upgrade = 'All'; Apply = $true } }
            'OfficeFolder' {
                if (![IO.Directory]::Exists($officeFolder)) { $ui.Status.Text = 'No Office download folder yet.'; return }
                $explorerExe = [IO.Path]::Combine([Environment]::GetFolderPath('Windows'),'explorer.exe')
                Start-Process -FilePath $explorerExe -ArgumentList ('"{0}"' -f $officeFolder) -WindowStyle Normal
            }
            { $_ -in 'OfficeInstall','OfficeDownload' } {
                if ($ui.Locale.SelectedIndex -lt 0 -or $ui.Edition.SelectedIndex -lt 0 -or $ui.Bits.SelectedIndex -lt 0) {
                    $ui.Status.Text = 'Select your language, Office edition and setup architecture first.'
                    return
                }
                Invoke-UiTask 'Microsoft Office' @{
                    Office = $ui.Edition.SelectedItem.Tag
                    Language = $ui.Locale.SelectedItem.Tag
                    OfficeBitness = $ui.Bits.SelectedItem.Tag
                    DownloadOnly = ($Code -eq 'OfficeDownload')
                    Apply = $true
                }
            }
            'Scan'           { Invoke-UiTask 'Check for updates' @{ Updates = 'Scan' } }
            'Download'       { Invoke-UiTask 'Download updates' @{ Updates = 'Download'; Apply = $true } }
            'UpdateInstall'  { Invoke-UiTask 'Install updates' @{ Updates = 'Install'; Apply = $true } }
        }
    }
    function Send-UiReply([string]$Reply) {
        if ($ui.PromptPanel.Visibility -ne 'Visible') { return }
        $ui.PromptPanel.Visibility = 'Collapsed'
        $ui.Progress.IsIndeterminate = $true
        $ui.Channel.Answer = $Reply
        $ui.Channel.Ready.Set()
    }
    function Receive-UiLine {
        $line = ''
        $newText = [Text.StringBuilder]::new()
        while ($ui.Channel.Lines.TryDequeue([ref]$line)) { [void]$newText.AppendLine($line) }
        if ($newText.Length) {
            $ui.Log.AppendText($newText.ToString())
            $ui.Log.ScrollToEnd()
        }
    }
    function Receive-UiResult {
        if ($null -eq $ui.Job) { return }
        Receive-UiLine
        if ($ui.Channel.Downloading) {
            $ui.Progress.IsIndeterminate = $false
            $ui.Progress.Value = $ui.Channel.Percent
            $ui.StopDownload.Visibility = 'Visible'
            $ui.StopDownload.IsEnabled = !$ui.Channel.StopDownload
        } elseif ($ui.StopDownload.Visibility -eq 'Visible') {
            $ui.StopDownload.Visibility = 'Collapsed'
            $ui.Progress.IsIndeterminate = $true
        }
        if ($ui.Channel.Question) {
            Receive-UiLine
            $ui.PromptText.Text = $ui.Channel.Question
            $ui.Channel.Question = ''
            $ui.Progress.IsIndeterminate = $false
            $ui.Answer.Clear()
            $ui.PromptPanel.Visibility = 'Visible'
            [void]$ui.Answer.Focus()
        }
        if (!$ui.Handle.IsCompleted) { return }
        $timer.Stop()
        $status = 'Finished'
        try {
            Receive-UiLine
            [void]$ui.Job.EndInvoke($ui.Handle)
            if ($ui.Job.HadErrors) {
                foreach ($err in $ui.Job.Streams.Error) { $ui.Log.AppendText("$err" + [Environment]::NewLine) }
                $status = 'Review messages'
            }
        } catch {
            $status = 'Review messages'
            $ui.Log.AppendText($_.Exception.GetBaseException().Message + [Environment]::NewLine)
        } finally {
            $ui.Job.Dispose()
            $ui.Job = $null
            $ui.Channel.Ready.Dispose()
            $ui.PromptPanel.Visibility = 'Collapsed'
            $ui.Progress.IsIndeterminate = $false
            $ui.Progress.Value = 100
            $ui.TaskTitle.Text = "$($ui.Title)   /   $status"
            $ui.CloseLog.IsEnabled = $true
            [void]$ui.CloseLog.Focus()
            if ($ui.Title -in 'WinGet search','Available app upgrades') {
                $ui.UseId.Visibility = 'Visible'
                $ui.IdHint.Visibility = 'Visible'
                $ui.IdHint.Text = 'Highlight the exact ID first.'
                $ui.Log.ScrollToHome()
            } elseif ($ui.Title -eq 'PC report') { $ui.Log.ScrollToHome() }
            else { $ui.Log.ScrollToEnd() }
        }
    }
    $ui.StopDownload.Add_Click({ $ui.Channel.StopDownload = $true; $ui.StopDownload.IsEnabled = $false })
    $ui.UseId.Add_Click({
        try {
            $id = Resolve-PackageId $ui.Log.SelectedText.Trim()
            $field = if ($ui.Title -eq 'Available app upgrades') { $ui.UpgradeId } else { $ui.IdBox }
            $field.Text = $id
            $ui.CloseLog.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Button]::ClickEvent))
            [void]$field.Focus()
        } catch { $ui.IdHint.Text = 'Select one complete ID.' }
    })
    $timer.Add_Tick({ Receive-UiResult })
    $ui.SubmitPrompt.Add_Click({ Send-UiReply $ui.Answer.Text })
    $ui.CancelPrompt.Add_Click({ Send-UiReply '' })
    $ui.CloseLog.Add_Click({
        $ui.Overlay.Visibility = 'Collapsed'
        $ui.Nav.IsEnabled = $true
        $ui.Actions.IsEnabled = $true
        $ui.Body.IsEnabled = $true
        if ($ui.Nav.SelectedItem.Tag -notin 'Software','Updates','Office') { Show-Page }
        [void]$ui.Nav.Focus()
    })
    $window.Add_Closing({
        if ($null -ne $ui.Job) {
            $_.Cancel = $true
            [void][Windows.MessageBox]::Show($window,'Skip any open prompt or wait for the current operation to finish.','Operation in progress')
        }
    })
    foreach ($navItem in $ui.Nav.Items) {
        if ($navItem.Tag -eq $InitialPage) { $ui.Nav.SelectedItem = $navItem; break }
    }
    $ui.Nav.Add_SelectionChanged({ try { Show-Page } catch { $ui.Status.Text = $_.Exception.Message } })
    Show-Page
    [void]$window.ShowDialog()
}


# CLI and graphical actions use the same permission checks and validation.
$mode = $PSCmdlet.ParameterSetName
if ($Gui -or $mode -eq 'Gui') {
    if ($WhatIfPreference) { Write-Note 'What if: open the optimizer window.'; return }
    $entryAst = $MyInvocation.MyCommand.ScriptBlock.Ast
    # Deny edits and replacement while the UI or its worker runspaces use this file.
    $guard = [IO.File]::Open($scriptFile, 'Open', 'Read', 'Read')
    try { Show-Optimizer -InitialPage $Page } finally { $guard.Dispose() }
    return
}
if ($Audit) { Show-Audit; return }
if ($mode -eq 'Plans') {
    if ($isAdmin) { throw 'Manage power plans from a standard session.' }
    $changePlan = $Apply -and $PowerPlan -ne 'List' -and $PSCmdlet.ShouldProcess($PowerPlan,'Switch active Windows power plan')
    Invoke-PowerPlan -Choice $PowerPlan -Commit:$changePlan
    return
}
if ($mode -eq 'Device') {
    $Tune = $deviceProfiles[$Device]
    Write-Note "Device profile   /   $Device"
    $mode = 'Tune'
}
if ($MeasureLoad) { Show-ResourceUse; return }
if ($mode -eq 'Office') {
    $media = Get-OfficeMedia -Product $Office -Locale $Language
    $purpose = if ($DownloadOnly) { 'Download ISO only' } else { 'Download ISO and review setup' }
    Write-Note "$purpose   /   $($media.Name)   /   $($media.Language)   /   $OfficeBitness-bit setup"
    Write-Note $media.Uri.AbsoluteUri
    Write-Note "Destination   $officeFolder"
    if (!$Apply -or !$PSCmdlet.ShouldProcess($media.Name,$purpose)) { Write-Note 'Preview only. Nothing downloaded.'; return }
    if ($isAdmin) { throw 'Launch Office from a standard session. Microsoft Setup requests elevation if needed.' }
    Write-Note 'The Microsoft image is several GB. Use a reliable connection and a valid license for the edition shown.'
    if ((Read-Answer 'Type DOWNLOAD to fetch this Office image from Microsoft') -cne 'DOWNLOAD') {
        Write-Note 'Download cancelled.'
        return
    }
    $image = Receive-OfficeImage $media
    if ($null -ne $image -and !$DownloadOnly) { Invoke-OfficeSetup -Image $image -Bits $OfficeBitness }
    return
}
if ($mode -eq 'Upgrade') {
    if ($isAdmin) { throw 'Check application upgrades from a standard session.' }
    $description = if ($Apply -and $Upgrade -ne 'List') { 'Review and upgrade installed applications' } else { 'List eligible application upgrades' }
    if ($PSCmdlet.ShouldProcess('WinGet community repository',$description)) {
        Invoke-AppUpgrade -Choice $Upgrade -Commit:$Apply
    }
    return
}
if ($mode -eq 'Search') {
    if ($isAdmin) { throw 'Search for and install programs from a standard session.' }
    if ($PSCmdlet.ShouldProcess('WinGet community repository','Search the online catalog')) {
        if (Find-WinGetPackage $Search.Trim()) {
            Write-Note 'Copy an exact ID from the Id column to review it under Get software or with -Install.'
        }
    }
    return
}
if ($mode -eq 'Updates') {
    if (!$Apply) { $Updates = 'Scan' }
    if ($Updates -ne 'Scan' -and !$isAdmin) { throw 'Use an administrator session to download or install Windows updates.' }
    if ($PSCmdlet.ShouldProcess('Configured Windows Update source', "$Updates updates")) {
        Invoke-UpdateTask -Mode $Updates
    }
} else {
    $restore = $Undo -or $UndoServices
    $machineScope = $mode -in 'Services','UndoServices'
    $action = switch ($mode) {
        'Tune'         { 'Change user preferences' }
        'Undo'         { 'Restore user preferences' }
        'Services'     { 'Disable stopped services for all users' }
        'UndoServices' { 'Restore service start modes for all users' }
        'Remove'       { 'Uninstall apps for this user' }
        'Install'      { 'Install or upgrade via WinGet' }
    }
    $selected = @(switch ($mode) {
        'Tune'         { Get-Selection $Tune $preferences }
        'Undo'         { if ($Undo) { $preferences } }
        'Services'     { Get-Selection $DisableService $services }
        'UndoServices' { if ($UndoServices) { $services } }
        'Remove'       { Get-Selection $RemoveApps $apps }
        'Install'      { Get-Selection $Install $null }
    })
    if ($selected.Count -eq 0) { throw 'Select at least one item.' }
    if ($Apply -and $machineScope -and !$isAdmin) { throw 'Use an administrator window to change services.' }
    if ($Apply -and !$machineScope -and $isAdmin) { throw 'Use a standard user window for personal preferences and apps.' }
    $description = if ($mode -eq 'Install') { $selected -join ', ' } else { $selected.Id -join ', ' }
    $commit = $Apply -and $PSCmdlet.ShouldProcess($description, $action)
    Write-Note "$action   /   $description"
    if (!$commit) { Write-Note 'Preview only. Nothing will change.' }
    $reviewed = @{}
    if ($mode -eq 'Remove') {
        Write-Note 'Close these apps and save your work. Local app data can be erased. Undo cannot reinstall apps.'
        foreach ($item in $selected) { $reviewed[$item.Id] = Invoke-AppRemoval $item -PassThru }
        $selected = @($selected | Where-Object { $reviewed[$_.Id] })
        if (!$selected.Count) { Write-Note 'No eligible packages to remove.'; return }
        if (!$commit) { return }
        if ((Read-Answer 'Type REMOVE to uninstall the listed apps for this user') -cne 'REMOVE') {
            Write-Note 'Cancelled. No apps were removed.'
            return
        }
    }
    if ($mode -notin 'Install','Remove' -and $commit -and $null -ne $UiChannel) {
        foreach ($item in $selected) {
            try {
                $before = Get-LiveState $item
                Invoke-PreferenceChange -Item $item -Restore:$restore
                $reviewed[$item.Id] = $before
            } catch { Write-Note "Skipped $($item.Id) - $($_.Exception.Message)" }
        }
        $selected = @($selected | Where-Object { $reviewed.ContainsKey($_.Id) })
        if (!$selected.Count) { Write-Note 'No eligible changes.'; return }
        if ((Read-Answer 'Review the changes above. Type APPLY to proceed') -cne 'APPLY') {
            Write-Note 'Cancelled. No settings were changed.'
            return
        }
    }
    foreach ($item in $selected) {
        try {
            if ($mode -eq 'Install') {
                if ($commit) { Install-SelectedPackage $item }
                else { Write-Note "  $item   /   Latest applicable version from winget" }
            } elseif ($mode -eq 'Remove') { Invoke-AppRemoval -Item $item -Commit -Expected $reviewed[$item.Id] }
            else {
                if ($reviewed.ContainsKey($item.Id) -and (Get-LiveState $item) -cne $reviewed[$item.Id]) {
                    throw "Skipped $($item.Id). State changed after review."
                }
                Invoke-PreferenceChange -Item $item -Restore:$restore -Commit:$commit
            }
        } catch { Write-Problem $_.Exception.Message }
    }
    if ($commit -and $mode -in 'Undo','Tune') { Write-Note 'Some effects refresh at the next sign-in.' }
}
if ($script:failed) { throw 'One or more items need attention. See the messages above.' }
