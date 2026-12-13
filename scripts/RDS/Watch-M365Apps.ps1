#Requires -Version 5.1
<#
.SYNOPSIS
    Watchdog for new Teams, new Outlook, Copilot, Snipping Tool and Photos on a session
    host: tests them with our own account (itceadmin) and for every signed-in user,
    repairs what is broken - on the host and in that user's own session - and reports
    to an n8n webhook.

.DESCRIPTION
    Runs as a scheduled task under System (install it with -Install). Each run:

      0. Crashes     Every crash (Application Error 1000) and every hang that ended in
                     a close (Application Hang 1002) of the watched apps
                     since the last run, from the Application log - for every user on
                     the host, customers included. Grouped per app, module and
                     exception code. Reported, not repaired: a customer's app is never
                     restarted for them. Our own account's app is started again in
                     step 2 when it is no longer running.
      1. Host        Teams, new Outlook, Snipping Tool and Photos are provisioned for
                     all users, and Copilot - the new, unified Microsoft Copilot app
                     only, not the old Microsoft 365 Copilot app (MicrosoftOfficeHub)
                     - is installed
                     machine-wide by Edge Update: its copilotapp.exe is on disk and a
                     Start menu entry for all users points at it. Without that no new
                     profile, customer or ours, gets the app.
      1a. Update     Every -UpdateHours: the newest Teams and new Outlook are
                     provisioned on the host (Repair-AppxPackageStore.ps1 -Latest
                     -Provision: Teams from Microsoft's config service, Outlook the
                     newest build seen on this host or in a profile - only ever newer,
                     signature-checked), and Edge Update is asked to check now for the
                     unified Copilot app. Every run: when our own account has an older
                     build than the host provisions and the app is closed, it is
                     registered again from the provisioned main package in our session -
                     a build that does not register is found by us, not by a customer
                     at their next sign-in. It is not started for it, and an app that
                     is open is not closed for it: it is updated at a run where it is
                     closed. Customers are not updated here: Windows gives them the
                     new build at their next sign-in - except a customer on a Photos or
                     Snipping Tool build older than the host provisions (OldBuild, steps
                     2b and 3), which makes the registration fail for everyone.
                     A new build on the host - from this step or on its own - is
                     reported once, with what it was before. Snipping Tool and Photos
                     are not updated here: the Store keeps them current, and there is
                     no feed or installer to provision a newer build from.
      2. Accounts    For each watched account signed in on this host (the owner of an
                     explorer.exe), per app: the package is registered for that user,
                     its files are there and its status is Ok - for Copilot its
                     identity package, when the host has one (its files are
                     machine-wide). An app that is not running is only started when
                     they tried to open it themselves in the last 30 minutes and
                     Windows refused (as for a customer in step 3): then it is
                     repaired, opened for them (shell:AppsFolder\<AUMID>, or
                     copilotapp.exe itself, through a one-off task in the user's own
                     session), must still be running 15 seconds later, and stays open.
                     Otherwise it was closed or is not in use and is left closed -
                     after an update or a repair too: the account may be someone's
                     working session. Nothing that runs is ever closed, for an update
                     either.
      2b. Users      Every other signed-in user (customers), once signed in for 10
                     minutes: the same registration check, without starting anything.
                     For Photos and Snipping Tool, for every user ours included: a
                     build older than the one the host provisions is a finding
                     (OldBuild) - while one user holds it, every registration of the
                     provisioned build fails for everyone signed in (0x80073CF9 with
                     0x80070490).
                     And every attempt since the last run, by any user, to open one of
                     the apps that Windows refused (TWinUI 5961), and every failed
                     registration of their packages (AppXDeploymentServer 401/404,
                     minus "close the app first" and "already installed"), with the
                     user it happened to.
      2c. Announce   Something new is wrong: Get-M365AppsLog.ps1 collects the evidence for
                     the users and apps concerned into Diag\ (a zip, kept $LogDays days),
                     and a "repairing" report goes to n8n naming every user, before
                     anything is changed. The same problem again is not announced or
                     collected again within -RenotifyHours.
      3. Repair      A problem of one customer only in their session (below). The host
                     only when it is more than that one user - the host itself, our own
                     account (the test for the whole host), or the same app at two or
                     more customers: Repair-AppxPackageStore.ps1 -Provision (Microsoft's
                     installers, signature-checked), at most once per
                     -RepairCooldownHours. Snipping Tool and Photos have no installer:
                     when one is not provisioned it is provisioned again from the
                     Microsoft-signed package files in <WorkingDir>\Packages (signature
                     checked, a Deprovisioned marker backed up to .reg and removed) -
                     never from the installed folder, which Windows refuses; without
                     the files it says where they go. Then per user, in
                     that user's own session
                     (a one-off task running a headless console, so nothing appears):
                     a package that is not registered, is broken or would not open is
                     registered again by family name - for a customer only while the
                     app is not running for them, at most once per -RepairCooldownHours
                     per user and app, and never reset. In our own account an app that
                     does not start is reset (Reset-AppxPackage), also at most once per
                     -RepairCooldownHours. An OldBuild is handled first: the
                     provisioned main package registered from its own manifest in
                     their session, only while the app is closed (nothing is closed for
                     it), once per -RepairCooldownHours of its own. A failed
                     registration that left the user registered and Ok on the current
                     build is not repaired again - nothing to do. Nothing is closed or
                     removed for a customer - no -RemoveOld, no -Latest. A user who tried to
                     open the app themselves (TWinUI 5961) in the last 30 minutes gets it
                     opened in their session once it is registered again, unless
                     -NoUserLaunch. Nothing else is ever started for a customer; an
                     attempt in the first 2 minutes after sign-in is autostart and does
                     not count.
      4. Read back   Steps 1, 2 and 2b's registration check again; a user's failure
                     counts as repaired when the package is registered and Ok for them
                     afterwards.
      5. Report      A JSON POST to -WebhookUrl when something is wrong, was repaired,
                     recovered on its own, or crashed at least -CrashThreshold times -
                     not on every healthy run. A problem that stays is reported again
                     after -RenotifyHours.

    An account that is not signed in on this host is skipped: its packages live in its
    FSLogix container and cannot be tested without it. The watched accounts are
    canaries - keep a session of each open (disconnected is fine) on every host. Every
    report names the user each finding and each repair belongs to.

    -Install copies this script, Repair-AppxPackageStore.ps1 and Get-M365AppsLog.ps1 (from
    the repo checkout, or from GitHub at the commit and SHA-256 pinned below) to
    -WorkingDir, locks that folder to
    System and Administrators, writes the settings to config.json there, and registers
    the task "M365 App Watchdog". The webhook URL and token live only in that file.

.PARAMETER Account
    Accounts to test with, by user name, UPN or DOMAIN\user. Default: itceadmin.
    More than one tests each of them, e.g. -Account itceadmin,itce.user.

.PARAMETER App
    Apps to watch: Teams, Outlook, Copilot, SnippingTool, Photos. Default: all five. An
    installed watchdog keeps the list it was installed with (config.json): install
    it again, or give -App, to watch an app added later.

.PARAMETER User
    At our request, now, for these users only (user name, UPN or DOMAIN\user) and
    -App: per app that is not running for them, register it again in their session
    (by family name - no reset, nothing closed), open it for them, and check that it
    is still running 15 seconds later; when it is not, the crash or failed open of that
    moment is named. No grace after sign-in and no -RepairCooldownHours. Shows every
    app of theirs before and after, and reports to the webhook. A user who is not
    signed in on this host cannot be helped: their apps live in their FSLogix
    container. With -NoRepair (also from config.json) only the before is shown.

.PARAMETER WebhookUrl
    n8n webhook (production URL) the report is POSTed to. Without it the run only logs.

.PARAMETER WebhookToken
    Sent as header X-Watchdog-Token. Match it with Header Auth on the n8n Webhook node.

.PARAMETER IntervalMinutes
    How often the task runs. Default 30. Besides that, the task runs 12 minutes after
    every sign-in (the 10 minutes a fresh sign-in is left alone, plus the start of its
    explorer.exe), 30 seconds after one of the apps would not open (TWinUI 5961),
    crashed or hung (Application Error 1000, Application Hang 1002), and 2 minutes after
    a failed package registration (AppXDeploymentServer 401/404). A trigger while a run
    is busy is dropped; its events are read by the next run.

.PARAMETER RepairCooldownHours
    Minimum time between two host repairs (Repair-AppxPackageStore.ps1), so a problem
    it cannot fix is not retried every run, and between two repairs of the same app for
    the same user - our own account included, so an app that will not start for it is
    not reset every run, each failed start triggering the next. Default 4.

.PARAMETER RenotifyHours
    A problem that stays the same is reported again after this many hours. Default 12.

.PARAMETER UpdateHours
    How often the newest Teams and Outlook are provisioned on the host and Edge Update
    is asked to check for Copilot. Default 6; 0 turns updating off, for our own account
    as well. -NoRepair also leaves everything at the build it is.

.PARAMETER CrashThreshold
    Report crashes and hangs of one app once it reaches this many since the last run.
    Default 1 (every crash); 0 turns crash reporting off. Raise it on a busy pool where
    the odd crash is noise.

.PARAMETER NoRepair
    Test and report only, change nothing.

.PARAMETER NoUserRepair
    Repair the host and our own account, but never run anything in a customer's
    session; their problems are still reported, with their name.

.PARAMETER SkipLaunchTest
    Do not start an app that is not running; only check its registration.

.PARAMETER NoUserLaunch
    After repairing an app a user could not open, do not open it for them.

.PARAMETER NoDiagnostics
    Do not run Get-M365AppsLog.ps1 before a repair.

.PARAMETER Install
    Copy the watchdog to -WorkingDir and register the scheduled task, with the other
    parameters of this call as its settings.

.PARAMETER Uninstall
    Remove the scheduled task and -WorkingDir.

.PARAMETER TestNotification
    Send one test message to the webhook and stop.

.PARAMETER WorkingDir
    Where the watchdog, its settings, state and logs live. Default C:\IT\AppWatchdog.

.EXAMPLE
    # Kris says Copilot does not open: register it again in his session and open it for him
    & 'C:\IT\AppWatchdog\Watch-M365Apps.ps1' -User kris -App Copilot

.EXAMPLE
    # One run now, in this console: what does it find? Repairs only with -NoRepair off.
    .\Watch-M365Apps.ps1 -NoRepair

.EXAMPLE
    # Install on a session host, reporting to n8n
    .\Watch-M365Apps.ps1 -Install -WebhookUrl 'https://n8n.example.com/webhook/m365-apps' -WebhookToken '<token>' -Confirm:$false

.EXAMPLE
    # Check the webhook end to end with the installed settings
    .\Watch-M365Apps.ps1 -TestNotification

.EXAMPLE
    .\Watch-M365Apps.ps1 -Uninstall -Confirm:$false

.NOTES
    Author  : Sjoerd Kanon
    Platform: Windows 11 Enterprise multi-session / Windows Server with FSLogix, run as
              administrator or as System
    Exit    : 0 healthy (or repaired), 1 something still broken or the run failed
#>
[CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'High')]
param (
    [string[]] $Account = @('itceadmin'),
    [ValidateSet('Teams', 'Outlook', 'Copilot', 'SnippingTool', 'Photos')]
    [string[]] $App = @('Teams', 'Outlook', 'Copilot', 'SnippingTool', 'Photos'),
    [string[]] $User,
    [string]   $WebhookUrl,
    [string]   $WebhookToken,
    [ValidateRange(5, 1440)]
    [int]      $IntervalMinutes = 30,
    [ValidateRange(1, 168)]
    [int]      $RepairCooldownHours = 4,
    [ValidateRange(1, 168)]
    [int]      $RenotifyHours = 12,
    [ValidateRange(0, 168)]
    [int]      $UpdateHours = 6,
    [ValidateRange(0, 1000)]
    [int]      $CrashThreshold = 1,
    [switch]   $NoRepair,
    [switch]   $NoUserRepair,
    [switch]   $SkipLaunchTest,
    [switch]   $NoUserLaunch,
    [switch]   $NoDiagnostics,
    [switch]   $Install,
    [switch]   $Uninstall,
    [switch]   $TestNotification,
    [string]   $WorkingDir = 'C:\IT\AppWatchdog'
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

# -- Constants -------------------------------------------------------------------
# Exe: the process name in a crash event. Packaged apps are also matched on the
# package name the event carries.
# Copilot is the new, unified Microsoft Copilot app only (copilotapp.exe, 152.x and up),
# which Edge Update installs machine-wide - not the old Microsoft 365 Copilot app
# (MicrosoftOfficeHub, M365Copilot.exe) or the old Windows Copilot app it replaces. It
# has no package of its own to provision; Packages is filled at run time with the
# identity package it registers for its users, when this host has one (Get-UnifiedCopilot).
# Latest: provisioned at the newest build by Update-HostApp. FromDisk: no installer, so a
# host that does not provision it is provisioned again from the package files in
# <WorkingDir>\Packages (Add-ProvisionFromDisk). Snipping Tool and Photos are that case: the Store
# keeps them current, winget has them only from the msstore source (9MZ95KL8MR0L,
# 9WZDNCRFJBH4), whose download needs an Entra admin, and Repair-AppxPackageStore.ps1
# has no feed or installer for them. Photos is the default app for .jpg: when it does
# not open, neither does a photo attached to a mail.
$Apps = @(
    [PSCustomObject]@{ App = 'Teams';        Packages = @('MSTeams');                     Exe = @('ms-teams.exe');     Repair = 'teams';                  Latest = $true;  FromDisk = $false }
    [PSCustomObject]@{ App = 'Outlook';      Packages = @('Microsoft.OutlookForWindows'); Exe = @('olk.exe');          Repair = 'outlook';                Latest = $true;  FromDisk = $false }
    [PSCustomObject]@{ App = 'Copilot';      Packages = @();                              Exe = @('copilotapp.exe');   Repair = 'copilot';                Latest = $false; FromDisk = $false }
    [PSCustomObject]@{ App = 'SnippingTool'; Packages = @('Microsoft.ScreenSketch');      Exe = @('SnippingTool.exe'); Repair = 'Microsoft.ScreenSketch'; Latest = $false; FromDisk = $true }
    [PSCustomObject]@{ App = 'Photos';       Packages = @('Microsoft.Windows.Photos');    Exe = @('Photos.exe', 'Microsoft.Photos.exe'); Repair = 'Microsoft.Windows.Photos'; Latest = $false; FromDisk = $true }
)
$PublisherId   = '8wekyb3d8bbwe'   # Microsoft's Store publisher id, the same for Teams, Outlook, Snipping Tool and Photos
$CopilotGuid   = '{C50565E9-CCCF-44B4-BA15-5AC5C6569197}'
$CopilotExe    = 'copilotapp.exe'
# The old Copilot packages: never the identity package of the unified app.
$OldCopilotPackages = @('Microsoft.MicrosoftOfficeHub', 'Microsoft.Copilot')
$TaskName      = 'M365 App Watchdog'
$ProbeTaskPath = '\M365AppWatchdog\'
$HostAccount   = '(host)'
$LaunchSeconds = 60
$UserGraceMinutes = 10   # a fresh sign-in is still registering its apps; leave it alone until then
# An app is only opened for a user after a repair when they tried it themselves, recently:
# their last refused open is at most $UserLaunchMinutes old, and not within $AutoStartSeconds
# of signing in - that is the app's own autostart, not the user.
$UserLaunchMinutes = 30
$AutoStartSeconds  = 120
# Deployment results that are not a fault: an update waiting for the app to close
# (0x80073D02), and asking for what is already there (0x80073CFB, 0x80073D06).
$BenignAppxCodes = @('0x80073D02', '0x80073CFB', '0x80073D06')
$LogDays       = 14
# Set before anything can report: Send-Notification reads it, and -TestNotification
# reports before a run has opened its log.
$script:logFile = $null
# Every signed-in user and their apps, as last read (Get-UserStatus): goes with every report.
$script:userStatus = @()
$script:unifiedCopilot     = $null
$script:unifiedCopilotRead = $false
# The repair helper, when it is not next to this script: fetched from this repo at a
# pinned commit and refused unless the SHA-256 matches - the same pin as
# Update-SessionHostImage.ps1. Move both together.
$Helpers = @{
    # devel, 2026-10-10 - also provisions the build the AppX log asks for
    'Repair-AppxPackageStore.ps1' = @{ Folder = 'Device'; Commit = 'abe8202bc90d855328f4f04844a54406968f0f6b'; Hash = 'D990B0DBF4C530F1CA1D3E00444BF18E6D0F1D44E47FB6E1A7627ADCBF715C84' }
    # devel, 2026-10-20 - collects the evidence before a repair (-NoDiagnostics turns it off), Snipping Tool and Photos included
    'Get-M365AppsLog.ps1'         = @{ Folder = 'RDS';    Commit = '1c892a0f67b52d7dbb1e4cad2e3bbada4f7612b1'; Hash = '7A77015B171FFFBBDCA60BACE23DD017DE1ED337D8AA2311F5E84CB8F359FA4F' }
}
$DiagDir = Join-Path $WorkingDir 'Diag'

# -- Output ------------------------------------------------------------------------
function Write-Step { param([string] $Message) Write-Host ''; Write-Host "  $Message" -ForegroundColor Cyan }
function Write-Ok   { param([string] $Message) Write-Host "  [ OK ] $Message" -ForegroundColor Green }
function Write-Skip { param([string] $Message) Write-Host "  [SKIP] $Message" -ForegroundColor DarkGray }
function Write-Warn { param([string] $Message) Write-Host "  [WARN] $Message" -ForegroundColor Yellow }
function Write-Bad  { param([string] $Message) Write-Host "  [FAIL] $Message" -ForegroundColor Red }

function Get-PropertyValue {
    <# Property access that returns $null instead of tripping Set-StrictMode. #>
    param($Object, [string] $Name)
    if ($null -eq $Object) { return $null }
    $prop = $Object.PSObject.Properties[$Name]
    if ($prop) { return $prop.Value }
    return $null
}

function ConvertTo-ScriptCommand {
    <#
        A script call with its parameters as one -Command string. Not -File: that
        hands every argument over as text, so -Confirm:$false arrives as the string
        '$false'. Here PowerShell parses the line itself; strings are single-quoted,
        and the script's exit code is passed on.
    #>
    param([Parameter(Mandatory)] [string] $Path, [System.Collections.IDictionary] $Parameters = @{})
    $quote = { param($s) "'" + ([string] $s -replace "'", "''") + "'" }
    $line  = '& ' + (& $quote $Path)
    foreach ($entry in $Parameters.GetEnumerator()) {
        $value = $entry.Value
        if ($value -is [switch] -or $value -is [bool]) {
            $line += ' -{0}:${1}' -f $entry.Key, ([bool] $value).ToString().ToLower()
        } elseif ($value -is [array]) {
            $line += ' -{0} {1}' -f $entry.Key, (($value | ForEach-Object { & $quote $_ }) -join ',')
        } else {
            $line += ' -{0} {1}' -f $entry.Key, (& $quote $value)
        }
    }
    return $line + '; exit $LASTEXITCODE'
}

# -- Windows PowerShell, 64-bit, elevated --------------------------------------------
# The AppX cmdlets need Windows PowerShell; under WOW64 HKLM lands in WOW6432Node.
$nativeShell = Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe'
if ([Environment]::Is64BitOperatingSystem -and -not [Environment]::Is64BitProcess) {
    $nativeShell = Join-Path $env:WINDIR 'SysNative\WindowsPowerShell\v1.0\powershell.exe'
}
if ($PSVersionTable.PSEdition -eq 'Core' -or ([Environment]::Is64BitOperatingSystem -and -not [Environment]::Is64BitProcess)) {
    & $nativeShell -NoProfile -ExecutionPolicy Bypass -Command (ConvertTo-ScriptCommand -Path $PSCommandPath -Parameters $PSBoundParameters)
    exit $LASTEXITCODE
}
$identity = [Security.Principal.WindowsIdentity]::GetCurrent()
if (-not ([Security.Principal.WindowsPrincipal] $identity).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
    Write-Error 'Administrator rights are required. Run the script as System or from an elevated session.'
    exit 1
}

# -- Settings ------------------------------------------------------------------------
# The task passes nothing but -WorkingDir: everything else comes from config.json,
# and a parameter given on the command line wins over it.
$ConfigPath = Join-Path $WorkingDir 'config.json'
$StatePath  = Join-Path $WorkingDir 'state.json'
$Installed  = (Test-Path $PSScriptRoot) -and ((Resolve-Path $PSScriptRoot).Path.TrimEnd('\') -eq ([IO.Path]::GetFullPath($WorkingDir)).TrimEnd('\'))
if (-not $Install -and (Test-Path $ConfigPath)) {
    $config = Get-Content -Path $ConfigPath -Raw | ConvertFrom-Json
    foreach ($name in 'Account', 'App', 'WebhookUrl', 'WebhookToken', 'RepairCooldownHours', 'RenotifyHours', 'UpdateHours', 'CrashThreshold', 'NoRepair', 'NoUserRepair', 'SkipLaunchTest', 'NoUserLaunch', 'NoDiagnostics') {
        if ($PSBoundParameters.ContainsKey($name)) { continue }
        $value = Get-PropertyValue $config $name
        if ($null -ne $value) { Set-Variable -Name $name -Value $value }
    }
}
$Apps = @($Apps | Where-Object { $_.App -in $App })

# -- Helper --------------------------------------------------------------------------
function Protect-WorkingDir {
    <# System runs what is in -WorkingDir, so only System and Administrators may write to it. #>
    New-Item -ItemType Directory -Path $WorkingDir -Force -WhatIf:$false | Out-Null
    & icacls.exe $WorkingDir /inheritance:r /grant:r '*S-1-5-18:(OI)(CI)F' '*S-1-5-32-544:(OI)(CI)F' | Out-Null
    return $LASTEXITCODE -eq 0
}

function Find-Helper {
    <#
        Next to this script in the installed copy (its locked folder), its own folder
        (..\Device or ..\RDS) in a checkout of the repo, and otherwise GitHub at the
        commit pinned in $Helpers when its SHA-256 matches. Not "next to this script"
        anywhere else: downloaded to a folder such as C:\IT\Setup, whatever sits beside
        it - or in C:\IT\Device - could have been put there by any user, and -Install
        would hand it to System.
    #>
    param([string] $Name)
    if (-not $Helpers.ContainsKey($Name)) { return $null }
    $helper     = $Helpers[$Name]
    $candidates = @()
    if ($Installed) {
        $candidates += Join-Path $PSScriptRoot $Name
    } elseif (Test-Path (Join-Path $PSScriptRoot '..\..\menu.ps1')) {
        $candidates += Join-Path (Join-Path (Split-Path $PSScriptRoot) $helper.Folder) $Name
    }
    foreach ($path in $candidates) {
        if (Test-Path $path) { return $path }
    }

    $url    = 'https://raw.githubusercontent.com/sjkanon/M365-Scripts/{0}/scripts/{1}/{2}' -f $helper.Commit, $helper.Folder, $Name
    $target = Join-Path $WorkingDir $Name
    try {
        New-Item -ItemType Directory -Path $WorkingDir -Force | Out-Null
        [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
        Invoke-WebRequest -Uri $url -OutFile $target -UseBasicParsing
        $hash = (Get-FileHash -Path $target -Algorithm SHA256).Hash
        if ($hash -ne $helper.Hash) {
            throw "SHA-256 is $hash, expected $($helper.Hash) - not used"
        }
        Write-Ok "$Name fetched from GitHub at $($helper.Commit.Substring(0, 7)), SHA-256 verified"
        return $target
    } catch {
        Remove-Item $target -Force -ErrorAction SilentlyContinue
        Write-Bad "$Name from $url - $($_.Exception.Message)"
        return $null
    }
}

function Invoke-Helper {
    <# Run a repo script in its own process, so its exit does not end this one. #>
    param([string] $Name, [System.Collections.IDictionary] $Parameters, [switch] $Quiet)
    $path = Find-Helper $Name
    if (-not $path) { Write-Bad "$Name not found locally and not verified from GitHub - skipped"; return 1 }
    $command = ConvertTo-ScriptCommand -Path $path -Parameters $Parameters
    Write-Step $command
    # -Quiet: the helper keeps its own summary, the watchdog log does not need it twice.
    if ($Quiet) { & $nativeShell -NoProfile -ExecutionPolicy Bypass -Command $command | Out-Null }
    else { & $nativeShell -NoProfile -ExecutionPolicy Bypass -Command $command | Out-Host }
    $code = $LASTEXITCODE
    if ($code -eq 0) { Write-Ok "$Name finished" } else { Write-Warn "$Name exited with $code" }
    return $code
}

# -- Readers -------------------------------------------------------------------------
function Get-EdgeUpdateClientVersion {
    param([string] $Guid)
    foreach ($root in 'HKLM:\SOFTWARE\WOW6432Node\Microsoft\EdgeUpdate\Clients', 'HKLM:\SOFTWARE\Microsoft\EdgeUpdate\Clients') {
        $pv = Get-PropertyValue (Get-ItemProperty (Join-Path $root $Guid) -ErrorAction SilentlyContinue) 'pv'
        if ($pv -and $pv -ne '0.0.0.0') { return $pv }
    }
    return $null
}

function Get-UnifiedCopilot {
    <#
        The unified Copilot app on this host, or $null when Edge Update has not
        installed it. Microsoft documents neither its folder nor whether it registers
        a package per user, so both are looked up rather than assumed:
          Path      copilotapp.exe - from the uninstall entry, App Paths, and the
                    Edge-style folders under Program Files (Microsoft\<app>\Application).
          Package   a package registered for any user whose manifest starts
                    copilotapp.exe (an identity package, as Edge has one) - its name
                    and family, so a user without it can be told apart and repaired.
          Shortcut  the Start menu entry for all users that points at copilotapp.exe.
        Cached for the run: -Refresh after a repair.
    #>
    param([switch] $Refresh)
    if (-not $Refresh -and $script:unifiedCopilotRead) { return $script:unifiedCopilot }
    $script:unifiedCopilotRead = $true
    $script:unifiedCopilot     = $null
    $version = Get-EdgeUpdateClientVersion $CopilotGuid
    if (-not $version) { return $null }

    $candidates = [System.Collections.Generic.List[string]]::new()
    foreach ($root in 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall', 'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall') {
        foreach ($key in @(Get-ChildItem $root -ErrorAction SilentlyContinue)) {
            $props = Get-ItemProperty $key.PSPath -ErrorAction SilentlyContinue
            if ([string] (Get-PropertyValue $props 'DisplayName') -notlike '*Copilot*') { continue }
            $location = [string] (Get-PropertyValue $props 'InstallLocation')
            if ($location) { $candidates.Add((Join-Path $location $CopilotExe)) }
            $icon = ([string] (Get-PropertyValue $props 'DisplayIcon') -split ',')[0].Trim('"')
            if ($icon -like "*\$CopilotExe") { $candidates.Add($icon) }
        }
    }
    $appPath = Get-PropertyValue (Get-ItemProperty "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\$CopilotExe" -ErrorAction SilentlyContinue) '(default)'
    if ($appPath) { $candidates.Add(([string] $appPath).Trim('"')) }
    foreach ($programs in @(${env:ProgramFiles(x86)}, $env:ProgramFiles) | Where-Object { $_ }) {
        foreach ($dir in @(Get-ChildItem (Join-Path $programs 'Microsoft') -Directory -ErrorAction SilentlyContinue)) {
            $candidates.Add((Join-Path $dir.FullName "Application\$CopilotExe"))
        }
    }
    $path = @($candidates | Where-Object { $_ -and (Test-Path -LiteralPath $_) }) | Select-Object -First 1

    $package = $null
    foreach ($pkg in @(Get-AppxPackage -AllUsers -Name '*Copilot*' -ErrorAction SilentlyContinue | Where-Object { $_.Name -notin $OldCopilotPackages })) {
        try {
            $manifest = Read-PackageManifest $pkg
            if (-not $manifest) { continue }
            $exes = @($manifest.Package.Applications.Application | ForEach-Object { ([string] $_.GetAttribute('Executable') -split '[\\/]')[-1] })
            if ($exes -contains $CopilotExe) { $package = $pkg; break }
        } catch { }
    }

    $shortcut = $null
    $startMenu = Join-Path $env:ProgramData 'Microsoft\Windows\Start Menu\Programs'
    try {
        $shell = New-Object -ComObject WScript.Shell
        foreach ($lnk in @(Get-ChildItem -Path $startMenu -Filter '*.lnk' -Recurse -ErrorAction SilentlyContinue)) {
            if ($shell.CreateShortcut($lnk.FullName).TargetPath -like "*\$CopilotExe") { $shortcut = $lnk.FullName; break }
        }
    } catch { }

    $script:unifiedCopilot = [PSCustomObject]@{
        Version  = [string] $version
        Path     = $path
        Package  = if ($package) { $package.Name } else { '' }
        Family   = if ($package) { $package.PackageFamilyName } else { '' }
        Shortcut = $shortcut
    }
    # Its identity package, once known, is matched in events and repaired like Teams' and Outlook's.
    $copilotEntry = @($Apps | Where-Object { $_.App -eq 'Copilot' }) | Select-Object -First 1
    if ($copilotEntry -and $package -and $package.Name -notin $copilotEntry.Packages) { $copilotEntry.Packages = @($package.Name) }
    return $script:unifiedCopilot
}

function Get-UserSession {
    <#
        Everyone signed in on this host: the owner of each explorer.exe, one row per
        user. Watched marks our own accounts, matched on the user name alone, so AD,
        Entra (AzureAD\) and local accounts all count; their Account is the name from
        -Account, a customer's is DOMAIN\user. Since is when that explorer started.
    #>
    $seen = @{}
    foreach ($proc in @(Get-CimInstance -ClassName Win32_Process -Filter "Name = 'explorer.exe'" -ErrorAction SilentlyContinue)) {
        $owner = Invoke-CimMethod -InputObject $proc -MethodName GetOwner -ErrorAction SilentlyContinue
        if (-not $owner -or $owner.ReturnValue -ne 0) { continue }
        # An explorer.exe that closed meanwhile (a sign-out, a restart) answers nothing:
        # skipped, not a failed run.
        $sid = Get-PropertyValue (Invoke-CimMethod -InputObject $proc -MethodName GetOwnerSid -ErrorAction SilentlyContinue) 'Sid'
        if (-not $sid -or $seen.ContainsKey($sid)) { continue }
        $seen[$sid] = $true
        $user    = '{0}\{1}' -f $owner.Domain, $owner.User
        $watched = @($Account | Where-Object { (($_ -split '\\')[-1] -split '@')[0] -ieq $owner.User }) | Select-Object -First 1
        [PSCustomObject]@{
            Account   = if ($watched) { $watched } else { $user }
            User      = $user
            Sid       = $sid
            SessionId = $proc.SessionId
            Since     = $proc.CreationDate
            Watched   = [bool] $watched
        }
    }
}

function Get-AccountSession {
    <# Where a watched account is signed in on this host. #>
    return @(Get-UserSession | Where-Object { $_.Watched })
}

function Resolve-UserName {
    <#
        A SID from an event as a name: a signed-in user, else DOMAIN\user as a session
        names them - so a user is the same finding whether they were signed in at the
        time or not - else the profile folder, else the SID.
    #>
    param([string] $Sid, $Sessions)
    $session = @($Sessions | Where-Object { $_.Sid -eq $Sid }) | Select-Object -First 1
    if ($session) { return $session.Account }
    try { return ([Security.Principal.SecurityIdentifier] $Sid).Translate([Security.Principal.NTAccount]).Value } catch { }
    $profilePath = Get-PropertyValue (Get-ItemProperty "HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\ProfileList\$Sid" -ErrorAction SilentlyContinue) 'ProfileImagePath'
    if ($profilePath) { return Split-Path $profilePath -Leaf }
    return $Sid
}

function Read-PackageManifest {
    <#
        AppxManifest.xml from the package's own folder, $null when there is none. Not
        Get-AppxPackageManifest: run as System it looks the package up for System, which
        has none of the apps registered - every manifest came back empty, and the launch
        test said "its manifest names no executable" for Teams, Outlook and Photos.
    #>
    param($Package)
    $location = [string] (Get-PropertyValue $Package 'InstallLocation')
    if (-not $location) { return $null }
    $path = Join-Path $location 'AppxManifest.xml'
    if (-not (Test-Path -LiteralPath $path)) { return $null }
    return [xml] (Get-Content -LiteralPath $path -Raw -Encoding UTF8)
}

function Get-AppEntry {
    <#
        The AUMID to start and the process name to look for, from the package manifest:
        the first application that shows in Start. Not simply the first one - Teams
        lists MSTeamsRemoteModuleContainer (AppListEntry="none") before MSTeams.
    #>
    param($Package)
    try {
        $manifest = Read-PackageManifest $Package
        if (-not $manifest) { return $null }
        $all      = @($manifest.Package.Applications.Application)
        $entry    = @($all | Where-Object {
                        $visual = @($_.ChildNodes | Where-Object { $_.LocalName -eq 'VisualElements' }) | Select-Object -First 1
                        -not $visual -or $visual.GetAttribute('AppListEntry') -ne 'none'
                    }) | Select-Object -First 1
        # Photos has one application, and it is AppListEntry="none" too.
        if (-not $entry -and $all.Count -eq 1) { $entry = $all[0] }
        if (-not $entry) { return $null }
        $exe      = ([string] $entry.GetAttribute('Executable') -split '[\\/]')[-1]
        if (-not $exe) { return $null }
        return [PSCustomObject]@{
            Aumid = '{0}!{1}' -f $Package.PackageFamilyName, $entry.GetAttribute('Id')
            Exe   = [IO.Path]::GetFileNameWithoutExtension($exe)
        }
    } catch {
        return $null
    }
}

function Get-SessionProcess {
    param($Session, [string] $Exe)
    return @(Get-Process -Name $Exe -ErrorAction SilentlyContinue | Where-Object { $_.SessionId -eq $Session.SessionId })
}

function Invoke-AsUser {
    <#
        Run a command in the user's own session: a one-off scheduled task with that
        user's SID and an interactive token - no password, and it only runs while the
        user is signed in. Waits up to $WaitSeconds for it to finish and returns its
        result code; the task is removed either way.
    #>
    param($Session, [string] $Execute, [string] $Argument, [int] $WaitSeconds = 120)
    $name = 'Probe-' + [guid]::NewGuid().ToString('N').Substring(0, 8)
    try {
        $principal = New-ScheduledTaskPrincipal -UserId $Session.Sid -LogonType Interactive -RunLevel Limited
        $action    = New-ScheduledTaskAction -Execute $Execute -Argument $Argument
        $settings  = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -ExecutionTimeLimit (New-TimeSpan -Minutes 10)
        Register-ScheduledTask -TaskName $name -TaskPath $ProbeTaskPath -Action $action -Principal $principal -Settings $settings -Force | Out-Null
        $started = Get-Date
        Start-ScheduledTask -TaskName $name -TaskPath $ProbeTaskPath
        $deadline = $started.AddSeconds($WaitSeconds)
        do {
            Start-Sleep -Seconds 2
            $task = Get-ScheduledTask -TaskName $name -TaskPath $ProbeTaskPath
            $info = Get-ScheduledTaskInfo -TaskName $name -TaskPath $ProbeTaskPath
            $done = $task.State -ne 'Running' -and $info.LastRunTime -ge $started.AddSeconds(-1)
        } until ($done -or (Get-Date) -gt $deadline)
        if (-not $done) { return -1 }
        return [long] $info.LastTaskResult
    } catch {
        Write-Warn "  Could not run a task in $($Session.User)'s session: $($_.Exception.Message)"
        return -1
    } finally {
        Unregister-ScheduledTask -TaskName $name -TaskPath $ProbeTaskPath -Confirm:$false -ErrorAction SilentlyContinue
    }
}

function Invoke-PowerShellAsUser {
    <#
        A PowerShell command in the user's session without a window: through conhost
        --headless, which on Windows 11 also keeps Windows Terminal from opening. It
        waits for the command, but does not pass its exit code on - check the result
        afterwards instead.
    #>
    param($Session, [string] $Command, [int] $WaitSeconds = 300)
    $argument = '--headless "{0}" -NoProfile -NonInteractive -ExecutionPolicy Bypass -Command "{1}"' -f $nativeShell, $Command
    return Invoke-AsUser -Session $Session -Execute (Join-Path $env:WINDIR 'System32\conhost.exe') -Argument $argument -WaitSeconds $WaitSeconds
}

# Get-AppxPackage -User costs seconds per call (3-4 s measured), and a run asks the same
# per user and app for the check and again for the user table: asked once per check.
$script:packageCache = @{}
function Get-UserPackage {
    <# The newest package of this name registered for this user, from the cache when this check already asked. #>
    param([string] $User, [string] $Name)
    $key = '{0}|{1}' -f $User, $Name
    if (-not $script:packageCache.ContainsKey($key)) {
        $script:packageCache[$key] = @(Get-AppxPackage -User $User -Name $Name -ErrorAction SilentlyContinue) |
                                     Sort-Object { [version] $_.Version } -Descending | Select-Object -First 1
    }
    return $script:packageCache[$key]
}

function Test-UserPackage {
    <# Whether one of the app's packages is registered, present and Ok for this user (DOMAIN\user, not a SID - see Test-UserApp). #>
    param([string] $User, [string[]] $Packages)
    foreach ($name in $Packages) {
        foreach ($pkg in @(Get-AppxPackage -User $User -Name $name -ErrorAction SilentlyContinue)) {
            $location = Get-PropertyValue $pkg 'InstallLocation'
            $status   = [string] (Get-PropertyValue $pkg 'Status')
            if ($location -and (Test-Path -LiteralPath $location) -and (-not $status -or $status -eq 'Ok')) { return $true }
        }
    }
    return $false
}

function Test-UserCurrent {
    <#
        Whether the app is registered, present and Ok for this user, and - for Photos and
        Snipping Tool - not on a build older than the one the host provisions. Asked
        afresh, not from the cache: it reads back what a repair did.
    #>
    param([string] $User, $Entry)
    if (-not (Test-UserPackage -User $User -Packages $Entry.Packages)) { return $false }
    if (-not $Entry.FromDisk) { return $true }
    foreach ($name in $Entry.Packages) {
        $provisioned = Get-ProvisionedMainPackage $name
        if (-not $provisioned) { continue }
        $have = @(Get-AppxPackage -User $User -Name $name -ErrorAction SilentlyContinue | ForEach-Object { $v = [string] (Get-PropertyValue $_ 'Version'); if ($v) { [version] $v } } | Sort-Object -Descending) | Select-Object -First 1
        if ($have -and $have -lt $provisioned.Version) { return $false }
    }
    return $true
}

# Apps our own account tried to open since the last run and Windows refused, per
# "SID|App": only those are started by the launch test - and left open, as they wanted
# them. Any other app that is not running was closed or is not in use and is not
# started, after an update or a repair either: the account may be someone's working
# session.
$script:launchWanted = @{}
function Set-LaunchWanted { param([string] $Sid, [string] $App) $script:launchWanted["$Sid|$App"] = $true }
function Test-LaunchWanted { param($Session, [string] $App) return $script:launchWanted.ContainsKey(('{0}|{1}' -f $Session.Sid, $App)) }
function Clear-LaunchWanted { param($Session, [string] $App) $script:launchWanted.Remove(('{0}|{1}' -f $Session.Sid, $App)) }

function Test-AppStart {
    <#
        Start the app in the user's session; it has to come up and still be there 15
        seconds later. By its AUMID, or by its executable when the entry has a Path
        (the unified Copilot app without an identity package).
    #>
    param($Session, $Entry)
    $path   = Get-PropertyValue $Entry 'Path'
    $target = if ($path) { '"{0}"' -f $path } else { "shell:AppsFolder\$($Entry.Aumid)" }
    Invoke-AsUser -Session $Session -Execute 'explorer.exe' -Argument $target -WaitSeconds 30 | Out-Null
    $deadline = (Get-Date).AddSeconds($LaunchSeconds)
    while ((Get-Date) -lt $deadline -and @(Get-SessionProcess $Session $Entry.Exe).Count -eq 0) { Start-Sleep -Seconds 3 }
    if (@(Get-SessionProcess $Session $Entry.Exe).Count -eq 0) { return $false }
    Start-Sleep -Seconds 15
    return @(Get-SessionProcess $Session $Entry.Exe).Count -gt 0
}

function Get-ProcessVersion {
    <# The newest file version among these processes, or $null. #>
    param($Processes)
    return @($Processes | ForEach-Object {
        try { [version] (Get-Item -LiteralPath $_.Path -ErrorAction Stop).VersionInfo.ProductVersion } catch { }
    } | Sort-Object -Descending) | Select-Object -First 1
}

function Get-LaunchEntry {
    <#
        What to start for this app in this user's session: the AUMID of their newest
        registered package, or for the unified Copilot app its identity package's
        AUMID, else copilotapp.exe itself. $null when there is nothing to start.
    #>
    param($Session, $Entry)
    $pkg = $null
    foreach ($name in $Entry.Packages) {
        $pkg = @(Get-AppxPackage -User $Session.User -Name $name -ErrorAction SilentlyContinue) |
               Sort-Object { [version] $_.Version } -Descending | Select-Object -First 1
        if ($pkg) { break }
    }
    $appEntry = if ($pkg) { Get-AppEntry $pkg } else { $null }
    if ($appEntry -or $Entry.App -ne 'Copilot') { return $appEntry }
    $copilot = Get-UnifiedCopilot
    if (-not $copilot -or -not $copilot.Path) { return $null }
    return [PSCustomObject]@{ Aumid = ''; Exe = [IO.Path]::GetFileNameWithoutExtension($CopilotExe); Path = $copilot.Path }
}

# -- Updates -------------------------------------------------------------------------
function Get-ProvisionedBuild {
    <# Per package name the newest provisioned build: its version and the manifest it was provisioned from. #>
    $builds = @{}
    foreach ($p in @(Get-AppxProvisionedPackage -Online -ErrorAction SilentlyContinue)) {
        $v = try { [version] $p.Version } catch { $null }
        if (-not $v) { continue }
        if ($builds.ContainsKey($p.DisplayName) -and $builds[$p.DisplayName].Version -ge $v) { continue }
        $builds[$p.DisplayName] = [PSCustomObject]@{
            Version  = $v
            Manifest = [Environment]::ExpandEnvironmentVariables([string] (Get-PropertyValue $p 'InstallLocation'))
        }
    }
    return $builds
}

function Get-ProvisionedMainPackage {
    <#
        The main package behind the provisioned build of $Name - its version and its
        AppxManifest.xml - or $null when it is not on disk. The provisioned entry can be
        the bundle, whose version differs in its first part (Snipping Tool: bundle
        2022.2607.23.0, main package 11.2607.23.0), so the main package is matched on the
        other three. Registering from it skips the bundle - the step that fails with
        0x80070490 when Windows still lists a Store build whose bundle is gone.
    #>
    param([string] $Name)
    $provisioned = @(Get-AppxProvisionedPackage -Online -ErrorAction SilentlyContinue | Where-Object { $_.DisplayName -eq $Name } |
                     Sort-Object { [version] $_.Version } -Descending) | Select-Object -First 1
    if (-not $provisioned) { return $null }
    $want = [version] $provisioned.Version
    foreach ($pkg in @(Get-AppxPackage -AllUsers -Name $Name -PackageTypeFilter Main -ErrorAction SilentlyContinue)) {
        $v = [version] $pkg.Version
        if ($v.Minor -ne $want.Minor -or $v.Build -ne $want.Build -or $v.Revision -ne $want.Revision) { continue }
        $path = Join-Path ([string] $pkg.InstallLocation) 'AppxManifest.xml'
        if ($pkg.InstallLocation -and (Test-Path -LiteralPath $path)) { return [PSCustomObject]@{ Version = $v; Manifest = $path } }
    }
    return $null
}

$script:provisionedMainCache = @{}
function Get-ProvisionedMainCached {
    <# Get-ProvisionedMainPackage, asked once per check: it reads every user's packages. #>
    param([string] $Name)
    if (-not $script:provisionedMainCache.ContainsKey($Name)) { $script:provisionedMainCache[$Name] = Get-ProvisionedMainPackage $Name }
    return $script:provisionedMainCache[$Name]
}

function Get-ProvisionedMainManifest {
    <# The AppxManifest.xml of Get-ProvisionedMainPackage, or $null. #>
    param([string] $Name)
    $main = Get-ProvisionedMainPackage $Name
    if ($main) { return $main.Manifest }
    return $null
}

function Get-HostVersion {
    <# Per app the build a sign-in gets on this host: the newest provisioned package, for Copilot the unified app Edge Update installed. #>
    $builds   = Get-ProvisionedBuild
    $versions = [ordered]@{}
    foreach ($entry in $Apps) {
        if ($entry.App -eq 'Copilot') {
            $v = Get-EdgeUpdateClientVersion $CopilotGuid
        } else {
            $v = @($entry.Packages | Where-Object { $builds.ContainsKey($_) } | ForEach-Object { $builds[$_].Version } | Sort-Object -Descending) | Select-Object -First 1
        }
        if ($v) { $versions[$entry.App] = [string] $v }
    }
    return $versions
}

function Update-HostApp {
    <#
        The newest builds on the host: Teams and new Outlook (the apps marked Latest) through
        Repair-AppxPackageStore.ps1 -Latest -Provision, which only provisions a build
        newer than what is there and checks its signature, and Edge Update asked to
        check now for the unified Copilot app - what it installs shows at the next run.
        Returns one line per action for the report.
    #>
    param($State)
    $actions   = [System.Collections.Generic.List[string]]::new()
    $repairDir = Join-Path $WorkingDir 'Repair'
    $names     = @($Apps | Where-Object { $_.Latest } | ForEach-Object { $_.Repair })
    if ($names.Count -gt 0) {
        $code = Invoke-Helper 'Repair-AppxPackageStore.ps1' ([ordered]@{ Name = $names; Latest = $true; Provision = $true; Days = 1; WorkingDir = $repairDir; LogPath = $repairDir; Confirm = $false })
        $actions.Add("Update: Repair-AppxPackageStore -Name $($names -join ',') -Latest -Provision: exit code $code")
    }
    if (@($Apps | Where-Object { $_.App -eq 'Copilot' }).Count -gt 0 -and (Get-EdgeUpdateClientVersion $CopilotGuid)) {
        $task    = @(Get-ScheduledTask -TaskName 'MicrosoftEdgeUpdateTaskMachineUA*' -ErrorAction SilentlyContinue) | Select-Object -First 1
        $updater = Join-Path ${env:ProgramFiles(x86)} 'Microsoft\EdgeUpdate\MicrosoftEdgeUpdate.exe'
        try {
            if ($task) { Start-ScheduledTask -InputObject $task }
            elseif (Test-Path $updater) { Start-Process -FilePath $updater -ArgumentList '/ua /installsource scheduler' -WindowStyle Hidden | Out-Null }
            else { throw 'Edge Update is not installed' }
            Write-Ok 'Edge Update asked to check now (unified Copilot app)'
            $actions.Add('Update: Edge Update asked to check for Copilot - a new build shows at the next run')
        } catch {
            Write-Warn "Edge Update check not started: $($_.Exception.Message)"
            $actions.Add("Update: Edge Update check for Copilot not started - $($_.Exception.Message)")
        }
    }
    $State.LastUpdate = (Get-Date).ToString('o')
    return $actions
}

function Update-AccountApp {
    <#
        Our own accounts onto the build the host provisions, when theirs is older: the
        app registered again from the provisioned main package in that session - ours,
        never a customer's - then the version read back, and the launch test in
        Get-Finding starts the new build once and closes it again. Never while it runs:
        the account may be someone's working session, so an open app is left alone and
        updated at a run where it is closed. A package that is not registered at all is
        left to Test-UserApp, which reports and repairs it.
    #>
    param($Sessions, $State)
    $actions = [System.Collections.Generic.List[string]]::new()
    $copilot = if (@($Apps | Where-Object { $_.App -eq 'Copilot' }).Count -gt 0) { Get-UnifiedCopilot -Refresh } else { $null }
    foreach ($session in @($Sessions | Where-Object { $_.Watched })) {
        # The unified Copilot app updates in place through Edge Update; a copilotapp.exe
        # still running from an older build is not closed - it moves to the new one when
        # it is closed. Said once per build and account.
        if ($copilot -and $copilot.Path) {
            $running = @(Get-SessionProcess $session ([IO.Path]::GetFileNameWithoutExtension($CopilotExe)))
            $have    = Get-ProcessVersion $running
            $noted   = '{0}|{1}' -f $session.Sid, $copilot.Version
            if ($have -and $have -lt [version] $copilot.Version -and $State.CopilotClosed -ne $noted) {
                $State.CopilotClosed = $noted
                Write-Skip "Copilot for $($session.User): running $have, Edge Update installed $($copilot.Version) - not closed, it moves on when they close it"
            }
        }
        foreach ($entry in $Apps) {
            foreach ($name in @($entry.Packages)) {
                # Main package against main package: the provisioned entry can be the
                # bundle, whose version differs (Snipping Tool: 2022.2607 vs 11.2607) -
                # compared with it, every run "updated" Snipping Tool to the same build.
                $provisioned = Get-ProvisionedMainPackage $name
                if (-not $provisioned) { continue }
                $mine = @(Get-AppxPackage -User $session.User -Name $name -ErrorAction SilentlyContinue) |
                        Sort-Object { [version] $_.Version } -Descending | Select-Object -First 1
                if (-not $mine) { continue }
                $have = [version] $mine.Version
                $want = $provisioned.Version
                if ($have -ge $want) { continue }

                $exes = @($entry.Exe | ForEach-Object { [IO.Path]::GetFileNameWithoutExtension($_) })
                $appEntry = Get-AppEntry $mine
                if ($appEntry) { $exes += $appEntry.Exe }
                if (@($exes | Sort-Object -Unique | ForEach-Object { Get-SessionProcess $session $_ }).Count -gt 0) {
                    Write-Skip "$($entry.App) for $($session.User): $have, the host provisions $want - open, so not updated now: at a run where it is closed"
                    continue
                }
                Write-Step "$($entry.App) for $($session.User): $have, the host provisions $want - updating"
                Invoke-PowerShellAsUser -Session $session -Command "Add-AppxPackage -Register '$($provisioned.Manifest)' -DisableDevelopmentMode" | Out-Null

                $now = @(Get-AppxPackage -User $session.User -Name $name -ErrorAction SilentlyContinue) |
                       ForEach-Object { [version] $_.Version } | Sort-Object -Descending | Select-Object -First 1
                if ($now -and $now -ge $want) {
                    Write-Ok "$($entry.App) $now registered for $($session.Account) - not started: it was closed"
                    $actions.Add("Update: $($session.Account) $($entry.App) $have -> $now")
                } else {
                    Write-Warn "$($entry.App) for $($session.Account) is still $now after registering $want"
                    $actions.Add("Update: $($session.Account) $($entry.App) still $now after registering $want")
                }
            }
        }
    }
    return $actions
}

# -- Crashes -------------------------------------------------------------------------
function Get-AppCrash {
    <#
        Crashes (Application Error 1000) and hangs that ended in a close (Application
        Hang 1002) of the watched apps since $Since, grouped per app, kind, module and
        exception code. Field positions as Windows writes them: 1000 has the app at 0,
        its version at 1, the module at 3, the exception code at 6 and the package at
        13; 1002 has the package at 7 and the hang type at 9. The events name no user.
    #>
    param([datetime] $Since, [datetime] $Until = (Get-Date))
    $events = @(Get-WinEvent -FilterHashtable @{ LogName = 'Application'; ProviderName = 'Application Error', 'Application Hang'; Id = 1000, 1002; StartTime = $Since; EndTime = $Until } -ErrorAction SilentlyContinue)
    $rows = @(foreach ($record in $events) {
        $values = @($record.Properties | ForEach-Object { [string] $_.Value })
        $field  = { param($i) if ($i -lt $values.Count) { $values[$i] } else { '' } }
        $exe    = & $field 0
        $crash  = $record.Id -eq 1000
        $pkg    = if ($crash) { & $field 13 } else { & $field 7 }
        $entry  = @($Apps | Where-Object {
                      $exe -in $_.Exe -or ($pkg -and @($_.Packages | Where-Object { $pkg -like "$($_)_*" }).Count -gt 0)
                  }) | Select-Object -First 1
        if (-not $entry) { continue }
        [PSCustomObject]@{
            App     = $entry.App
            Kind    = if ($crash) { 'Crash' } else { 'Hang' }
            Time    = $record.TimeCreated
            Exe     = $exe
            Version = & $field 1
            Module  = if ($crash) { & $field 3 } else { 'hang: ' + (& $field 9) }
            Code    = if ($crash) { '0x' + (& $field 6) } else { '' }
        }
    })
    if ($rows.Count -eq 0) { return }
    foreach ($group in @($rows | Group-Object App, Kind, Module, Code)) {
        $newest = $group.Group | Sort-Object Time -Descending | Select-Object -First 1
        [PSCustomObject]@{
            App     = $newest.App
            Kind    = $newest.Kind
            Count   = $group.Count
            Last    = $newest.Time.ToString('o')
            Exe     = $newest.Exe
            Version = $newest.Version
            Module  = $newest.Module
            Code    = $newest.Code
        }
    }
}

# -- Apps users could not open ---------------------------------------------------------
function Format-HResult {
    <# An HRESULT as 0x80070490, whether the event stored it signed or unsigned. #>
    param($Value)
    return '0x{0:X8}' -f ([long] $Value -band [long] 4294967295)
}

function Get-OpenFailure {
    <#
        Since $Since, for any user: Windows refusing to open one of the apps (TWinUI
        5961 - AUMID at 0, HRESULT at 1), and a registration of one of their packages
        that failed (AppXDeploymentServer 401 - package at 1, HRESULT at 3; 404 -
        package at 1, HRESULT at 2), minus $BenignAppxCodes. Fields, not message text:
        the text is translated on a Dutch or French Windows. One failure writes both
        401 and 404, the one with the generic 0x80073CF9 ("install failed"), the other
        often with the cause (0x80070490): they are counted once per user, package and
        second, under the cause when one of them names it - counted per code, every
        failure was reported twice. The user is the event's own SID; System (FSLogix
        registering at sign-in) becomes the host. One finding per user, app, kind and
        code, naming the build asked for.

        Our own re-registration of a user's package can itself log a failure on the
        way (one staged build missing) and still end Ok - which the next run took for
        a new failure, every run: $OwnRepairs (UserRepairs from the state, per SID and
        app) drops events up to 3 minutes after such a repair. Everything before it
        is what that repair answered: a run that read the same event again (it came
        in between the previous run's start and its read) repaired a user who was
        already repaired, and reported it as failed because of the cooldown.

        A registration failing with 0x80070490 for a Teams or Outlook build that is
        newer than what this host provisions, and whose files are not here, is the
        host's fault, not the user's: users roam in with a build this host never got.
        That adds a host finding (BuildMissing, Asked = the build), so the host is
        provisioned with it at once instead of every user being re-registered at
        every sign-in.
    #>
    param([datetime] $Since, [datetime] $Until = (Get-Date), $Sessions, [hashtable] $OwnRepairs = @{})
    $rows = @(
        foreach ($record in @(Get-WinEvent -FilterHashtable @{ LogName = 'Microsoft-Windows-TWinUI/Operational'; Id = 5961; StartTime = $Since; EndTime = $Until } -ErrorAction SilentlyContinue)) {
            $values = @($record.Properties | ForEach-Object { $_.Value })
            if ($values.Count -lt 2) { continue }
            [PSCustomObject]@{ Kind = 'WontOpen'; Target = [string] $values[0]; Code = Format-HResult $values[1]; Record = $record }
        }
        foreach ($record in @(Get-WinEvent -FilterHashtable @{ LogName = 'Microsoft-Windows-AppXDeploymentServer/Operational'; Id = 401, 404; StartTime = $Since; EndTime = $Until } -ErrorAction SilentlyContinue)) {
            $values = @($record.Properties | ForEach-Object { $_.Value })
            $codeAt = if ($record.Id -eq 401) { 3 } else { 2 }
            if ($values.Count -le $codeAt) { continue }
            [PSCustomObject]@{ Kind = 'RegisterFailed'; Target = [string] $values[1]; Code = Format-HResult $values[$codeAt]; Record = $record }
        }
    )
    $seen = [ordered]@{}
    foreach ($row in $rows) {
        if ($row.Code -in $BenignAppxCodes) { continue }
        $entry = $null; $package = $null
        foreach ($candidate in $Apps) {
            $package = @($candidate.Packages | Where-Object { $row.Target -like "$($_)_*" }) | Select-Object -First 1
            if ($package) { $entry = $candidate; break }
        }
        if (-not $entry) { continue }
        $sid = [string] $row.Record.UserId
        $own = $OwnRepairs['{0}|{1}' -f $sid, $entry.App]
        if ($own) {
            $ownTime = [datetime]::Parse([string] $own, $null, [Globalization.DateTimeStyles]::RoundtripKind)
            if ($row.Record.TimeCreated -le $ownTime.AddMinutes(3)) { continue }
        }
        $key = '{0}|{1}|{2}|{3:yyyyMMddHHmmss}' -f $sid, $row.Kind, $row.Target, $row.Record.TimeCreated
        if ($seen.Contains($key)) {
            if ($seen[$key].Code -eq '0x80073CF9' -and $row.Code -ne '0x80073CF9') { $seen[$key].Code = $row.Code }
            continue
        }
        # Name_Version_Arch_ResourceId_PublisherId: the build asked for, when the event names one.
        $parts   = $row.Target -split '_'
        $version = if ($parts.Count -ge 2 -and $parts[1] -match '^\d+(\.\d+){3}$') { $parts[1] } else { '' }
        $seen[$key] = [PSCustomObject]@{ Sid = $sid; App = $entry.App; Package = $package; Kind = $row.Kind; Code = $row.Code; Time = $row.Record.TimeCreated
                                         Version = $version; FullName = $row.Target }
    }
    $found = @($seen.Values)
    if ($found.Count -eq 0) { return }

    # Builds users ask for that this host does not have (see above).
    $builds     = Get-ProvisionedBuild
    $appsFolder = Join-Path $env:ProgramFiles 'WindowsApps'
    $missing    = @($found | Where-Object {
        $_.Kind -eq 'RegisterFailed' -and $_.Code -eq '0x80070490' -and $_.Version -and $_.App -ne 'Copilot' -and
        -not (Test-Path -LiteralPath (Join-Path $appsFolder $_.FullName)) -and
        (-not $builds.ContainsKey($_.Package) -or $builds[$_.Package].Version -lt [version] $_.Version)
    })
    foreach ($group in @($missing | Group-Object Package)) {
        $asked = @($group.Group | ForEach-Object { [version] $_.Version } | Sort-Object -Descending)[0]
        $users = @($group.Group | ForEach-Object { $_.Sid } | Sort-Object -Unique).Count
        $have  = if ($builds.ContainsKey($group.Name)) { $builds[$group.Name].Version } else { 'nothing' }
        $finding = New-Finding -Account $HostAccount -App $group.Group[0].App -Problem 'BuildMissing' -Package $group.Name -FromEvent `
            -Detail ('{0} user(s) ask for {1}, this host provisions {2} - their registration fails with 0x80070490' -f $users, $asked, $have)
        $finding | Add-Member -NotePropertyName Asked -NotePropertyValue ([string] $asked)
        $finding
    }
    foreach ($group in @($found | Group-Object Sid, App, Kind, Code)) {
        $first   = $group.Group[0]
        $last    = ($group.Group | Sort-Object Time -Descending | Select-Object -First 1).Time
        $system  = -not $first.Sid -or $first.Sid -eq 'S-1-5-18'
        $session = @($Sessions | Where-Object { $_.Sid -eq $first.Sid }) | Select-Object -First 1
        $name    = if ($system) { $HostAccount } else { Resolve-UserName $first.Sid $Sessions }
        $what    = if ($first.Kind -eq 'WontOpen') { 'Windows could not open it' } else { 'its registration failed' }
        $detail  = '{0} {1}x since {2:dd-MM HH:mm}, last at {3:HH:mm}, error {4}' -f $what, $group.Count, $Since, $last, $first.Code
        $asked   = @($group.Group | Where-Object { $_.Version } | ForEach-Object { [version] $_.Version } | Sort-Object -Descending -Unique)
        if ($asked.Count -gt 0) { $detail += ', build ' + ($asked -join ' / ') }
        New-Finding -Account $name -App $first.App -Problem $first.Kind -Detail $detail -Package $first.Package `
            -Sid $(if ($system) { '' } else { $first.Sid }) -Customer:(-not $system -and -not ($session -and $session.Watched)) -FromEvent -LastAttempt $last
    }
}

# -- Checks --------------------------------------------------------------------------
function New-Finding {
    param([string] $Account, [string] $App, [string] $Problem, [string] $Detail, [string] $Package,
          [string] $Sid = '', [switch] $Customer, [switch] $FromEvent, $LastAttempt = $null, [string] $Family = '')
    $who = if ($Account -eq $HostAccount) { '' } else { "$Account - " }
    Write-Bad "$who$App - $Detail"
    [PSCustomObject]@{ Account = $Account; App = $App; Problem = $Problem; Detail = $Detail; Package = $Package
                       Sid = $Sid; Customer = [bool] $Customer; FromEvent = [bool] $FromEvent; Fixed = $false
                       LastAttempt = $LastAttempt; Family = $Family }
}

function Test-HostApp {
    param($Entry, [string[]] $Provisioned)
    if ($Entry.App -eq 'Copilot') {
        # Only the new, unified app counts: the old Microsoft 365 Copilot app
        # (MicrosoftOfficeHub) is what it replaces.
        $copilot = Get-UnifiedCopilot
        if (-not $copilot) {
            New-Finding $HostAccount 'Copilot' 'NotProvisioned' 'the new Microsoft Copilot app is not installed (Edge Update) - new profiles do not get it' ''
            return
        }
        if (-not $copilot.Path) {
            New-Finding $HostAccount 'Copilot' 'Broken' "Edge Update reports Copilot $($copilot.Version), but $CopilotExe is nowhere on this host" ''
            return
        }
        $identity = if ($copilot.Package) { "identity package $($copilot.Package)" } else { 'no identity package' }
        Write-Ok "Copilot: unified app $($copilot.Version), $($copilot.Path), $identity"
        if (-not $copilot.Shortcut) {
            New-Finding $HostAccount 'Copilot' 'NoShortcut' "no Start menu entry for all users points at $CopilotExe - users cannot find it" ''
        }
        return
    }
    $have = @($Entry.Packages | Where-Object { $_ -in $Provisioned })
    if ($have.Count -gt 0) { Write-Ok "$($Entry.App) provisioned ($($have -join ', '))"; return }
    New-Finding $HostAccount $Entry.App 'NotProvisioned' "not provisioned for new profiles ($($Entry.Packages -join ' / '))" $Entry.Packages[0]
}

function Test-UserApp {
    <# -NoLaunch for customers: registration only, nothing is started in their session, and no OK lines. #>
    param($Session, $Entry, [string[]] $Provisioned, [switch] $NoLaunch)
    if ($Entry.App -eq 'Copilot') { Test-UserCopilot -Session $Session -NoLaunch:$NoLaunch; return }
    $customer = -not $Session.Watched
    $pkg = $null
    foreach ($name in $Entry.Packages) {
        # By name, not SID: Get-AppxPackage answers "No valid SID could be determined"
        # for an Entra ID SID (S-1-12-1-...), in Windows PowerShell 5.1 as well.
        $pkg = Get-UserPackage -User $Session.User -Name $name
        if ($pkg) { break }
    }
    if (-not $pkg) {
        $target = @($Entry.Packages | Where-Object { $_ -in $Provisioned }) | Select-Object -First 1
        if (-not $target) { $target = $Entry.Packages[0] }
        New-Finding $Session.Account $Entry.App 'NotRegistered' 'not registered for this user' $target -Sid $Session.Sid -Customer:$customer
        return
    }

    $location = Get-PropertyValue $pkg 'InstallLocation'
    if (-not $location -or -not (Test-Path -LiteralPath $location)) {
        New-Finding $Session.Account $Entry.App 'Broken' "$($pkg.PackageFullName): its files are gone" $pkg.Name -Sid $Session.Sid -Customer:$customer
        return
    }
    $status = [string] (Get-PropertyValue $pkg 'Status')
    if ($status -and $status -ne 'Ok') {
        New-Finding $Session.Account $Entry.App 'Broken' "$($pkg.PackageFullName): status is $status" $pkg.Name -Sid $Session.Sid -Customer:$customer
        return
    }
    # Photos and Snipping Tool: a user still on a build older than the one the host
    # provisions is not only their own problem. Each registration of the provisioned
    # build - at anyone's sign-in - makes Windows move them on too, fails on them, and
    # fails for everyone signed in (0x80073CF9 with 0x80070490): on LEM-AVD-4 one user
    # on Photos 2026.11080 made Photos 2608.1401 fail for four others at once.
    # Read through Get-PropertyValue, like Status and InstallLocation above: not every
    # package object Windows returns for another user carries every property, and
    # $pkg.Version under Set-StrictMode aborted the whole run (LEM-AVD-4, 2026-12-10).
    $version = [string] (Get-PropertyValue $pkg 'Version')
    if ($Entry.FromDisk -and $version) {
        $provisioned = Get-ProvisionedMainCached ([string] (Get-PropertyValue $pkg 'Name'))
        $want        = Get-PropertyValue $provisioned 'Version'
        if ($want -and [version] $version -lt [version] $want) {
            New-Finding $Session.Account $Entry.App 'OldBuild' "$version, older than the $want this host provisions - registering it fails for everyone signed in while they hold it" $Entry.Packages[0] -Sid $Session.Sid -Customer:$customer
            return
        }
    }
    if ($NoLaunch) { return }

    $appEntry = Get-AppEntry $pkg
    if (-not $appEntry) { Write-Warn "$($Entry.App) $version registered, but its manifest names no executable - not started"; return }
    if (@(Get-SessionProcess $Session $appEntry.Exe).Count -gt 0) { Write-Ok "$($Entry.App) $version running"; return }
    if ($SkipLaunchTest) { Write-Ok "$($Entry.App) $version registered (not running, launch test off)"; return }
    if (-not (Test-LaunchWanted $Session $Entry.App)) { Write-Ok "$($Entry.App) $version registered, not running - not started: closed or not in use"; return }
    if (Test-AppStart $Session $appEntry) {
        Write-Ok "$($Entry.App) $version opened for them - they had tried to open it"
        Clear-LaunchWanted $Session $Entry.App
        return
    }
    New-Finding $Session.Account $Entry.App 'WontStart' "$version is registered but $($appEntry.Exe).exe did not start or did not stay up" $pkg.Name -Sid $Session.Sid
}

function Test-UserCopilot {
    <#
        The unified Copilot app for one user. Its files are machine-wide; what is per
        user is its identity package, when this host has one: registered and Ok for
        this user, as for Teams and Outlook - otherwise NotRegistered or Broken, and
        repaired by registering that family again in their session. Then, for our own
        account, the launch test: started (by the package's AUMID, else copilotapp.exe)
        and still running 15 seconds later.
    #>
    param($Session, [switch] $NoLaunch)
    $customer = -not $Session.Watched
    $copilot  = Get-UnifiedCopilot
    if (-not $copilot -or -not $copilot.Path) { return }   # the host finding covers it
    $pkg = $null
    if ($copilot.Package) {
        $pkg = Get-UserPackage -User $Session.User -Name $copilot.Package
        if (-not $pkg) {
            New-Finding $Session.Account 'Copilot' 'NotRegistered' "$($copilot.Package) (unified app $($copilot.Version)) not registered for this user" $copilot.Package -Family $copilot.Family -Sid $Session.Sid -Customer:$customer
            return
        }
        $status = [string] (Get-PropertyValue $pkg 'Status')
        if ($status -and $status -ne 'Ok') {
            New-Finding $Session.Account 'Copilot' 'Broken' "$($pkg.PackageFullName): status is $status" $copilot.Package -Family $copilot.Family -Sid $Session.Sid -Customer:$customer
            return
        }
    }
    if ($NoLaunch) { return }

    $exe     = [IO.Path]::GetFileNameWithoutExtension($CopilotExe)
    $running = @(Get-SessionProcess $Session $exe)
    if ($running.Count -gt 0) { Write-Ok "Copilot $(Get-ProcessVersion $running) running"; return }
    if ($SkipLaunchTest) { Write-Ok "Copilot $($copilot.Version) installed (not running, launch test off)"; return }
    if (-not (Test-LaunchWanted $Session 'Copilot')) { Write-Ok "Copilot $($copilot.Version) installed, not running - not started: closed or not in use"; return }
    $appEntry = Get-LaunchEntry $Session ([PSCustomObject]@{ App = 'Copilot'; Packages = @($copilot.Package | Where-Object { $_ }) })
    if ($appEntry -and (Test-AppStart $Session $appEntry)) {
        Write-Ok "Copilot $($copilot.Version) opened for them - they had tried to open it"
        Clear-LaunchWanted $Session 'Copilot'
        return
    }
    New-Finding $Session.Account 'Copilot' 'WontStart' "unified app $($copilot.Version) is installed but $CopilotExe did not start or did not stay up" $copilot.Package -Family $copilot.Family -Sid $Session.Sid
}

function Get-Finding {
    <# Every check, read only - apart from starting an app that is not running in our own session. #>
    param($Sessions)
    # A fresh read: the read-back after a repair must not see the answers from before it.
    $script:packageCache = @{}
    $script:provisionedMainCache = @{}
    # DISM can refuse a session for a moment (DismInitialize 0xc0040009, once in two weeks
    # on a busy host), which aborted the whole run: ask again before giving up.
    $provisioned = $null
    for ($try = 1; $null -eq $provisioned; $try++) {
        try {
            $provisioned = @(Get-AppxProvisionedPackage -Online -ErrorAction Stop | ForEach-Object { $_.DisplayName })
        } catch {
            if ($try -ge 3 -or $_.Exception.Message -notmatch 'DismInitialize') { throw }
            Write-Warn "Get-AppxProvisionedPackage: $($_.Exception.Message) - again in 15 seconds"
            Start-Sleep -Seconds 15
        }
    }
    # Read afresh each time: the read-back after a repair must see what the repair did.
    if (@($Apps | Where-Object { $_.App -eq 'Copilot' }).Count -gt 0) { Get-UnifiedCopilot -Refresh | Out-Null }
    Write-Step 'Host'
    foreach ($entry in $Apps) { Test-HostApp $entry $provisioned }
    foreach ($name in $Account) {
        $session = @($Sessions | Where-Object { $_.Watched -and $_.Account -eq $name }) | Select-Object -First 1
        if (-not $session) { Write-Step $name; Write-Skip 'Not signed in on this host - nothing to test'; continue }
        Write-Step ('{0} (session {1})' -f $session.User, $session.SessionId)
        foreach ($entry in $Apps) { Test-UserApp $session $entry $provisioned }
    }
    $customers = @($Sessions | Where-Object { -not $_.Watched })
    $settled   = @($customers | Where-Object { -not $_.Since -or $_.Since -lt (Get-Date).AddMinutes(-$UserGraceMinutes) })
    Write-Step ('Users: {0} signed in, {1} checked (registration only)' -f $customers.Count, $settled.Count)
    if ($customers.Count -gt $settled.Count) { Write-Skip ('{0} signed in less than {1} minutes ago - next run' -f ($customers.Count - $settled.Count), $UserGraceMinutes) }
    foreach ($session in $settled) {
        foreach ($entry in $Apps) { Test-UserApp $session $entry $provisioned -NoLaunch }
    }
}

# -- Repair --------------------------------------------------------------------------
function Add-ProvisionFromDisk {
    <#
        Provision an app that has no installer (Snipping Tool, Photos) again from
        Microsoft-signed package files in <WorkingDir>\Packages\<package name> - the
        .msixbundle / .appx, its frameworks and the license, as winget download lays them
        out - through Repair-AppxPackageStore.ps1 -Provision -StoreFolder, which checks
        each file's signature and removes a Deprovisioned marker only then. Never from the
        installed folder in WindowsApps: Add-AppxProvisionedPackage -FolderPath refuses
        that ("No applicable main package was found for this platform"). Without the
        files it only says where they go. Returns one line for the report.
    #>
    param($Entry)
    $name   = $Entry.Packages[0]
    $folder = Join-Path $WorkingDir 'Packages'
    $files  = @(Get-ChildItem -LiteralPath (Join-Path $folder $name) -File -Recurse -Include '*.msixbundle', '*.appxbundle', '*.msix', '*.appx' -ErrorAction SilentlyContinue)
    if ($files.Count -eq 0) {
        return "$($Entry.App): not provisioned - no package files in $folder\$name; copy the Microsoft-signed package, its frameworks and license there and the next run provisions it"
    }
    $repairDir = Join-Path $WorkingDir 'Repair'
    $code = Invoke-Helper 'Repair-AppxPackageStore.ps1' ([ordered]@{ Name = @($name); Provision = $true; StoreFolder = $folder; Days = 1; WorkingDir = $repairDir; LogPath = $repairDir; Confirm = $false })
    $now  = @(Get-AppxProvisionedPackage -Online | Where-Object { $_.DisplayName -eq $name } | ForEach-Object { [string] $_.Version })
    if ($now.Count -gt 0) { return "$($Entry.App): provisioned for all users from $folder\$name ($($now -join ', '))" }
    return "$($Entry.App): not provisioned - Repair-AppxPackageStore -StoreFolder exited with $code"
}

function Invoke-Repair {
    <#
        Host first - a user's fix needs the package on the machine - then each user
        in their own session. Returns one line per action for the report, naming the
        user, and marks a finding Fixed when the read-back says it is.
    #>
    param($Found, $State)
    $actions = [System.Collections.Generic.List[string]]::new()

    # A problem of one customer is fixed in their session only. The host is repaired for
    # an app when it is not just that one user: the host itself, our own account (the
    # test for everyone on the host), or the same app at two or more customers. The host
    # repair provisions and starts nothing in anyone's session. A user on an older build
    # (OldBuild) is not the host's fault: the host already provisions the newer one.
    $hostFound       = @($Found | Where-Object { $_.Problem -ne 'OldBuild' })
    $customersPerApp = @{}
    foreach ($group in @($hostFound | Where-Object { $_.Customer } | Group-Object App)) {
        $customersPerApp[$group.Name] = @($group.Group | ForEach-Object { $_.Account } | Sort-Object -Unique).Count
    }
    $hostApps = @($hostFound | Where-Object { -not $_.Customer -or $customersPerApp[$_.App] -ge 2 } | ForEach-Object { $_.App } | Sort-Object -Unique)
    if ($hostApps.Count -gt 0) {
        $last = $null
        if ($State.LastRepair) { $last = [datetime]::Parse($State.LastRepair, $null, [Globalization.DateTimeStyles]::RoundtripKind) }
        # A build users ask for that this host lacks fails every sign-in until it is
        # there: not held back by the cooldown - but tried once per build, so a build
        # Microsoft's CDN does not serve is not downloaded again every run.
        $newBuilds = @($Found | Where-Object { $_.Problem -eq 'BuildMissing' } | ForEach-Object { '{0}_{1}' -f $_.Package, $_.Asked } |
                       Where-Object { $_ -notin @($State.BuildRepairs) })
        if ($newBuilds.Count -gt 0) {
            $last = $null
            $State.BuildRepairs = @(@($State.BuildRepairs) + $newBuilds | Where-Object { $_ } | Select-Object -Last 20)
        }
        if ($last -and $last.AddHours($RepairCooldownHours) -gt (Get-Date)) {
            $actions.Add(('Host repair skipped: the last one ran at {0:yyyy-MM-dd HH:mm}, cooldown {1} h' -f $last, $RepairCooldownHours))
        } else {
            $repairDir = Join-Path $WorkingDir 'Repair'
            $names = @($Apps | Where-Object { $_.App -in $hostApps -and $_.App -ne 'Copilot' } | ForEach-Object { $_.Repair })
            if ($names.Count -gt 0) {
                $code = Invoke-Helper 'Repair-AppxPackageStore.ps1' ([ordered]@{ Name = $names; Provision = $true; Days = 1; WorkingDir = $repairDir; LogPath = $repairDir; Confirm = $false })
                $actions.Add("Repair-AppxPackageStore -Name $($names -join ',') -Provision: exit code $code")
            }
            if ('Copilot' -in $hostApps) {
                $code = Invoke-Helper 'Repair-AppxPackageStore.ps1' ([ordered]@{ Name = @('copilot'); Provision = $true; Days = 1; WorkingDir = $repairDir; LogPath = $repairDir; Confirm = $false })
                $actions.Add("Repair-AppxPackageStore -Name copilot -Provision: exit code $code")
            }
            # No installer: provisioned again from the package files in <WorkingDir>\Packages,
            # after the store repair above has cleared what was damaged.
            foreach ($entry in @($Apps | Where-Object { $_.FromDisk })) {
                if (@($Found | Where-Object { $_.App -eq $entry.App -and $_.Problem -eq 'NotProvisioned' }).Count -eq 0) { continue }
                Write-Step "$($entry.App): provisioning it again from the package files in $(Join-Path $WorkingDir 'Packages')"
                $actions.Add((Add-ProvisionFromDisk -Entry $entry))
            }
            $State.LastRepair = (Get-Date).ToString('o')
        }
    }

    # The unified Copilot app without a Start menu entry for all users: put one there,
    # pointing at the copilotapp.exe Edge Update installed. Cheap and harmless, so not
    # held back by the cooldown.
    if (@($Found | Where-Object { $_.App -eq 'Copilot' -and $_.Problem -eq 'NoShortcut' }).Count -gt 0) {
        $copilot = Get-UnifiedCopilot -Refresh
        if ($copilot -and $copilot.Path -and -not $copilot.Shortcut) {
            $link = Join-Path $env:ProgramData 'Microsoft\Windows\Start Menu\Programs\Microsoft Copilot.lnk'
            try {
                $shortcut = (New-Object -ComObject WScript.Shell).CreateShortcut($link)
                $shortcut.TargetPath       = $copilot.Path
                $shortcut.WorkingDirectory = Split-Path $copilot.Path
                $shortcut.Save()
                Write-Ok "Start menu entry for all users: $link"
                $actions.Add("Copilot: Start menu entry for all users created ($link)")
            } catch {
                Write-Warn "Copilot Start menu entry not created: $($_.Exception.Message)"
                $actions.Add("Copilot: Start menu entry not created - $($_.Exception.Message)")
            }
        }
    }

    $sessions = @(Get-UserSession)
    $done     = @{}
    # An older build first: while someone holds it, every other user's registration of
    # the app fails, so re-registering them before it is gone is wasted.
    $userFound = @(@($Found | Where-Object { $_.Sid -and $_.Problem -eq 'OldBuild' }) + @($Found | Where-Object { $_.Sid -and $_.Problem -ne 'OldBuild' }))
    foreach ($finding in $userFound) {
        $who   = $finding.Account
        $key   = '{0}|{1}' -f $finding.Sid, $finding.App
        $entry = @($Apps | Where-Object { $_.App -eq $finding.App }) | Select-Object -First 1
        if ($done.ContainsKey($key)) { $finding.Fixed = $done[$key]; continue }

        $session = @($sessions | Where-Object { $_.Sid -eq $finding.Sid }) | Select-Object -First 1
        if (-not $session) {
            $actions.Add("$who $($finding.App): signed off - the host repair covers the next sign-in")
            continue
        }
        if ($finding.Customer -and $NoUserRepair) {
            $actions.Add("$who $($finding.App): not repaired in their session (-NoUserRepair)")
            continue
        }
        if ($finding.Problem -eq 'OldBuild') {
            # Never under a running app, ours included: registering the new build would
            # close it. Not fixed, but nothing failed either - a later run moves them on.
            $running = @($entry.Exe | ForEach-Object { Get-SessionProcess $session ([IO.Path]::GetFileNameWithoutExtension($_)) })
            if ($running.Count -gt 0) {
                Write-Skip "$($finding.App) for ${who}: open on the older build - updated at a run where it is closed"
                $actions.Add("$who $($finding.App): open on the older build - updated at a run where it is closed")
                $done[$key] = $false
                continue
            }
        } elseif ($finding.Customer) {
            $running = @($entry.Exe | ForEach-Object { Get-SessionProcess $session ([IO.Path]::GetFileNameWithoutExtension($_)) })
            if ($running.Count -gt 0) {
                # It is open for them now, so whatever failed earlier has passed - and
                # re-registering under a running app would close it.
                $finding.Fixed = $true
                $done[$key]    = $true
                $actions.Add("$who $($finding.App): running for them now - nothing to do")
                continue
            }
        }
        # A failed registration that left them on a good build: Windows tried to move them
        # (often because someone else held an older build) and they kept the one they had,
        # registered and Ok. Registering it again changes nothing - it re-registered four
        # users on LEM-AVD-4 every run while one user's old Photos was the cause.
        if ($finding.Problem -eq 'RegisterFailed' -and $finding.App -ne 'Copilot' -and (Test-UserCurrent -User $session.User -Entry $entry)) {
            $finding.Fixed = $true
            $done[$key]    = $true
            Write-Ok "$($finding.App) for ${who}: registered and Ok now, at the build this host provisions - nothing to do"
            $actions.Add("$who $($finding.App): registered and Ok now - nothing to do")
            continue
        }
        # Customers and our own account alike: once per -RepairCooldownHours per user and
        # app. An app that will not start in our own account was reset every run, and the
        # failed start of each run (TWinUI 5961, a crash) triggered the next run 30 seconds
        # later - a reset every few minutes for as long as the app stayed broken. An
        # update off an older build has a cooldown of its own: a re-registration by family
        # earlier (which leaves them on the old build) must not hold it back for hours.
        $coolKey = if ($finding.Problem -eq 'OldBuild') { "$key|OldBuild" } else { $key }
        $lastFix = $State.UserRepairs[$coolKey]
        if ($lastFix -and ([datetime]::Parse($lastFix, $null, [Globalization.DateTimeStyles]::RoundtripKind)).AddHours($RepairCooldownHours) -gt (Get-Date)) {
            $what = if ($finding.Customer) { 're-registered' } else { 'repaired' }
            Write-Skip "$($finding.App) for ${who}: already $what at $(([datetime] $lastFix).ToString('HH:mm')) - not again within $RepairCooldownHours h"
            $actions.Add("$who $($finding.App): already $what at $(([datetime] $lastFix).ToString('HH:mm')) - not again within $RepairCooldownHours h")
            continue
        }

        $packages = @($entry.Packages)
        if ($finding.App -eq 'Copilot') {
            # The unified app: its files are machine-wide, so in a session there is only
            # its identity package to register - by the family Windows reports for it,
            # whose publisher need not be the Store's. In our own account a copilotapp.exe
            # that would not start is closed first, so the read-back starts it clean.
            $copilot = Get-UnifiedCopilot -Refresh
            if (-not $copilot -or -not $copilot.Path) {
                $actions.Add("$who Copilot: the app is not on the host - the host repair installs it")
                continue
            }
            $family   = if ($finding.Family) { $finding.Family } else { $copilot.Family }
            $packages = @($copilot.Package | Where-Object { $_ })
            if ($finding.Problem -eq 'WontStart' -and -not $finding.Customer) {
                Get-SessionProcess $session ([IO.Path]::GetFileNameWithoutExtension($CopilotExe)) | Stop-Process -Force -ErrorAction SilentlyContinue
                $verb    = 'restarted'
                $command = if ($family) { "Add-AppxPackage -RegisterByFamilyName -MainPackage '$family' -ForceApplicationShutdown" } else { '' }
            } elseif (-not $family) {
                $actions.Add("$who Copilot: no identity package on this host to register - nothing to do in their session")
                continue
            } else {
                $verb    = 're-registered'
                $command = "Add-AppxPackage -RegisterByFamilyName -MainPackage '$family'"
            }
        } else {
            $family = '{0}_{1}' -f $finding.Package, $PublisherId
            if ($finding.Problem -eq 'OldBuild') {
                # Onto the provisioned build from its own manifest, in their session - as
                # Update-AccountApp does for our own account. Their old build goes with it.
                $main = Get-ProvisionedMainPackage $finding.Package
                if (-not $main) {
                    $actions.Add("$who $($finding.App): the provisioned build is not on disk - the host repair provisions it")
                    continue
                }
                $verb    = 'updated'
                $command = "Add-AppxPackage -DisableDevelopmentMode -Register '$($main.Manifest)'"
            } elseif ($finding.Problem -eq 'WontStart' -and -not $finding.Customer) {
                $verb    = 'reset'
                $command = "Get-AppxPackage -Name '$($finding.Package)' | Reset-AppxPackage"
            } else {
                $verb    = 're-registered'
                $command = "Add-AppxPackage -RegisterByFamilyName -MainPackage '$family'"
                # By family Windows takes the newest build it lists, and fails with
                # 0x80070490 when that is a Store build whose bundle is gone: then the
                # provisioned main package, from its own manifest.
                $fallback = Get-ProvisionedMainManifest $finding.Package
                if ($fallback) { $command += "; if (-not (Get-AppxPackage -Name '$($finding.Package)')) { Add-AppxPackage -DisableDevelopmentMode -Register '$fallback' }" }
            }
        }
        Write-Step "$($finding.App) for $($session.User): $verb in their session"
        if ($command) { Invoke-PowerShellAsUser -Session $session -Command $command | Out-Null }
        # Also for our own account: Get-OpenFailure leaves out what this repair itself logs.
        $State.UserRepairs[$key] = (Get-Date).ToString('o')
        if ($coolKey -ne $key) { $State.UserRepairs[$coolKey] = $State.UserRepairs[$key] }

        # The headless console does not pass the exit code on: the package itself says
        # whether it worked. A reset or restart is judged by the launch test in the read-back.
        $ok = if ($verb -in 'reset', 'restarted') { $true }
              elseif ($verb -eq 'updated') { Test-UserCurrent -User $session.User -Entry $entry }
              else { Test-UserPackage -User $session.User -Packages $packages }
        $finding.Fixed = $ok
        $done[$key]    = $ok
        if ($ok) { Write-Ok "$($finding.App) $verb for $who" } else { Write-Warn "$($finding.App) for $who - still not registered and Ok after $verb" }
        $actions.Add(('{0} {1}: {2} in their session - {3}' -f $who, $finding.App, $verb, $(if ($ok) { 'OK' } else { 'still not registered and Ok' })))

        # They tried to open it and Windows refused: now that it is registered again,
        # open it for them, so they do not have to try once more - or call.
        if ($ok -and $finding.Problem -eq 'WontOpen' -and -not $NoUserLaunch) {
            $notNow = Test-UserAttempt -Finding $finding -Session $session
            if ($notNow) {
                Write-Skip "$($finding.App) for $who not opened - $notNow"
                $actions.Add("$who $($finding.App): not opened for them - $notNow")
            } else {
                $result = Start-AppForUser -Session $session -Entry $entry -Who $who
                $actions.Add($result.Action)
                if (-not $result.Ok) { $finding.Fixed = $false; $done[$key] = $false }
            }
        }
    }
    return $actions
}

function Test-UserAttempt {
    <#
        Why an app should not be opened for this user now, or '' when it may: only
        right after they tried it themselves. An old attempt (they gave up, or are
        doing something else) or one in the first minutes after sign-in (autostart
        of Teams or Outlook, which Windows logs the same way) does not count.
    #>
    param($Finding, $Session)
    $last = $Finding.LastAttempt
    if (-not $last) { return 'no time of their own attempt' }
    $last = [datetime] $last
    if ($last -lt (Get-Date).AddMinutes(-$UserLaunchMinutes)) {
        return ('their last attempt was at {0:HH:mm}, more than {1} minutes ago' -f $last, $UserLaunchMinutes)
    }
    if ($Session.Since -and $last -lt ([datetime] $Session.Since).AddSeconds($AutoStartSeconds)) {
        return 'the attempt came right after sign-in - the app''s autostart, not the user'
    }
    return ''
}

function Start-AppForUser {
    <#
        Open the app in the user's own session, as Test-AppStart does for our account:
        after a repair, for a user whose open Windows refused. Not when it is already
        running for them.
    #>
    param($Session, $Entry, [string] $Who)
    $running = @($Entry.Exe | ForEach-Object { Get-SessionProcess $Session ([IO.Path]::GetFileNameWithoutExtension($_)) })
    if ($running.Count -gt 0) { return @{ Ok = $true; Action = "$Who $($Entry.App): already open for them" } }
    $appEntry = Get-LaunchEntry $Session $Entry
    if (-not $appEntry) { return @{ Ok = $true; Action = "$Who $($Entry.App): repaired, but its manifest names nothing to open - not opened for them" } }
    Write-Step "$($Entry.App) for $($Session.User): opening it for them - they tried before"
    if (Test-AppStart $Session $appEntry) {
        Write-Ok "$($Entry.App) open for $Who"
        return @{ Ok = $true; Action = "$Who $($Entry.App): opened for them - running" }
    }
    Write-Warn "$($Entry.App) for $Who - opened, but $($appEntry.Exe).exe did not start or stay up"
    return @{ Ok = $false; Action = "$Who $($Entry.App): opened for them, but it did not start or stay up" }
}

# -- Report --------------------------------------------------------------------------
function Get-UserStatus {
    <#
        Every signed-in user, ours and customers - also those still in their first
        $UserGraceMinutes - with per app what is there for them: the build of their
        package (and its status when not Ok, or that its files are gone) and whether it
        runs in their session. For the log and for every report, so a complaint can be
        held against what the host showed for that user, not only against the findings.
        Reads only; nothing is started.
    #>
    param($Sessions)
    $copilot = if (@($Apps | Where-Object { $_.App -eq 'Copilot' }).Count -gt 0) { Get-UnifiedCopilot } else { $null }
    foreach ($session in @($Sessions | Sort-Object Account)) {
        $row = [ordered]@{
            Account  = $session.Account
            Customer = -not $session.Watched
            Session  = $session.SessionId
            Since    = if ($session.Since) { '{0:dd-MM HH:mm}' -f $session.Since } else { '' }
        }
        foreach ($entry in $Apps) {
            $names = if ($entry.App -eq 'Copilot') { @($copilot | Where-Object { $_ } | ForEach-Object { $_.Package } | Where-Object { $_ }) } else { @($entry.Packages) }
            $pkg = $null
            foreach ($name in $names) {
                $pkg = Get-UserPackage -User $session.User -Name $name
                if ($pkg) { break }
            }
            $running = @($entry.Exe | ForEach-Object { Get-SessionProcess $session ([IO.Path]::GetFileNameWithoutExtension($_)) }).Count -gt 0
            $parts = @()
            if ($pkg) {
                $parts += [string] (Get-PropertyValue $pkg 'Version')
                $status   = [string] (Get-PropertyValue $pkg 'Status')
                $location = Get-PropertyValue $pkg 'InstallLocation'
                if ($status -and $status -ne 'Ok') { $parts += "status $status" }
                if (-not $location -or -not (Test-Path -LiteralPath $location)) { $parts += 'files gone' }
            } elseif ($entry.App -eq 'Copilot' -and $copilot -and $copilot.Path -and -not $copilot.Package) {
                $parts += [string] $copilot.Version     # no identity package on this host: nothing per user to register
            } elseif ($entry.App -eq 'Copilot' -and -not ($copilot -and $copilot.Path)) {
                $parts += 'not on the host'
            } else {
                $parts += 'not registered'
            }
            $parts += if ($running) { 'running' } else { 'not running' }
            $row[$entry.App] = $parts -join ', '
        }
        [PSCustomObject] $row
    }
}

function Write-UserStatus {
    param($Rows, [string] $Title)
    Write-Step $Title
    if (@($Rows).Count -eq 0) { Write-Skip 'Nobody signed in'; return }
    $Rows | Format-Table -AutoSize | Out-String -Width 220 | Write-Host
}

function Send-Notification {
    param([string] $Kind, [string] $Summary, $Found = @(), $Before = @(), $Actions = @(), $Crashes = @(), [string] $Diagnostics,
          $Updates = @(), $Versions = $null)
    if (-not $WebhookUrl) { Write-Skip "No -WebhookUrl - not reported ($Kind)"; return $false }
    $payload = [ordered]@{
        source   = 'Watch-M365Apps'
        event    = $Kind
        host     = $env:COMPUTERNAME
        time     = (Get-Date).ToString('o')
        summary  = $Summary
        accounts = @($Account)
        findings = @($Found  | Select-Object Account, App, Problem, Detail, Customer)
        before   = @($Before | Select-Object Account, App, Problem, Detail, Customer, Fixed)
        actions  = @($Actions)
        crashes  = @($Crashes | Select-Object App, Kind, Count, Last, Exe, Version, Module, Code)
        log      = $script:logFile
        diagnostics = $Diagnostics
        updates  = @($Updates)
        versions = $Versions
        # Every signed-in user and what they have, healthy or not (Get-UserStatus).
        users    = @($script:userStatus)
    }
    $headers = @{}
    if ($WebhookToken) { $headers['X-Watchdog-Token'] = $WebhookToken }
    $body = [Text.Encoding]::UTF8.GetBytes(($payload | ConvertTo-Json -Depth 5))
    [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
    foreach ($try in 1..3) {
        try {
            Invoke-RestMethod -Uri $WebhookUrl -Method Post -ContentType 'application/json; charset=utf-8' -Body $body -Headers $headers -TimeoutSec 30 | Out-Null
            Write-Ok "Reported to n8n ($Kind)"
            return $true
        } catch {
            Write-Warn "Webhook attempt $try failed: $($_.Exception.Message)"
            if ($try -lt 3) { Start-Sleep -Seconds (10 * $try) }
        }
    }
    return $false
}

function Invoke-Diagnostics {
    <#
        Get-M365AppsLog.ps1 for the users and apps of these findings, into $DiagDir,
        before anything is repaired - afterwards the evidence is gone. Returns the zip,
        or '' when there is no collector or it wrote nothing. Keeps $LogDays of zips.
    #>
    param($Found, [datetime] $Since)
    New-Item -ItemType Directory -Path $DiagDir -Force | Out-Null
    Get-ChildItem -Path $DiagDir -Filter 'M365AppsLog_*.zip' -ErrorAction SilentlyContinue |
        Where-Object { $_.LastWriteTime -lt (Get-Date).AddDays(-$LogDays) } | Remove-Item -Force -ErrorAction SilentlyContinue
    $users = @($Found | Where-Object { $_.Account -ne $HostAccount } | ForEach-Object { $_.Account } | Sort-Object -Unique)
    $apps  = @($Found | ForEach-Object { $_.App } | Sort-Object -Unique)
    $hours = [Math]::Max(1, [Math]::Min(336, [int] [Math]::Ceiling(((Get-Date) - $Since).TotalHours) + 1))
    $parameters = [ordered]@{ App = $apps; Hours = $hours; OutputPath = $DiagDir; WorkingDir = $WorkingDir }
    if ($users.Count -gt 0) { $parameters['User'] = $users }
    $started = Get-Date
    Invoke-Helper 'Get-M365AppsLog.ps1' $parameters -Quiet | Out-Null
    # The zip is what travels; the folder next to it is the same content.
    Get-ChildItem -Path $DiagDir -Directory -Filter 'M365AppsLog_*' -ErrorAction SilentlyContinue |
        Remove-Item -Recurse -Force -ErrorAction SilentlyContinue
    $zip = @(Get-ChildItem -Path $DiagDir -Filter 'M365AppsLog_*.zip' -ErrorAction SilentlyContinue |
             Where-Object { $_.LastWriteTime -ge $started.AddSeconds(-5) } | Sort-Object LastWriteTime -Descending) | Select-Object -First 1
    if ($zip) { Write-Ok "Evidence collected: $($zip.FullName)"; return $zip.FullName }
    Write-Warn 'Evidence not collected'
    return ''
}

# -- At our request, for one user -------------------------------------------------------
function Test-SessionUser {
    <#
        Whether a session is one of these names: user name, UPN or DOMAIN\user. First by
        SID - the name resolved by Windows, so a UPN whose prefix is not the account name
        still matches - then on the user name, with or without the " (81E1E8C7)" Windows
        can append to an account name in a session (seen on LEM-AVD-6:
        "AIRPORTS\kris.vand (81E1E8C7)", which quser cuts to "kris.vand").
    #>
    param($Session, [string[]] $Names)
    $leaf  = ($Session.User -split '\\')[-1]
    $plain = $leaf -replace '\s*\([0-9A-Fa-f]{8}\)$', ''
    foreach ($name in $Names) {
        try {
            if (([Security.Principal.NTAccount] $name).Translate([Security.Principal.SecurityIdentifier]).Value -eq $Session.Sid) { return $true }
        } catch { }
        $short = (($name -split '\\')[-1] -split '@')[0]
        if ($short -ieq $leaf -or $short -ieq $plain) { return $true }
    }
    return $false
}

function Save-UserRepair {
    <#
        Record a repair of ours in state.json (UserRepairs), as a run does: the next run
        then does not take the failures our registration logs on the way for new ones.
    #>
    param([string] $Key)
    if (-not (Test-Path $WorkingDir)) { return }
    try {
        $saved = if (Test-Path $StatePath) { Get-Content -Path $StatePath -Raw | ConvertFrom-Json } else { [PSCustomObject]@{} }
        $repairs = Get-PropertyValue $saved 'UserRepairs'
        if (-not $repairs) {
            $repairs = [PSCustomObject]@{}
            $saved | Add-Member -NotePropertyName UserRepairs -NotePropertyValue $repairs -Force
        }
        $repairs | Add-Member -NotePropertyName $Key -NotePropertyValue (Get-Date).ToString('o') -Force
        $saved | ConvertTo-Json | Set-Content -Path $StatePath -Encoding UTF8
    } catch {
        Write-Warn "Repair not recorded in $StatePath - the next run may report its events: $($_.Exception.Message)"
    }
}

function Invoke-UserRepair {
    <#
        -User: for these users and -App, now. Per app that is not running for them: its
        package registered again by family name in their session, the app opened for
        them, and it has to be running 15 seconds later. Nothing reset, nothing closed,
        no grace, no cooldown. Returns the exit code: 0 when every app runs for them.
    #>
    $sessions = @(Get-UserSession | Where-Object { Test-SessionUser $_ $User })
    foreach ($name in $User) {
        if (@($sessions | Where-Object { Test-SessionUser $_ @($name) }).Count -eq 0) {
            Write-Bad "$name is not signed in on this host - nothing to do: their apps live in their FSLogix container"
        }
    }
    if ($sessions.Count -eq 0) { return 1 }

    $script:userStatus = @(Get-UserStatus -Sessions $sessions)
    Write-UserStatus $script:userStatus 'Before'
    if ($NoRepair -or $WhatIfPreference) { Write-Skip 'Nothing changed (-NoRepair)'; return 0 }

    $results = @(foreach ($session in $sessions) {
        foreach ($entry in $Apps) {
            $who = $session.Account
            Write-Step "$($entry.App) for $who (session $($session.SessionId))"
            $result = [PSCustomObject]@{ Account = $who; App = $entry.App; Customer = -not $session.Watched; Ok = $false; Action = '' }
            if (@($entry.Exe | ForEach-Object { Get-SessionProcess $session ([IO.Path]::GetFileNameWithoutExtension($_)) }).Count -gt 0) {
                Write-Ok 'Running for them - nothing to do'
                $result.Ok = $true; $result.Action = 'running for them - nothing to do'
                $result; continue
            }
            $started  = Get-Date
            $packages = @($entry.Packages)
            $family   = ''
            if ($entry.App -eq 'Copilot') {
                $copilot = Get-UnifiedCopilot -Refresh
                if (-not $copilot -or -not $copilot.Path) {
                    Write-Bad 'The unified Copilot app is not on this host - a host repair installs it'
                    $result.Action = 'the unified Copilot app is not on this host'
                    $result; continue
                }
                $packages = @($copilot.Package | Where-Object { $_ })
                $family   = [string] $copilot.Family
            } else {
                $family = '{0}_{1}' -f $entry.Packages[0], $PublisherId
            }

            $steps = @()
            if ($family) {
                Invoke-PowerShellAsUser -Session $session -Command "Add-AppxPackage -RegisterByFamilyName -MainPackage '$family'" | Out-Null
                Save-UserRepair ('{0}|{1}' -f $session.Sid, $entry.App)
                if (Test-UserPackage -User $session.User -Packages $packages) { Write-Ok 'Registered again'; $steps += 're-registered' }
                else { Write-Warn 'Registered again, but still not registered and Ok'; $steps += 're-registered, still not registered and Ok' }
            } else {
                $steps += 'no identity package on this host to register'
            }

            $launch = Get-LaunchEntry $session ([PSCustomObject]@{ App = $entry.App; Packages = $packages })
            if (-not $launch) {
                Write-Bad 'Nothing to open: no app entry for them'
                $steps += 'nothing to open'
            } elseif (Test-AppStart $session $launch) {
                Write-Ok "Opened for them, still running after 15 seconds"
                $steps += 'opened for them - running'
                $result.Ok = $true
            } else {
                Write-Bad 'Opened for them, but it did not start or did not stay up'
                $steps += 'opened for them, but it did not start or stay up'
                # What Windows wrote meanwhile: a crash or hang of the app, a refused open, a failed registration.
                $from = $started.AddSeconds(-5)
                foreach ($c in @(Get-AppCrash -Since $from | Where-Object { $_.App -eq $entry.App })) {
                    $steps += '{0} {1} ({2}, {3}{4})' -f $c.Kind.ToLower(), $c.Exe, $c.Version, $c.Module, $(if ($c.Code) { ', ' + $c.Code } else { '' })
                }
                foreach ($f in @(Get-OpenFailure -Since $from -Sessions $sessions | Where-Object { $_.App -eq $entry.App -and $_.Sid -eq $session.Sid })) {
                    $steps += $f.Detail
                }
            }
            $result.Action = $steps -join '; '
            $result
        }
    })

    $script:packageCache = @{}
    $script:userStatus = @(Get-UserStatus -Sessions @(Get-UserSession | Where-Object { Test-SessionUser $_ $User }))
    Write-UserStatus $script:userStatus 'After'

    $failed  = @($results | Where-Object { -not $_.Ok })
    $before  = @($results | ForEach-Object { [PSCustomObject]@{ Account = $_.Account; App = $_.App; Problem = 'OnRequest'; Detail = $_.Action; Customer = $_.Customer; Fixed = $_.Ok } })
    $summary = '{0}: on request for {1} - {2}' -f $env:COMPUTERNAME, ((@($sessions | ForEach-Object { $_.Account })) -join ', '),
               ((@($results | ForEach-Object { '{0} {1}' -f $_.App, $(if ($_.Ok) { 'OK' } else { 'NOT OK' }) })) -join ', ')
    Write-Host ''
    if ($failed.Count -eq 0) { Write-Ok $summary } else { Write-Bad $summary }
    Send-Notification -Kind $(if ($failed.Count -eq 0) { 'repaired' } else { 'repair-failed' }) -Summary $summary `
        -Found @($before | Where-Object { -not $_.Fixed }) -Before $before -Actions @($results | ForEach-Object { '{0} {1}: {2}' -f $_.Account, $_.App, $_.Action }) | Out-Null
    return $(if ($failed.Count -eq 0) { 0 } else { 1 })
}

function Get-Signature {
    param($Found)
    return (@($Found | ForEach-Object { '{0}|{1}|{2}' -f $_.Account, $_.App, $_.Problem } | Sort-Object) -join ';')
}

# =====================================================================================
if ($Uninstall) {
    if ($PSCmdlet.ShouldProcess("$TaskName and $WorkingDir", 'Remove')) {
        Unregister-ScheduledTask -TaskName $TaskName -Confirm:$false -ErrorAction SilentlyContinue
        Get-ScheduledTask -TaskPath $ProbeTaskPath -ErrorAction SilentlyContinue | Unregister-ScheduledTask -Confirm:$false -ErrorAction SilentlyContinue
        if (Test-Path $WorkingDir) { Remove-Item -Path $WorkingDir -Recurse -Force }
        Write-Ok "Task '$TaskName' and $WorkingDir removed"
    }
    exit 0
}

if ($Install) {
    if (-not $WebhookUrl) { Write-Warn 'No -WebhookUrl: the watchdog will repair and log, but report nothing' }
    if (-not $PSCmdlet.ShouldProcess("$env:COMPUTERNAME - task '$TaskName' every $IntervalMinutes min as System, in $WorkingDir", 'Install')) { exit 0 }

    if (-not (Protect-WorkingDir)) { Write-Bad "Could not lock $WorkingDir - not installed"; exit 1 }
    Write-Ok "$WorkingDir - System and Administrators only"

    $self = Join-Path $WorkingDir 'Watch-M365Apps.ps1'
    if ($PSCommandPath -ne $self) { Copy-Item -Path $PSCommandPath -Destination $self -Force }
    $helper = Find-Helper 'Repair-AppxPackageStore.ps1'
    if (-not $helper) { Write-Bad 'Repair-AppxPackageStore.ps1 not available - not installed'; exit 1 }
    $helperTarget = Join-Path $WorkingDir 'Repair-AppxPackageStore.ps1'
    if ($helper -ne $helperTarget) { Copy-Item -Path $helper -Destination $helperTarget -Force }
    Write-Ok 'Watch-M365Apps.ps1 and Repair-AppxPackageStore.ps1 in place'
    # The collector is a nice-to-have: without it the watchdog still repairs and reports.
    $collector = Find-Helper 'Get-M365AppsLog.ps1'
    if ($collector) {
        $collectorTarget = Join-Path $WorkingDir 'Get-M365AppsLog.ps1'
        if ($collector -ne $collectorTarget) { Copy-Item -Path $collector -Destination $collectorTarget -Force }
        Write-Ok 'Get-M365AppsLog.ps1 in place - evidence is collected before a repair'
    } else {
        Write-Warn 'Get-M365AppsLog.ps1 not available - the watchdog runs without collecting evidence'
    }

    [ordered]@{
        Account             = @($Account)
        App                 = @($App)
        WebhookUrl          = $WebhookUrl
        WebhookToken        = $WebhookToken
        RepairCooldownHours = $RepairCooldownHours
        RenotifyHours       = $RenotifyHours
        UpdateHours         = $UpdateHours
        CrashThreshold      = $CrashThreshold
        NoRepair            = [bool] $NoRepair
        NoUserRepair        = [bool] $NoUserRepair
        SkipLaunchTest      = [bool] $SkipLaunchTest
        NoUserLaunch        = [bool] $NoUserLaunch
        NoDiagnostics       = [bool] $NoDiagnostics
    } | ConvertTo-Json | Set-Content -Path $ConfigPath -Encoding UTF8
    Write-Ok "Settings in $ConfigPath"

    $action    = New-ScheduledTaskAction -Execute $nativeShell -Argument ('-NoProfile -NonInteractive -ExecutionPolicy Bypass -WindowStyle Hidden -File "{0}" -WorkingDir "{1}"' -f $self, $WorkingDir)
    $trigger   = @(New-ScheduledTaskTrigger -Once -At (Get-Date).AddMinutes(2) -RepetitionInterval (New-TimeSpan -Minutes $IntervalMinutes))
    # Besides the interval, a run as soon as there is something to see: when a fresh
    # sign-in has had its $UserGraceMinutes (plus the minute or two explorer.exe starts
    # after the sign-in), and when one of the apps would not open, crashed or hung, or a
    # package registration failed. The delay lets Windows finish what it was doing - the
    # sign-in's own registrations above all. A trigger while a run is busy is dropped
    # (IgnoreNew): its events wait for the next run, so a burst is not a run per event.
    $logon = New-ScheduledTaskTrigger -AtLogOn
    $logon.Delay = 'PT{0}M' -f ($UserGraceMinutes + 2)
    $trigger += $logon
    $eventClass = Get-CimClass -Namespace 'Root/Microsoft/Windows/TaskScheduler' -ClassName 'MSFT_TaskEventTrigger'
    $exeMatch   = (@($Apps | ForEach-Object { $_.Exe }) | ForEach-Object { "Data='$_'" }) -join ' or '
    foreach ($watch in @(
        @{ Delay = 'PT30S'; Log = 'Microsoft-Windows-TWinUI/Operational'; Select = '*[System[EventID=5961]]' }
        @{ Delay = 'PT30S'; Log = 'Application'; Select = "*[System[Provider[@Name='Application Error' or @Name='Application Hang'] and (EventID=1000 or EventID=1002)]] and *[EventData[$exeMatch]]" }
        @{ Delay = 'PT2M';  Log = 'Microsoft-Windows-AppXDeploymentServer/Operational'; Select = '*[System[(EventID=401 or EventID=404)]]' }
    )) {
        $onEvent = New-CimInstance -CimClass $eventClass -ClientOnly
        $onEvent.Enabled      = $true
        $onEvent.Delay        = $watch.Delay
        $onEvent.Subscription = '<QueryList><Query Id="0" Path="{0}"><Select Path="{0}">{1}</Select></Query></QueryList>' -f $watch.Log, $watch.Select
        $trigger += $onEvent
    }
    $principal = New-ScheduledTaskPrincipal -UserId 'S-1-5-18' -LogonType ServiceAccount -RunLevel Highest
    $settings  = New-ScheduledTaskSettingsSet -MultipleInstances IgnoreNew -StartWhenAvailable -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -ExecutionTimeLimit (New-TimeSpan -Hours 1)
    Register-ScheduledTask -TaskName $TaskName -Action $action -Trigger $trigger -Principal $principal -Settings $settings `
        -Description 'Tests Teams, new Outlook, Copilot, Snipping Tool and Photos with the IT accounts, repairs them and reports to n8n (M365-Scripts, scripts/RDS/Watch-M365Apps.ps1)' -Force | Out-Null
    Write-Ok "Task '$TaskName' registered - first run in 2 minutes, then every $IntervalMinutes minutes"
    Write-Ok ('Also {0} minutes after every sign-in, and within minutes of an app that would not open, crashed, hung or failed to register' -f ($UserGraceMinutes + 2))
    exit 0
}

if ($TestNotification) {
    $sent = Send-Notification -Kind 'test' -Summary "Test message from Watch-M365Apps on $env:COMPUTERNAME"
    if ($sent) { exit 0 } else { exit 1 }
}

# -- One run -------------------------------------------------------------------------
$transcribing   = $false
$logDir = Join-Path $WorkingDir 'Logs'
# A run before -Install would otherwise create the folder - where the helper is
# downloaded and run from - with whatever C:\IT lets users do.
if (-not (Protect-WorkingDir)) { Write-Bad "Could not lock $WorkingDir - stopped"; exit 1 }
try {
    New-Item -ItemType Directory -Path $logDir -Force | Out-Null
    Get-ChildItem -Path $logDir -Filter '*.log' | Where-Object { $_.LastWriteTime -lt (Get-Date).AddDays(-$LogDays) } | Remove-Item -Force
    # -User has a log of its own: the task may be writing the run's log right now.
    $logName = if ($User) { 'Watch-M365Apps_User_{0}.log' } else { 'Watch-M365Apps_{0}.log' }
    $script:logFile = Join-Path $logDir ($logName -f (Get-Date -Format 'yyyyMMdd'))
    Start-Transcript -Path $script:logFile -Append | Out-Null
    $transcribing = $true
} catch {
    Write-Warn "No transcript: $($_.Exception.Message)"
}

if ($User) {
    $exitCode = 1
    try {
        Write-Host ''
        Write-Host ("  M365 app watchdog - {0} - {1:yyyy-MM-dd HH:mm} - on request for {2}" -f $env:COMPUTERNAME, (Get-Date), ($User -join ', ')) -ForegroundColor Cyan
        $exitCode = Invoke-UserRepair
    } catch {
        Write-Bad ('Aborted at line {0}: {1}' -f $_.InvocationInfo.ScriptLineNumber, $_.Exception.Message)
        Write-Host $_.ScriptStackTrace
    } finally {
        if ($transcribing) { try { Stop-Transcript | Out-Null } catch { } }
    }
    exit $exitCode
}

$exitCode = 0
try {
    Write-Host ''
    Write-Host ("  M365 app watchdog - {0} - {1:yyyy-MM-dd HH:mm}" -f $env:COMPUTERNAME, (Get-Date)) -ForegroundColor Cyan

    $runStart = Get-Date
    # RepairingSignature / LastRepairing: what the last "repairing" report was about, so a
    # problem the repair cannot fix does not announce itself again every run.
    # Versions: the build per app on the host at the last run, so a new one is reported once.
    $state = [PSCustomObject]@{ Signature = ''; LastNotified = $null; LastRepair = $null; LastRun = $null; UserRepairs = @{}
                                RepairingSignature = ''; LastRepairing = $null; LastUpdate = $null; Versions = $null
                                CopilotClosed = ''; BuildRepairs = @() }
    if (Test-Path $StatePath) {
        $saved = Get-Content -Path $StatePath -Raw | ConvertFrom-Json
        foreach ($name in 'Signature', 'LastNotified', 'LastRepair', 'LastRun', 'RepairingSignature', 'LastRepairing', 'LastUpdate', 'Versions', 'CopilotClosed', 'BuildRepairs') { $state.$name = Get-PropertyValue $saved $name }
        if ($null -eq $state.Signature) { $state.Signature = '' }
        if ($null -eq $state.RepairingSignature) { $state.RepairingSignature = '' }
        # Per user and app, when their app was last re-registered; older than a day is forgotten.
        $savedRepairs = Get-PropertyValue $saved 'UserRepairs'
        if ($savedRepairs) {
            foreach ($prop in $savedRepairs.PSObject.Properties) {
                $when = [datetime]::Parse([string] $prop.Value, $null, [Globalization.DateTimeStyles]::RoundtripKind)
                if ($when -gt $runStart.AddDays(-1)) { $state.UserRepairs[$prop.Name] = [string] $prop.Value }
            }
        }
    }

    # Events since the previous run; the first run looks back one hour, and a long gap
    # (host off, task disabled) no more than a day.
    $since = $runStart.AddHours(-1)
    if ($state.LastRun) { $since = [datetime]::Parse($state.LastRun, $null, [Globalization.DateTimeStyles]::RoundtripKind) }
    if ($since -lt $runStart.AddDays(-1)) { $since = $runStart.AddDays(-1) }
    # Up to now and no further, and the next run starts here: an event that came in
    # while this run was busy is read by the next run, once - not by both.
    $until = Get-Date

    $sessions = @(Get-UserSession)
    # Before the events: the unified Copilot app's identity package is what they name.
    if (@($Apps | Where-Object { $_.App -eq 'Copilot' }).Count -gt 0) { Get-UnifiedCopilot | Out-Null }
    Write-Step ('Apps users could not open since {0:yyyy-MM-dd HH:mm}' -f $since)
    $openFailures = @(Get-OpenFailure -Since $since -Until $until -Sessions $sessions -OwnRepairs $state.UserRepairs)
    if ($openFailures.Count -eq 0) { Write-Ok 'None' }
    # Our own account tried to open it: the launch test opens it for them once it works -
    # by the same rule as for a customer: a recent attempt of their own, not the autostart.
    foreach ($f in @($openFailures | Where-Object { $_.Problem -eq 'WontOpen' -and $_.Sid -and -not $_.Customer })) {
        $session = @($sessions | Where-Object { $_.Sid -eq $f.Sid }) | Select-Object -First 1
        if ($session -and -not (Test-UserAttempt -Finding $f -Session $session)) { Set-LaunchWanted $f.Sid $f.App }
    }

    $crashes = @()
    if ($CrashThreshold -gt 0) {
        Write-Step ('Crashes and hangs since {0:yyyy-MM-dd HH:mm}' -f $since)
        $crashes = @(Get-AppCrash -Since $since -Until $until | Where-Object { $_.Count -ge $CrashThreshold })
        if ($crashes.Count -eq 0) { Write-Ok 'None' }
        foreach ($c in $crashes) {
            Write-Warn ('{0} {1} {2}x ({3} {4}, {5}{6}) - last at {7:HH:mm}' -f $c.App, $c.Kind.ToLower(), $c.Count, $c.Exe, $c.Version, $c.Module, $(if ($c.Code) { ', ' + $c.Code } else { '' }), [datetime] $c.Last)
        }
    }

    # Updates before the checks, so the checks test the newest build: the host every
    # -UpdateHours, our own account every run it is behind what the host provisions.
    $updateActions = @()
    if ($UpdateHours -gt 0 -and -not $NoRepair -and -not $WhatIfPreference) {
        $lastUpdate = $null
        if ($state.LastUpdate) { $lastUpdate = [datetime]::Parse($state.LastUpdate, $null, [Globalization.DateTimeStyles]::RoundtripKind) }
        if (-not $lastUpdate -or $lastUpdate.AddHours($UpdateHours) -lt (Get-Date)) {
            Write-Host ''
            Write-Host '  ==== Updating '.PadRight(80, '=') -ForegroundColor Cyan
            $updateActions += @(Update-HostApp -State $state)
        }
        $updateActions += @(Update-AccountApp -Sessions $sessions -State $state)
    }
    # A new build on the host, from the update above or on its own (Edge Update, an
    # admin): reported once, with what it was before. The first run only records.
    $hostVersions = Get-HostVersion
    $newBuilds    = @(foreach ($name in @($hostVersions.Keys)) {
        $was = [string] (Get-PropertyValue $state.Versions $name)
        if ($was -and $was -ne $hostVersions[$name]) { '{0} {1} -> {2}' -f $name, $was, $hostVersions[$name] }
    })
    foreach ($line in $newBuilds) { Write-Ok "New build on the host: $line" }
    $state.Versions = $hostVersions

    # Events are what happened since the last run; the read-back can only say whether
    # what they point at is still wrong, so an event finding stays unless it was fixed.
    $before  = @(@(Get-Finding -Sessions $sessions) + $openFailures)
    $script:userStatus = @(Get-UserStatus -Sessions @(Get-UserSession))
    Write-UserStatus $script:userStatus 'Every signed-in user'
    $after   = $before
    $actions = @()
    $repair  = $before.Count -gt 0 -and -not $NoRepair -and -not $WhatIfPreference

    # Something new is wrong: first the evidence, then word to n8n that it is broken and
    # being repaired - for every user it concerns - and only then the repair. The same
    # problem again within -RenotifyHours (a repair that did not take) is not announced
    # or collected twice.
    $diagnostics = ''
    if ($before.Count -gt 0) {
        $beforeSignature = Get-Signature $before
        $lastRepairing   = $null
        if ($state.LastRepairing) { $lastRepairing = [datetime]::Parse($state.LastRepairing, $null, [Globalization.DateTimeStyles]::RoundtripKind) }
        $isNew = $beforeSignature -ne $state.RepairingSignature -or -not $lastRepairing -or $lastRepairing.AddHours($RenotifyHours) -lt (Get-Date)
        if ($isNew) {
            if (-not $NoDiagnostics) {
                Write-Host ''
                Write-Host '  ==== Collecting evidence '.PadRight(80, '=') -ForegroundColor Cyan
                try { $diagnostics = Invoke-Diagnostics -Found $before -Since $since }
                catch { Write-Warn "Evidence not collected: $($_.Exception.Message)" }
            }
            if ($repair) {
                $summary = '{0}: {1} problem(s) found, repairing now - {2}' -f $env:COMPUTERNAME, $before.Count, ((@($before | ForEach-Object { "$($_.Account): $($_.App) $($_.Problem)" })) -join ', ')
                Send-Notification -Kind 'repairing' -Summary $summary -Found $before -Diagnostics $diagnostics | Out-Null
            }
            $state.RepairingSignature = $beforeSignature
            $state.LastRepairing      = (Get-Date).ToString('o')
        }
    }

    if ($repair) {
        Write-Host ''
        Write-Host '  ==== Repairing '.PadRight(80, '=') -ForegroundColor Cyan
        $actions = @(Invoke-Repair -Found $before -State $state)
        Write-Host ''
        Write-Host '  ==== Read back '.PadRight(80, '=') -ForegroundColor Cyan
        # A missing build is fixed once the host provisions it (or newer).
        $buildsNow = Get-ProvisionedBuild
        foreach ($f in @($openFailures | Where-Object { $_.Problem -eq 'BuildMissing' })) {
            $f.Fixed = $buildsNow.ContainsKey($f.Package) -and $buildsNow[$f.Package].Version -ge [version] $f.Asked
        }
        $after = @(@(Get-Finding -Sessions @(Get-UserSession)) + @($openFailures | Where-Object { -not $_.Fixed }))
        $script:userStatus = @(Get-UserStatus -Sessions @(Get-UserSession))
        Write-UserStatus $script:userStatus 'Every signed-in user, after the repair'
    } elseif ($before.Count -gt 0) {
        Write-Skip 'Not repaired (-NoRepair)'
    }

    $signature = Get-Signature $after
    $lastSent  = $null
    if ($state.LastNotified) { $lastSent = [datetime]::Parse($state.LastNotified, $null, [Globalization.DateTimeStyles]::RoundtripKind) }
    $kind = $null
    if ($before.Count -gt 0 -and $after.Count -eq 0) {
        $kind   = 'repaired'
        $summary = '{0}: {1} problem(s) found and repaired - {2}' -f $env:COMPUTERNAME, $before.Count, ((@($before | ForEach-Object { "$($_.Account): $($_.App) $($_.Problem)" })) -join ', ')
    } elseif ($after.Count -gt 0) {
        # A repair skipped for the cooldown - of the host, or of an app for one user, our
        # own account included - did nothing: not a reason to report the same problem
        # again every run.
        $didSomething = @($actions | Where-Object { $_ -notlike 'Host repair skipped*' -and $_ -notlike '* - not again within * h' -and $_ -notlike '* - updated at a run where it is closed' }).Count -gt 0
        if ($signature -ne $state.Signature -or -not $lastSent -or $lastSent.AddHours($RenotifyHours) -lt (Get-Date) -or $didSomething) {
            $kind   = if ($repair) { 'repair-failed' } else { 'failing' }
            $summary = '{0}: {1} problem(s) {2} - {3}' -f $env:COMPUTERNAME, $after.Count, $(if ($repair) { 'left after repair' } else { 'found' }), ((@($after | ForEach-Object { "$($_.Account): $($_.App) $($_.Problem)" })) -join ', ')
        }
    } elseif ($state.Signature) {
        $kind   = 'recovered'
        $summary = '{0}: healthy again without a repair (was: {1})' -f $env:COMPUTERNAME, $state.Signature
    }

    # A new build, like a crash, rides along with any report of this run or is a report
    # of its own - a healthy run after it means our account started it.
    if ($newBuilds.Count -gt 0) {
        $buildText = $newBuilds -join ', '
        if ($kind) { $summary += " - also new: $buildText" }
        else {
            $kind    = 'updated'
            $tested  = if ($after.Count -gt 0) { "$($after.Count) problem(s) still open, see the findings" }
                       elseif (@($sessions | Where-Object { $_.Watched }).Count -gt 0 -and -not $SkipLaunchTest) { 'running with our own account' }
                       else { 'not started - no watched account signed in, or the launch test is off' }
            $summary = '{0}: new build(s) {1} - {2}' -f $env:COMPUTERNAME, $buildText, $tested
        }
    }

    # Crashes are events, not a state: they ride along with any report of this run,
    # or are a report of their own.
    if ($crashes.Count -gt 0) {
        $crashText = (@($crashes | ForEach-Object { '{0} {1} {2}x' -f $_.App, $_.Kind.ToLower(), $_.Count })) -join ', '
        if ($kind) { $summary += " - also: $crashText" }
        else {
            $kind    = 'crashed'
            $summary = '{0}: {1} since the last check' -f $env:COMPUTERNAME, $crashText
        }
    }

    if ($kind) {
        if (Send-Notification -Kind $kind -Summary $summary -Found $after -Before $before -Actions @($updateActions + $actions) -Crashes $crashes -Diagnostics $diagnostics -Updates $newBuilds -Versions $hostVersions) {
            if ($kind -notin 'crashed', 'updated') { $state.LastNotified = (Get-Date).ToString('o') }
        }
    }
    $state.Signature = $signature
    $state.LastRun   = $until.ToString('o')
    if (Test-Path $WorkingDir) { $state | ConvertTo-Json | Set-Content -Path $StatePath -Encoding UTF8 }

    Write-Host ''
    if ($after.Count -eq 0) {
        Write-Ok $(if ($before.Count -gt 0) { 'Everything repaired' } else { 'Everything healthy' })
    } else {
        Write-Host ("  {0} problem(s) left:" -f $after.Count) -ForegroundColor Yellow
        $after | Format-Table Account, App, Problem, Detail -AutoSize -Wrap | Out-String -Width 200 | Write-Host
        $exitCode = 1
    }
} catch {
    # Where it failed, so the report alone says which line to look at.
    $where = 'line {0}' -f $_.InvocationInfo.ScriptLineNumber
    Write-Bad "Aborted at ${where}: $($_.Exception.Message)"
    Write-Host $_.ScriptStackTrace
    Send-Notification -Kind 'error' -Summary "$($env:COMPUTERNAME): the watchdog run failed at $where - $($_.Exception.Message)" | Out-Null
    $exitCode = 1
} finally {
    if ($transcribing) { try { Stop-Transcript | Out-Null } catch { } }
}
exit $exitCode
