#Requires -Version 5.1
#Requires -RunAsAdministrator
<#
.SYNOPSIS
    Find out why shared mailboxes stop updating in classic Outlook on an RDS / AVD session host.

.DESCRIPTION
    Read-only. Run on the session host as administrator while users are logged on: it reads the
    registry hive of every logged-on user (HKU\S-1-5-21-*) and their Outlook data files.

    Per user:
      - Cached Exchange Mode policy and preference (Enable, CacheOthersMail = "Download shared
        folders", DownloadSharedFolders = shared non-mail folders, SyncWindowSetting)
      - AutoDiscover overrides that break shared mailbox discovery
        (ExcludeExplicitO365Endpoint, ExcludeHttpsRootDomain, ExcludeScpLookup, ...)
      - Identity / WAM settings (DisableADALatopWAMOverride, DisableAADWAM)
      - OST files: count, size, last write (a stale OST = sync stopped)
      - Free space on the volume that holds the OST (FSLogix Office/Profile container full
        means Outlook silently stops syncing)

    Per host:
      - Office build and update channel (to compare with Microsoft known issues)
      - FSLogix ODFC settings (IncludeOutlook, VHD size)
      - Outlook / FSLogix errors in the event log for the last -Days days

    Results go to the console and to a CSV next to the script (or -OutputPath).

.PARAMETER Days
    How many days of event log to scan. Default 7.

.PARAMETER OutputPath
    CSV path. Default: .\OutlookSharedMailboxes_<host>_<timestamp>.csv

.EXAMPLE
    .\Test-OutlookSharedMailboxes.ps1

.EXAMPLE
    Invoke-Command -ComputerName RDS01,RDS02 -FilePath .\Test-OutlookSharedMailboxes.ps1
#>
[CmdletBinding()]
param(
    [int]    $Days = 7,
    [string] $OutputPath
)

$ErrorActionPreference = 'Continue'
$stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
if (-not $OutputPath) { $OutputPath = Join-Path $PSScriptRoot "OutlookSharedMailboxes_$($env:COMPUTERNAME)_$stamp.csv" }

Add-Type -ErrorAction SilentlyContinue -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
public static class DiskFree {
    [DllImport("kernel32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
    public static extern bool GetDiskFreeSpaceEx(string dir, out ulong freeForUser, out ulong total, out ulong totalFree);
}
'@

function Get-RegValues([string] $Path) {
    if (Test-Path $Path) { Get-ItemProperty -Path $Path -ErrorAction SilentlyContinue } else { $null }
}

function Get-FreeSpace([string] $Path) {
    # Works on folder mount points too (FSLogix VHDs), unlike Get-PSDrive.
    $free = 0; $total = 0; $tf = 0
    if ([DiskFree]::GetDiskFreeSpaceEx($Path, [ref]$free, [ref]$total, [ref]$tf)) {
        [pscustomobject]@{ FreeGB = [math]::Round($free / 1GB, 2); TotalGB = [math]::Round($total / 1GB, 2) }
    }
}

# ---------------- Host ----------------
Write-Host "`n=== Host $($env:COMPUTERNAME) ===" -ForegroundColor Cyan

$c2r = Get-RegValues 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration'
if ($c2r) {
    Write-Host ("Office build   : {0}" -f $c2r.VersionToReport)
    Write-Host ("Channel        : {0}" -f ($c2r.UpdateChannel, $c2r.CDNBaseUrl | Where-Object { $_ } | Select-Object -First 1))
    Write-Host ("Shared activ.  : {0}" -f $c2r.SharedComputerLicensing)
} else {
    Write-Host 'Office Click-to-Run not found (MSI Office?)' -ForegroundColor Yellow
}

$odfc = Get-RegValues 'HKLM:\SOFTWARE\Policies\FSLogix\ODFC'
$fsp  = Get-RegValues 'HKLM:\SOFTWARE\FSLogix\Profiles'
if ($odfc -and $odfc.Enabled -eq 1) {
    Write-Host ("FSLogix ODFC   : on, IncludeOutlook={0}, SizeInMBs={1}, VHDLocations={2}" -f $odfc.IncludeOutlook, $odfc.SizeInMBs, ($odfc.VHDLocations -join ';'))
} elseif ($fsp -and $fsp.Enabled -eq 1) {
    Write-Host ("FSLogix Profile: on, SizeInMBs={0} (no separate ODFC; OST lives in profile VHD)" -f $fsp.SizeInMBs)
} else {
    Write-Host 'FSLogix        : not enabled'
}

$since = (Get-Date).AddDays(-$Days)
$outlookEvents = @(Get-WinEvent -FilterHashtable @{ LogName = 'Application'; ProviderName = 'Outlook'; StartTime = $since } -ErrorAction SilentlyContinue)
$fslEvents     = @(Get-WinEvent -FilterHashtable @{ LogName = 'Microsoft-FSLogix-Apps/Operational'; Level = 1, 2; StartTime = $since } -ErrorAction SilentlyContinue)
Write-Host ("Outlook events : {0} in {1} days" -f $outlookEvents.Count, $Days)
$outlookEvents | Group-Object Id | Sort-Object Count -Descending | Select-Object -First 5 | ForEach-Object {
    Write-Host ("   ID {0,-5} x{1,-4} {2}" -f $_.Name, $_.Count, (($_.Group[0].Message -split "`n")[0]).Trim())
}
Write-Host ("FSLogix errors : {0} in {1} days" -f $fslEvents.Count, $Days)
$fslEvents | Group-Object Id | Sort-Object Count -Descending | Select-Object -First 5 | ForEach-Object {
    Write-Host ("   ID {0,-5} x{1,-4} {2}" -f $_.Name, $_.Count, (($_.Group[0].Message -split "`n")[0]).Trim())
}

# ---------------- Users ----------------
$null = New-PSDrive -Name HKU -PSProvider Registry -Root HKEY_USERS -ErrorAction SilentlyContinue
$sids = Get-ChildItem HKU:\ | Where-Object { $_.PSChildName -match '^S-1-5-21-[\d-]+$' } | ForEach-Object PSChildName
Write-Host "`n=== $($sids.Count) logged-on user(s) ===" -ForegroundColor Cyan

$rows = foreach ($sid in $sids) {
    try   { $user = ([System.Security.Principal.SecurityIdentifier]$sid).Translate([System.Security.Principal.NTAccount]).Value }
    catch { $user = $sid }
    $profilePath = (Get-RegValues "HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\ProfileList\$sid").ProfileImagePath

    $base   = "HKU:\$sid\Software"
    $polCM  = Get-RegValues "$base\Policies\Microsoft\Office\16.0\Outlook\Cached Mode"
    $prefCM = Get-RegValues "$base\Microsoft\Office\16.0\Outlook\Cached Mode"
    $polAD  = Get-RegValues "$base\Policies\Microsoft\Office\16.0\Outlook\AutoDiscover"
    $prefAD = Get-RegValues "$base\Microsoft\Office\16.0\Outlook\AutoDiscover"
    $ident  = Get-RegValues "$base\Microsoft\Office\16.0\Common\Identity"
    $polId  = Get-RegValues "$base\Policies\Microsoft\Office\16.0\Common\Identity"
    $prof   = Get-RegValues "$base\Microsoft\Office\16.0\Outlook"

    # Policy wins over preference; show where the value came from.
    function Pick($name) {
        if ($polCM -and $null -ne $polCM.$name) { "$($polCM.$name) (GPO)" }
        elseif ($prefCM -and $null -ne $prefCM.$name) { "$($prefCM.$name) (user)" }
        else { '-' }
    }

    $adOverrides = foreach ($src in @(@{ n = 'GPO'; v = $polAD }, @{ n = 'user'; v = $prefAD })) {
        if ($src.v) {
            $src.v.PSObject.Properties | Where-Object { $_.Name -like 'Exclude*' -or $_.Name -like 'Prefer*' } |
                ForEach-Object { "$($_.Name)=$($_.Value)($($src.n))" }
        }
    }

    $ostDir = if ($profilePath) { Join-Path $profilePath 'AppData\Local\Microsoft\Outlook' }
    $osts   = if ($ostDir -and (Test-Path $ostDir)) { @(Get-ChildItem $ostDir -Filter *.ost -ErrorAction SilentlyContinue) } else { @() }
    $space  = if ($ostDir -and (Test-Path $ostDir)) { Get-FreeSpace $ostDir }
    $newest = $osts | Sort-Object LastWriteTime -Descending | Select-Object -First 1

    [pscustomobject]@{
        Host                    = $env:COMPUTERNAME
        User                    = $user
        DefaultProfile          = $prof.DefaultProfile
        CachedMode              = Pick 'Enable'
        CacheOthersMail         = Pick 'CacheOthersMail'
        DownloadSharedFolders   = Pick 'DownloadSharedFolders'
        SyncWindowSetting       = Pick 'SyncWindowSetting'
        AutoDiscoverOverrides   = ($adOverrides -join '; ')
        DisableADALatopWAM      = ($polId.DisableADALatopWAMOverride, $ident.DisableADALatopWAMOverride | Where-Object { $null -ne $_ } | Select-Object -First 1)
        DisableAADWAM           = ($polId.DisableAADWAM, $ident.DisableAADWAM | Where-Object { $null -ne $_ } | Select-Object -First 1)
        OstCount                = $osts.Count
        OstTotalGB              = [math]::Round((($osts | Measure-Object Length -Sum).Sum) / 1GB, 2)
        OstLastWrite            = $newest.LastWriteTime
        OstVolumeFreeGB         = $space.FreeGB
        OstVolumeTotalGB        = $space.TotalGB
    }
}

$rows | Format-Table User, CachedMode, CacheOthersMail, OstCount, OstTotalGB, OstLastWrite, OstVolumeFreeGB -AutoSize
$rows | Export-Csv -Path $OutputPath -NoTypeInformation -Encoding UTF8
Write-Host "CSV: $OutputPath"

# ---------------- Hints ----------------
Write-Host "`n=== Hints ===" -ForegroundColor Cyan
$hints = 0
foreach ($r in $rows) {
    if ($null -ne $r.OstVolumeFreeGB -and $r.OstVolumeFreeGB -lt 1) {
        Write-Host "$($r.User): only $($r.OstVolumeFreeGB) GB free on the OST volume -> FSLogix container full, Outlook stops syncing." -ForegroundColor Red; $hints++
    }
    if ($r.CacheOthersMail -notmatch '^0' -and $r.CachedMode -notmatch '^0') {
        Write-Host "$($r.User): shared mailboxes are cached in the OST (CacheOthersMail not 0). Known cause of shared mailboxes that stop updating; candidate for the GPO fix." -ForegroundColor Yellow; $hints++
    }
    if ($r.AutoDiscoverOverrides -match 'ExcludeExplicitO365Endpoint=1|ExcludeHttpsRootDomain=0') {
        Write-Host "$($r.User): AutoDiscover overrides present ($($r.AutoDiscoverOverrides)); check these, they can break automapping." -ForegroundColor Yellow; $hints++
    }
    if ($r.OstLastWrite -and $r.OstLastWrite -lt (Get-Date).AddDays(-1)) {
        Write-Host "$($r.User): newest OST last written $($r.OstLastWrite); Outlook is not syncing at all." -ForegroundColor Yellow; $hints++
    }
}
if ($hints -eq 0) { Write-Host 'Nothing obvious on the client. Check the Exchange side (FullAccess / automapping) with ..\Exchange\Test-MailboxPermissions.ps1.' }
