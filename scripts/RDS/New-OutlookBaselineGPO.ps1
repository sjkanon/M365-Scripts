#Requires -Version 5.1
#Requires -Modules GroupPolicy
<#
.SYNOPSIS
    Create or update a user GPO with a best-practice baseline for classic Outlook on RDS / AVD session hosts.

.DESCRIPTION
    Builds one GPO (default "U - Outlook Baseline") with these user settings. Run it again to bring the GPO
    back to this baseline; existing items for the same values are replaced, not duplicated.

    Policies (HKCU\Software\Policies\..., removed again when the GPO no longer applies):
      - Cached Exchange Mode on, with a sync window of -SyncMonths months (smaller OST in FSLogix)
      - Shared mailboxes (CacheOthersMail) and shared non-mail folders (DownloadSharedFolders) not cached:
        they run online, so they update straight away and do not grow the OST
      - Public folder favourites not downloaded
      - No automatic migration to new Outlook (NewOutlookMigrationUserSetting = 0)

    Preferences (HKCU\Software\..., set by Group Policy Preferences):
      - Delete ExcludeExplicitO365Endpoint: that hybrid-only setting sends Outlook around Microsoft 365
      - ExcludeScpLookup = 1: skip the AD service connection point (no on-prem Exchange). Off with -KeepScpLookup
      - ExcludeLastKnownGoodUrl = 1: do not reuse a cached AutoDiscover URL (recovery after the Microsoft
        outage of 12-13 Nov 2026). With -NoLastKnownGoodFix the value is deleted again instead
      - HideNewOutlookToggle = 1: hide the "Try the new Outlook" switch
      - DisableHardwareAcceleration = 1 for Office: no GPU on most session hosts. Off with -KeepHardwareAcceleration

    The GPO is created without a link unless -LinkTo is given. At the end the script lists other GPOs that
    still set ExcludeExplicitO365Endpoint or the same Cached Mode values; unlink or clean those, or the
    order of the links decides which value wins.

    Supports -WhatIf. Read the plan first, then run without it.

.PARAMETER GpoName
    Name of the GPO. Default "U - Outlook Baseline".

.PARAMETER SyncMonths
    Cached Exchange Mode sync window in months (0 = all mail). Default 6.

.PARAMETER LinkTo
    Distinguished name of the OU to link the GPO to (the OU of the users, or of the session hosts when
    loopback processing is on). Without it the GPO is not linked.

.PARAMETER KeepScpLookup
    Do not set ExcludeScpLookup. Use this when mailboxes still live in on-prem Exchange (hybrid).

.PARAMETER NoLastKnownGoodFix
    Delete ExcludeLastKnownGoodUrl instead of setting it. Use this a few weeks after the outage recovery.

.PARAMETER KeepHardwareAcceleration
    Do not turn off hardware graphics acceleration in Office (hosts with a GPU).

.EXAMPLE
    .\New-OutlookBaselineGPO.ps1 -WhatIf

.EXAMPLE
    .\New-OutlookBaselineGPO.ps1 -LinkTo 'OU=Users,OU=Company,DC=contoso,DC=local'

.EXAMPLE
    .\New-OutlookBaselineGPO.ps1 -NoLastKnownGoodFix
#>
[CmdletBinding(SupportsShouldProcess)]
param(
    [string] $GpoName = 'U - Outlook Baseline',
    [ValidateSet(0, 1, 3, 6, 12, 24, 36, 60)]
    [int]    $SyncMonths = 6,
    [string] $LinkTo,
    [switch] $KeepScpLookup,
    [switch] $NoLastKnownGoodFix,
    [switch] $KeepHardwareAcceleration
)

$ErrorActionPreference = 'Stop'
Import-Module GroupPolicy

$pol = 'HKCU\Software\Policies\Microsoft\Office\16.0'
$usr = 'HKCU\Software\Microsoft\Office\16.0'
$ad  = "$usr\Outlook\AutoDiscover"

# Policies: Set-GPRegistryValue (Administrative Templates / Extra Registry Settings)
$policies = @(
    @{ Key = "$pol\Outlook\Cached Mode"; Name = 'Enable';                        Value = 1;           Why = 'Cached Exchange Mode on' }
    @{ Key = "$pol\Outlook\Cached Mode"; Name = 'SyncWindowSetting';             Value = $SyncMonths; Why = "Sync window $SyncMonths months (0 = all)" }
    @{ Key = "$pol\Outlook\Cached Mode"; Name = 'CacheOthersMail';               Value = 0;           Why = 'Shared mailboxes online, not in the OST' }
    @{ Key = "$pol\Outlook\Cached Mode"; Name = 'DownloadSharedFolders';         Value = 0;           Why = 'Shared calendars/contacts online' }
    @{ Key = "$pol\Outlook\Cached Mode"; Name = 'DownloadPublicFolderFavorites'; Value = 0;           Why = 'No public folder favourites in the OST' }
    @{ Key = "$pol\Outlook\Preferences"; Name = 'NewOutlookMigrationUserSetting'; Value = 0;          Why = 'No automatic switch to new Outlook' }
)

# Preferences: Set-GPPrefRegistryValue (Update = set, Delete = remove the value)
$prefs = @(
    @{ Key = $ad; Name = 'ExcludeExplicitO365Endpoint'; Action = 'Delete'; Why = 'Hybrid-only; sends Outlook around Microsoft 365' }
    if (-not $KeepScpLookup) {
        @{ Key = $ad; Name = 'ExcludeScpLookup'; Action = 'Update'; Value = 1; Why = 'No on-prem Exchange: skip the AD SCP' }
    }
    if ($NoLastKnownGoodFix) {
        @{ Key = $ad; Name = 'ExcludeLastKnownGoodUrl'; Action = 'Delete'; Why = 'Outage recovery done: normal AutoDiscover caching again' }
    } else {
        @{ Key = $ad; Name = 'ExcludeLastKnownGoodUrl'; Action = 'Update'; Value = 1; Why = 'Do not reuse a bad cached AutoDiscover URL (outage 13 Nov 2026)' }
    }
    @{ Key = "$usr\Outlook\Options\General"; Name = 'HideNewOutlookToggle'; Action = 'Update'; Value = 1; Why = 'Hide the new Outlook toggle' }
    if (-not $KeepHardwareAcceleration) {
        @{ Key = "$usr\Common\Graphics"; Name = 'DisableHardwareAcceleration'; Action = 'Update'; Value = 1; Why = 'No GPU on the session host' }
    }
)

Write-Host "`nBaseline for GPO '$GpoName'" -ForegroundColor Cyan
$policies | ForEach-Object { [pscustomobject]@{ Type = 'Policy'; Action = 'Set'; Value = "$($_.Key)\$($_.Name) = $($_.Value)"; Why = $_.Why } } |
    Format-Table -AutoSize -Wrap
$prefs | ForEach-Object { [pscustomobject]@{ Type = 'Preference'; Action = $_.Action; Value = "$($_.Key)\$($_.Name)$(if ($_.Action -eq 'Update') { " = $($_.Value)" })"; Why = $_.Why } } |
    Format-Table -AutoSize -Wrap

# ---------------- GPO ----------------
$gpo = Get-GPO -Name $GpoName -ErrorAction SilentlyContinue
if (-not $gpo) {
    if ($PSCmdlet.ShouldProcess($GpoName, 'Create GPO')) {
        $gpo = New-GPO -Name $GpoName -Comment ("Outlook baseline for RDS/AVD, built by New-OutlookBaselineGPO.ps1 on {0:yyyy-MM-dd}. Shared mailboxes online, AutoDiscover straight to Microsoft 365. Run the script again to change it; do not edit by hand." -f (Get-Date))
        # User settings only
        $gpo.GpoStatus = 'ComputerSettingsDisabled'
    }
} else {
    Write-Host "GPO '$GpoName' exists (modified $($gpo.ModificationTime)); bringing it to the baseline." -ForegroundColor Yellow
}

foreach ($p in $policies) {
    if ($PSCmdlet.ShouldProcess("$GpoName : $($p.Key)\$($p.Name)", "Policy = $($p.Value)")) {
        Set-GPRegistryValue -Name $GpoName -Key $p.Key -ValueName $p.Name -Type DWord -Value $p.Value | Out-Null
    }
}

foreach ($p in $prefs) {
    if ($PSCmdlet.ShouldProcess("$GpoName : $($p.Key)\$($p.Name)", "Preference $($p.Action)")) {
        # Set-GPPrefRegistryValue adds a new item each call; remove what is there for this value first.
        if ($gpo) {
            Remove-GPPrefRegistryValue -Name $GpoName -Context User -Key $p.Key -ValueName $p.Name -ErrorAction SilentlyContinue | Out-Null
        }
        if ($p.Action -eq 'Delete') {
            Set-GPPrefRegistryValue -Name $GpoName -Context User -Key $p.Key -ValueName $p.Name -Type DWord -Value 0 -Action Delete | Out-Null
        } else {
            Set-GPPrefRegistryValue -Name $GpoName -Context User -Key $p.Key -ValueName $p.Name -Type DWord -Value $p.Value -Action Update | Out-Null
        }
    }
}

if ($LinkTo) {
    $linked = $gpo -and ((Get-GPInheritance -Target $LinkTo).GpoLinks | Where-Object DisplayName -eq $GpoName)
    if ($linked) {
        Write-Host "Already linked to $LinkTo"
    } elseif ($PSCmdlet.ShouldProcess($LinkTo, "Link GPO '$GpoName'")) {
        New-GPLink -Name $GpoName -Target $LinkTo -LinkEnabled Yes | Out-Null
    }
} else {
    Write-Host "`nNot linked. Link it with -LinkTo, or in GPMC." -ForegroundColor Yellow
}

# ---------------- Conflicts ----------------
Write-Host "`nOther GPOs that set the same values:" -ForegroundColor Cyan
# What a value looks like in a GPO report: the value name as a whole word, or the ADMX display name.
# 'Enable' alone matches every report (<Enabled>), so that one is only matched with its key or policy name.
$patterns = [ordered]@{
    'Enable'                         = 'Cached Mode\\Enable(?!\w)|Use Cached Exchange Mode for new and existing Outlook profiles'
    'SyncWindowSetting'              = '(?<!\w)SyncWindowSetting(?!\w)|Cached Exchange Mode Sync Settings'
    'DownloadSharedFolders'          = '(?<!\w)DownloadSharedFolders(?!\w)|Download shared non-mail folders'
    'DownloadPublicFolderFavorites'  = '(?<!\w)DownloadPublicFolderFavorites(?!\w)|Download Public Folder Favorites'
}
foreach ($n in @($policies.Name) + @($prefs.Name) | Select-Object -Unique) {
    if (-not $patterns.Contains($n)) { $patterns[$n] = "(?<!\w)$([regex]::Escape($n))(?!\w)" }
}
$found = $false
foreach ($other in Get-GPO -All | Where-Object DisplayName -ne $GpoName) {
    $xml = Get-GPOReport -Guid $other.Id -ReportType Xml
    $hit = @($patterns.Keys | Where-Object { $xml -match $patterns[$_] })
    if ($hit) {
        $found = $true
        Write-Host ("  {0}: {1}" -f $other.DisplayName, ($hit -join ', ')) -ForegroundColor Yellow
    }
}
if (-not $found) { Write-Host '  none' }
else { Write-Host '  Unlink these or remove those items, otherwise the link order decides which value wins.' -ForegroundColor Yellow }

Write-Host "`nAfter linking: users sign out and back in (not just disconnect), then restart Outlook." -ForegroundColor Cyan
