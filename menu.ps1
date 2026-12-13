#Requires -Version 5.1
# Cross-platform: Windows (PS 5.1+), macOS and Linux (PS 7+)
<#
.SYNOPSIS
    Interactive launcher menu for all M365-Scripts tools.

.DESCRIPTION
    Press a number key or letter key to launch a script or M365 management function.
    M365 functions (B–E) lazy-load functies.ps1 on first use — Graph authentication
    is only triggered when you first select an M365 option.
#>

$ROOT = $PSScriptRoot
$script:FunctiesLoaded = $false

function Set-StartupLauncher {
    param(
        [Parameter(Mandatory = $true)]
        [bool]$Enable
    )

    if (-not $IsWindows) {
        Write-Warning 'Startup shortcut setup is only supported on Windows.'
        return
    }

    $startupDir = [Environment]::GetFolderPath('Startup')
    $shortcutPath = Join-Path $startupDir 'M365-Scripts Launcher.lnk'

    if (-not $Enable) {
        if (Test-Path $shortcutPath) {
            Remove-Item -Path $shortcutPath -Force
            Write-Host "  Removed startup shortcut: $shortcutPath" -ForegroundColor Green
        } else {
            Write-Host '  Startup shortcut was not present.' -ForegroundColor DarkGray
        }
        return
    }

    $pwshPath = (Get-Command pwsh -ErrorAction SilentlyContinue).Source
    if (-not $pwshPath) {
        throw 'pwsh.exe not found on PATH. Install PowerShell 7 to enable startup launcher.'
    }

    $shell = New-Object -ComObject WScript.Shell
    $shortcut = $shell.CreateShortcut($shortcutPath)
    $shortcut.TargetPath = $pwshPath
    $shortcut.Arguments = "-NoLogo -NoProfile -ExecutionPolicy Bypass -File `"$ROOT\load.ps1`""
    $shortcut.WorkingDirectory = $ROOT
    $shortcut.Description = 'Start M365-Scripts launcher at sign-in'
    $shortcut.Save()

    Write-Host "  Startup shortcut created: $shortcutPath" -ForegroundColor Green
}

# ── Fallback: ask for UPN if not set by load.ps1 ─────────────────────────────
if (-not $global:upn) {
    Write-Host ""
    $global:upn = Read-Host "  Admin UPN"
}

# ── Lazy-load functies.ps1 ────────────────────────────────────────────────────
function Import-Functies {
    if ($script:FunctiesLoaded) { return $true }

    $path = Join-Path $ROOT 'scripts\Startup\functies.ps1'
    if (-not (Test-Path $path)) {
        Write-Host ""
        Write-Host "  [ERROR] functies.ps1 not found: $path" -ForegroundColor Red
        Write-Host "  Press any key to return..."
        $null = [Console]::ReadKey($true)
        return $false
    }

    Write-Host "  Loading M365 functions and connecting to Graph..." -ForegroundColor DarkGray

    try {
        . $path

        if ($global:authMode -eq 'GDAP' -and $global:defaultCustomerDomain -and -not $global:cid) {
            Write-Host "  Selecting GDAP customer tenant: $($global:defaultCustomerDomain)" -ForegroundColor DarkGray
            try {
                Connect-Tenant -Domain $global:defaultCustomerDomain
            } catch {
                Write-Warning "Could not auto-select default customer domain '$($global:defaultCustomerDomain)': $($_.Exception.Message)"
            }
        }

        $script:FunctiesLoaded = $true
        return $true
    } catch {
        Write-Host "  [ERROR] Failed to load functies.ps1: $($_.Exception.Message)" -ForegroundColor Red
        Write-Host "  Press any key to return..."
        $null = [Console]::ReadKey($true)
        return $false
    }
}

# ── Run a submenu ─────────────────────────────────────────────────────────────
function Invoke-Submenu {
    param(
        [string] $Title,
        [array]  $Items
    )

    while ($true) {
        Clear-Host
        Write-Host ""
        Write-Host "  ================================================" -ForegroundColor Cyan
        Write-Host "   $Title" -ForegroundColor Cyan
        Write-Host "  ================================================" -ForegroundColor Cyan
        Write-Host ""

        foreach ($item in $Items) {
            Write-Host ("  [{0}] {1}" -f $item.Key, $item.Label)
        }

        Write-Host ""
        Write-Host "  [0] / [Esc]  Back"
        Write-Host ""
        Write-Host "  ================================================" -ForegroundColor Cyan
        Write-Host ""
        Write-Host "  Press a key:" -ForegroundColor Yellow

        $keyInfo = [Console]::ReadKey($true)
        if ($keyInfo.KeyChar -eq '0' -or $keyInfo.Key -eq [ConsoleKey]::Escape) { return }

        $selected = $Items | Where-Object { $_.Key -eq $keyInfo.KeyChar.ToString().ToUpper() } | Select-Object -First 1
        if ($selected) {
            Clear-Host
            Write-Host ""
            Write-Host "  ── $($selected.Label.Split('—')[0].Trim()) ──" -ForegroundColor Cyan
            Write-Host ""
            try {
                & $selected.Action
            } catch {
                Write-Host ""
                Write-Host "  [ERROR] $($_.Exception.Message)" -ForegroundColor Red
            }
            Write-Host ""
            Write-Host "  Press any key to return..." -ForegroundColor DarkGray
            $null = [Console]::ReadKey($true)
        }
    }
}

# ── Printer submenu ───────────────────────────────────────────────────────────

$PrinterSubmenu = @(
    @{ Key='1'; Label='Install-Printer     — install printer drivers (from GitHub) and printers from a JSON file'; Action={
        $cfg = Read-Host "  JSON file or https URL"
        $a = @{ ConfigPath = $cfg }
        $sel = Read-Host "  Only these printers, comma separated (empty = all)"
        if ($sel) { $a['Printer'] = @($sel -split '[,;]' | ForEach-Object { $_.Trim() } | Where-Object { $_ }) }
        $apply = Read-Host "  Install now (not just check)? [y/N]"
        if ($apply -notmatch '^[Yy]') { $a['CheckOnly'] = $true }
        else { $a['Confirm'] = $false }   # already answered here, don't ask twice
        & "$ROOT\scripts\Device\Printer\Install-Printer.ps1" @a
    }}
    @{ Key='2'; Label='Export-Printer      — printers, settings (JSON) and drivers of this machine to a zip in C:\Temp'; Action={
        $a = @{}
        $sel = Read-Host "  Only these printers, comma separated (empty = all)"
        if ($sel) { $a['Printer'] = @($sel -split '[,;]' | ForEach-Object { $_.Trim() } | Where-Object { $_ }) }
        $out = Read-Host "  Output folder [C:\Temp]"
        if ($out) { $a['OutputPath'] = $out }
        $drv = Read-Host "  Include the drivers? [Y/n]"
        if ($drv -match '^[Nn]') { $a['NoDriver'] = $true }
        & "$ROOT\scripts\Device\Printer\Export-Printer.ps1" @a
    }}
    @{ Key='3'; Label='New-PrinterGroup    — one AD or Entra ID group per printer (SG-U-PRINTM-<printer>) from a printer x user matrix'; Action={
        $a = @{ MatrixPath = (Read-Host "  Matrix file (tab/; separated, printers x users)") }
        $dir = Read-Host "  AD groups (domain-joined/hybrid, users sign in with AD) or Entra (Entra-joined)? [AD/entra]"
        if ($dir -match '^[Ee]') {
            $a['Directory'] = 'Entra'
            $tenant = Read-Host "  Tenant (domain or id; empty = the current/GDAP tenant, shown before anything changes)"
            if ($tenant) { $a['TenantId'] = $tenant }
            $wb = Read-Host "  Hybrid: does Cloud Sync write the groups back to AD (use the AD copies)? [y/N]"
            if ($wb -match '^[Yy]') { $a['AdWriteback'] = $true }
        } else {
            $a['Directory'] = 'AD'
            $ou = Read-Host "  OU for new groups, in Entra Connect's sync scope (empty = preview only)"
            if ($ou) { $a['OU'] = $ou }
        }
        $cfg = Read-Host "  printers.json to write the group permissions into (empty = none)"
        if ($cfg) { $a['ConfigPath'] = $cfg }
        $apply = Read-Host "  Create the groups now (not just preview)? [y/N]"
        if ($apply -match '^[Yy]') { $a['Apply'] = $true }
        & "$ROOT\scripts\Device\Printer\New-PrinterGroup.ps1" @a
    }}
)

# ── M365 submenus ─────────────────────────────────────────────────────────────

$ExchangeSubmenu = @(
    @{ Key='1'; Label='Add-SharedMailboxAccess   — grant full access + SendAs'; Action={
        $user    = Read-Host "  User (UPN or alias)"
        $mailbox = Read-Host "  Mailbox (UPN or alias)"
        $auto    = Read-Host "  AutoMapping? [y/N]"
        $p = @{ User=$user; Mailbox=$mailbox }
        if ($auto -match '^[Yy]') { $p['AutoMapping'] = $true }
        Add-SharedMailboxAccess @p
    }}
    @{ Key='2'; Label='Set-MailboxLocale         — set language + timezone for all mailboxes'; Action={
        $lang = Read-Host "  Language LCID [1043=NL  2060=FR  1033=EN]"
        $tz   = Read-Host "  TimeZone [W. Europe Standard Time]"
        $p = @{}
        if ($lang) { $p['Language'] = [int]$lang }
        if ($tz)   { $p['TimeZone'] = $tz }
        Set-MailboxLocale @p
    }}
    @{ Key='3'; Label='Add-MailboxAlias          — add email alias to a mailbox'; Action={
        Add-MailboxAlias
    }}
    @{ Key='4'; Label='Get-MailboxAliases        — list all mailbox SMTP addresses'; Action={
        Get-MailboxAliases | Format-Table -AutoSize
    }}
    @{ Key='5'; Label='Export-DistributionGroups — export all DGs to CSV'; Action={
        Export-DistributionGroups
    }}
    @{ Key='6'; Label='Set-AutoReply             — configure out-of-office reply'; Action={
        Set-AutoReply
    }}
    @{ Key='7'; Label='Enable-CopyOfSentItems    — enable sent-item copy for all mailboxes'; Action={
        Enable-CopyOfSentItems
    }}
    @{ Key='8'; Label='Test-CalendarPermissions  — audit calendar folder permissions'; Action={
        $mbx = Read-Host "  Mailbox UPN (leave blank for all)"
        $p = @{}
        if ($mbx) { $p['Mailbox'] = $mbx }
        & "$ROOT\scripts\Exchange\Test-CalendarPermissions.ps1" @p
    }}
    @{ Key='9'; Label='Test-MailboxPermissions   — audit Full Access / Send As / Send on Behalf'; Action={
        $mbx = Read-Host "  Mailbox UPN (leave blank for all)"
        $p = @{}
        if ($mbx) { $p['Mailbox'] = $mbx }
        & "$ROOT\scripts\Exchange\Test-MailboxPermissions.ps1" @p
    }}
    @{ Key='A'; Label='Test-GroupPermissions     — audit DG managers / Send As / Send on Behalf'; Action={
        $grp = Read-Host "  Group email or name (leave blank for all)"
        $inc = Read-Host "  Include member list? [y/N]"
        $p = @{}
        if ($grp) { $p['Group'] = $grp }
        if ($inc -match '^[Yy]') { $p['IncludeMembers'] = $true }
        & "$ROOT\scripts\Exchange\Test-DistributionGroupPermissions.ps1" @p
    }}
    @{ Key='B'; Label='Test-DkimConfig          — validate DKIM signing config and DNS records'; Action={
        $domain = Read-Host "  Domain (leave blank for all)"
        $p = @{}
        if ($domain) { $p['Domain'] = $domain }
        & "$ROOT\scripts\Exchange\Test-DkimConfig.ps1" @p
    }}
    @{ Key='C'; Label='Get-ExternalForwards     — audit mailboxes with external forwarding'; Action={
        $mbx = Read-Host "  Mailbox UPN (leave blank for all)"
        $p = @{}
        if ($mbx) { $p['Mailbox'] = $mbx }
        & "$ROOT\scripts\Exchange\Get-ExternalForwards.ps1" @p
    }}
    @{ Key='D'; Label='Get-MailboxSizes         — report mailbox sizes sorted by storage used'; Action={
        $mbx = Read-Host "  Mailbox UPN (leave blank for all)"
        $p = @{}
        if ($mbx) { $p['Mailbox'] = $mbx }
        & "$ROOT\scripts\Exchange\Get-MailboxSizes.ps1" @p
    }}
    @{ Key='E'; Label='Move-InboxToArchive      — archive Inbox messages to Archive folder'; Action={
        $path  = Join-Path $ROOT 'scripts\Exchange\Move-InboxToArchive.ps1'
        $mbx   = Read-Host "  Mailbox UPN"
        $after = Read-Host "  Only messages on/after this date [yyyy-MM-dd] (optional)"
        $before = Read-Host "  Only messages before this date [yyyy-MM-dd] (optional)"
        # -Delegated needs your own Full Access on the mailbox, which a GDAP partner cannot get.
        $deleg = if ($global:authMode -eq 'GDAP') { 'n' } else { Read-Host "  Delegated mode (you have Full Access on the mailbox, no temp app)? [y/N]" }
        $p = @{ Mailbox = $mbx }
        if ($after)  { $p['After']  = [datetime]$after }
        if ($before) { $p['Before'] = [datetime]$before }
        if ($deleg -match '^[Yy]') { $p['Delegated'] = $true }
        & $path @p
        $confirm = Read-Host "  Preview completed. Add -Apply to actually move messages? [y/N]"
        if ($confirm -match '^[Yy]') { & $path @p -Apply }
    }}
    @{ Key='F'; Label='Set-DL-Dynamic-Static    — resolve a dynamic DG into a static group'; Action={
        $path  = Join-Path $ROOT 'scripts\Exchange\Set-Distributionlist-dynamic-static.ps1'
        $dyn   = Read-Host "  Dynamic distribution group identity"
        $tgt   = Read-Host "  Target static group identity"
        $clear = Read-Host "  Clear existing target members first? [y/N]"
        $whatIf = Read-Host "  Preview only (-WhatIf), no changes made? [Y/n]"
        $p = @{ DynamicGroupIdentity = $dyn; TargetGroupIdentity = $tgt }
        if ($clear -match '^[Yy]') { $p['ClearTargetMembers'] = $true }
        if ($whatIf -notmatch '^[Nn]') { $p['WhatIf'] = $true }
        & $path @p
    }}
    @{ Key='G'; Label='Get-MessageTraceReport   — who received what, when, and where it was forwarded'; Action={
        $mbx  = Read-Host "  Mailbox UPN (traces sent + received, leave blank to filter manually)"
        $days = Read-Host "  Days back [2]"
        $p = @{}
        if ($mbx)  { $p['Mailbox'] = $mbx }
        else {
            $snd = Read-Host "  Sender address (optional)"
            $rcp = Read-Host "  Recipient address (optional)"
            if ($snd) { $p['Sender']    = $snd }
            if ($rcp) { $p['Recipient'] = $rcp }
        }
        if ($days) { $p['Days'] = [int]$days }
        $det = Read-Host "  Include per-hop delivery details (slower, shows redirects)? [y/N]"
        if ($det -match '^[Yy]') { $p['IncludeDetails'] = $true }
        & "$ROOT\scripts\Exchange\Get-MessageTraceReport.ps1" @p
    }}
    @{ Key='H'; Label='Get-CalendarMappings     — where a calendar is mapped in Outlook (search by keyword, e.g. balie)'; Action={
        $kw = Read-Host "  Calendar keyword, e.g. balie (leave blank for a full report)"
        $p = @{}
        if ($kw) {
            $p['Search'] = $kw
        } else {
            $mbx = Read-Host "  Mailbox UPN(s), comma-separated (leave blank for all mailboxes)"
            if ($mbx) { $p['Mailbox'] = @($mbx -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ }) }
        }
        & "$ROOT\scripts\Exchange\Get-CalendarMappings.ps1" @p
    }}
    @{ Key='I'; Label='Convert-SharedCalendar   — move a shared calendar out of a user mailbox into a room/equipment mailbox'; Action={
        $path = Join-Path $ROOT 'scripts\Exchange\Convert-SharedCalendarToResource.ps1'
        $mbx  = Read-Host "  User mailbox that holds the calendar"
        $cal  = Read-Host "  Calendar name, e.g. Balie"
        $name = Read-Host "  Name of the new resource mailbox [$cal]"
        $type = Read-Host "  [R]oom or [E]quipment [R]"
        $p = @{ Mailbox = $mbx; Calendar = $cal }
        if ($name) { $p['ResourceName'] = $name }
        if ($type -match '^[Ee]') { $p['ResourceType'] = 'Equipment' }
        # Always a preview first; the real run is a second, explicit step.
        & $path @p
        $apply = Read-Host "  Preview done. Create the mailbox and copy everything now? [y/N]"
        if ($apply -notmatch '^[Yy]') { return }
        $p['Apply'] = $true
        if ((Read-Host "  Send users a sharing invitation? [Y/n]") -notmatch '^[Nn]') { $p['SendSharingInvitation'] = $true }
        if ((Read-Host "  Remove the original calendar once every item is verified? [y/N]") -match '^[Yy]') { $p['RemoveSourceCalendar'] = $true }
        & $path @p
    }}
    @{ Key='J'; Label='Move-SharedCalendar      — all in one: find a calendar by keyword and move it to a resource mailbox'; Action={
        $kw   = Read-Host "  Calendar keyword, e.g. balie"
        $type = Read-Host "  [R]oom or [E]quipment [R]"
        $keep = Read-Host "  Give the original owner rights on the new calendar? [Y/n] (n for an archived mailbox)"
        $p = @{ Search = $kw }
        if ($type -match '^[Ee]') { $p['ResourceType'] = 'Equipment' }
        if ($keep -match '^[Nn]') { $p['SourceOwnerRights'] = 'None' }
        # The script previews first and then asks itself whether to go ahead.
        & "$ROOT\scripts\Exchange\Move-SharedCalendar.ps1" @p
    }}
    @{ Key='K'; Label='Get-DLMembers            — export distribution list members to Excel (filter by address or domain)'; Action={
        $grp = Read-Host "  List email or name (leave blank for all lists)"
        $mbr = Read-Host "  Only lists containing this address or domain, e.g. @be.verizon.com or *.verizon.com (optional)"
        $rec = Read-Host "  Expand nested lists (slower, but finds people behind a nested group)? [y/N]"
        $dyn = Read-Host "  Include dynamic distribution groups? [y/N]"
        $m365 = Read-Host "  Include Microsoft 365 groups? [y/N]"
        $p = @{}
        if ($grp)  { $p['Group']  = $grp }
        if ($mbr)  { $p['Member'] = $mbr }
        if ($rec  -match '^[Yy]') { $p['Recurse']           = $true }
        if ($dyn  -match '^[Yy]') { $p['IncludeDynamic']    = $true }
        if ($m365 -match '^[Yy]') { $p['IncludeM365Groups'] = $true }
        & "$ROOT\scripts\Exchange\Get-DistributionGroupMembers.ps1" @p
    }}
    @{ Key='L'; Label='Restore-MailboxMessages  — put back mail moved/deleted on a date, and show who did it'; Action={
        $path = Join-Path $ROOT 'scripts\Exchange\Restore-MailboxMessages.ps1'
        $mbx  = Read-Host "  Mailbox UPN"
        $day  = Read-Host "  Date the messages were moved/deleted [yyyy-MM-dd]"
        $scope = Read-Host "  [O]nly that day, or everything from that date [U]ntil now? [O]"
        $arc  = Read-Host "  Also move unaudited Archive items back to the Inbox (e.g. after Move-InboxToArchive)? [y/N]"
        $p = @{ Mailbox = $mbx }
        if ($scope -match '^[Uu]') { $p['After'] = [datetime]$day } else { $p['Date'] = [datetime]$day }
        if ($arc -match '^[Yy]') { $p['UnauditedArchiveToInbox'] = $true }
        # Always a preview first - it also shows who did what - then an explicit second step.
        & $path @p
        $confirm = Read-Host "  Preview completed. Put the messages back now (-Apply)? [y/N]"
        if ($confirm -match '^[Yy]') { & $path @p -Apply }
    }}
    @{ Key='M'; Label='Send-MailboxForward      — forward a mailbox to another address, new mail + the last N days'; Action={
        $path = Join-Path $ROOT 'scripts\Exchange\Send-MailboxForward.ps1'
        $mbx  = Read-Host "  Mailbox UPN whose mail is forwarded"
        $to   = Read-Host "  Forward to (internal or external address)"
        $days = Read-Host "  Also forward the mail of the last N days [30] (0 = only the rule)"
        $keep = Read-Host "  Keep a copy in the mailbox? [Y/n]"
        $p = @{ Mailbox = $mbx; ForwardTo = $to }
        if ($days -eq '0') { $p['SkipBackfill'] = $true } elseif ($days) { $p['Days'] = [int]$days }
        if ($keep -match '^[Nn]') { $p['NoKeepCopy'] = $true }
        # Always a preview first, then an explicit second step.
        & $path @p
        $confirm = Read-Host "  Preview completed. Set the rule and forward now (-Apply)? [y/N]"
        if ($confirm -match '^[Yy]') { & $path @p -Apply }
    }}
    @{ Key='P'; Label='Remove-PhishingMessage   — delete a phishing mail from one or all mailboxes'; Action={
        $mbx = Read-Host "  Mailbox UPN(s), comma-separated (leave blank for ALL mailboxes)"
        $mid = Read-Host "  Internet MessageId (most precise, leave blank to filter otherwise)"
        $p = @{}
        if ($mbx) { $p['Mailbox'] = @($mbx -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ }) }
        if ($mid) { $p['MessageId'] = $mid }
        else {
            $snd = Read-Host "  Sender address (optional)"
            $sub = Read-Host "  Subject, wildcards allowed (optional)"
            if ($snd) { $p['Sender']  = $snd }
            if ($sub) { $p['Subject'] = $sub }
        }
        $del = Read-Host "  Delete type: [S]oftDelete / [H]ardDelete / [R]ecycle [S]"
        switch -Regex ($del) {
            '^[Hh]' { $p['DeleteType'] = 'HardDelete' }
            '^[Rr]' { $p['DeleteType'] = 'Recycle' }
            default { $p['DeleteType'] = 'SoftDelete' }
        }
        # Dry run unless explicitly confirmed - deletion is not undoable on HardDelete.
        $apply = Read-Host "  Actually DELETE? Type DELETE to confirm, anything else = dry run"
        if ($apply -ceq 'DELETE') { $p['Apply'] = $true }
        & "$ROOT\scripts\Exchange\Remove-PhishingMessage.ps1" @p
    }}
)

$EntraSubmenu = @(
    @{ Key='1'; Label='Get-TenantAdmins      — list Global Administrators'; Action={
        Get-TenantAdmins | Format-Table -AutoSize
    }}
    @{ Key='2'; Label='Add-TenantDomain      — add and verify a new domain'; Action={
        Add-TenantDomain
    }}
    @{ Key='3'; Label='Get-TenantLicenses    — show license assignment counts'; Action={
        Get-TenantLicenses | Format-Table -AutoSize
    }}
    @{ Key='4'; Label='Get-TenantUsers       — list all users'; Action={
        Get-TenantUsers | Format-Table -AutoSize
    }}
    @{ Key='5'; Label='Add-TenantAdmin       — grant Global Admin to a user'; Action={
        Add-TenantAdmin
    }}
    @{ Key='6'; Label='Reset-UserPassword    — reset a user password'; Action={
        Reset-UserPassword
    }}
    @{ Key='7'; Label='Export-SignInLogs     — export sign-in audit logs to CSV'; Action={
        $days = Read-Host "  Days back [30]"
        if ($days) { Export-SignInLogs -Days ([int]$days) } else { Export-SignInLogs }
    }}
    @{ Key='8'; Label='Get-EntraApplication  — find an Enterprise Application'; Action={
        Get-EntraApplication | Format-List
    }}
    @{ Key='9'; Label='Remove-M365Users      — bulk delete user accounts'; Action={
        $path = Join-Path $ROOT 'scripts\Entra\Remove-M365Users.ps1'
        $csv  = Read-Host "  CSV/TXT path (or leave blank for -UserList)"
        if ($csv) {
            & $path -CsvPath $csv
            $confirm = Read-Host "  Dry run completed. Add -Apply to delete? [y/N]"
            if ($confirm -match '^[Yy]') { & $path -CsvPath $csv -Apply }
        } else {
            $users = Read-Host "  UPNs (comma-separated)"
            $list  = $users -split '\s*,\s*'
            & $path -UserList $list
            $confirm = Read-Host "  Dry run completed. Add -Apply to delete? [y/N]"
            if ($confirm -match '^[Yy]') { & $path -UserList $list -Apply }
        }
    }}
    @{ Key='A'; Label='Test-M365GroupMembership — audit M365 group owners and members'; Action={
        $grp = Read-Host "  Group name or ID (leave blank for all)"
        $p = @{}
        if ($grp) { $p['Group'] = $grp }
        & "$ROOT\scripts\Entra\Test-M365GroupMembership.ps1" @p
    }}
    @{ Key='B'; Label='New-M365User             — create a single new user'; Action={
        $upn  = Read-Host "  UPN (e.g. j.doe@contoso.com)"
        $dn   = Read-Host "  Display name"
        $fn   = Read-Host "  First name (optional)"
        $ln   = Read-Host "  Last name (optional)"
        $dept = Read-Host "  Department (optional)"
        $sku  = Read-Host "  License SKU (optional, e.g. ENTERPRISEPACK)"
        $p = @{ UserPrincipalName = $upn; DisplayName = $dn }
        if ($fn)   { $p['GivenName']   = $fn }
        if ($ln)   { $p['Surname']     = $ln }
        if ($dept) { $p['Department']  = $dept }
        if ($sku)  { $p['LicenseSkuId'] = $sku }
        & "$ROOT\scripts\Entra\New-M365User.ps1" @p
    }}
    @{ Key='C'; Label='Import-M365Users         — bulk create users from CSV (dry run first)'; Action={
        $path = Join-Path $ROOT 'scripts\Entra\Import-M365Users.ps1'
        $csv  = Read-Host "  CSV path"
        $sku  = Read-Host "  Default license SKU for all users (optional)"
        $p = @{ CsvPath = $csv }
        if ($sku) { $p['LicenseSkuId'] = $sku }
        & $path @p
        $confirm = Read-Host "  Dry run completed. Add -Apply to create accounts? [y/N]"
        if ($confirm -match '^[Yy]') { & $path @p -Apply }
    }}
    @{ Key='D'; Label='New-TemporaryCA          — create temporary CA for user/group'; Action={
        $path   = Join-Path $ROOT 'scripts\Entra\New-TemporaryConditionalAccessPolicy.ps1'
        $typeIn = Read-Host "  Target type [User/Group]"
        $target = Read-Host "  Target object ID"
        $name   = Read-Host "  Policy name (suffix)"
        $modeTime = Read-Host "  Timing mode [Duration/DateTime]"
        $mode   = Read-Host "  Action [RequireMfa/Block]"
        $state  = Read-Host "  State [enabled/reportOnly/disabled]"
        $auto   = Read-Host "  Auto cleanup immediately at expiry in this session? [Y/n]"

        $p = @{}
        $p['TargetType'] = if ($typeIn -match '^(group|g)$') { 'Group' } else { 'User' }
        $p['TargetId']   = $target
        $p['DisplayName'] = $name

        if ($modeTime -match '^(datetime|date|dt)$') {
            $startAt = Read-Host "  Start local datetime [yyyy-MM-dd HH:mm]"
            $endAt   = Read-Host "  End local datetime   [yyyy-MM-dd HH:mm]"
            $p['StartDateTimeLocal'] = [datetime]$startAt
            $p['EndDateTimeLocal']   = [datetime]$endAt
        } else {
            $hours  = Read-Host "  Duration in hours [4]"
            $p['DurationHours'] = if ($hours) { [int]$hours } else { 4 }
        }

        $p['Action'] = if ($mode -match '^(block|b)$') { 'Block' } else { 'RequireMfa' }

        if ($state -match '^(report|reportonly|enabledforreportingbutnotenforced)$') {
            $p['State'] = 'enabledForReportingButNotEnforced'
        } elseif ($state -match '^(disabled|off)$') {
            $p['State'] = 'disabled'
        } else {
            $p['State'] = 'enabled'
        }

        if ($auto -match '^[Nn]') { $p['NoAutoCleanup'] = $true }
        & $path @p

        if ($p['TargetType'] -eq 'User') {
            $makeTap = Read-Host "  Also create TAP code for this user? [y/N]"
            if ($makeTap -match '^[Yy]') {
                $tapPath = Join-Path $ROOT 'scripts\Entra\New-UserTemporaryAccessPass.ps1'
                $tapMinutes = Read-Host "  TAP lifetime in minutes [60]"
                $tapOnce = Read-Host "  TAP one-time only? [Y/n]"

                $tp = @{ UserId = $target }
                $tp['LifetimeMinutes'] = if ($tapMinutes) { [int]$tapMinutes } else { 60 }
                if ($tapOnce -notmatch '^[Nn]') { $tp['IsUsableOnce'] = $true }
                & $tapPath @tp
            }
        }
    }}
    @{ Key='E'; Label='Remove-TemporaryCA       — cleanup temporary CA policies'; Action={
        $path = Join-Path $ROOT 'scripts\Entra\Remove-TemporaryConditionalAccessPolicies.ps1'
        $id   = Read-Host "  Specific policy ID (optional)"
        if ($id) {
            & $path -PolicyId $id
            return
        }

        $all = Read-Host "  Remove ALL TEMP-CA policies? [y/N]"
        if ($all -match '^[Yy]') {
            & $path -RemoveAllTempPolicies
        } else {
            & $path
        }
    }}
    @{ Key='F'; Label='New-UserTAP              — create Temporary Access Pass'; Action={
        $path = Join-Path $ROOT 'scripts\Entra\New-UserTemporaryAccessPass.ps1'
        $user = Read-Host "  User object ID or UPN"
        $mins = Read-Host "  TAP lifetime in minutes [60]"
        $once = Read-Host "  TAP one-time only? [Y/n]"

        $p = @{ UserId = $user }
        $p['LifetimeMinutes'] = if ($mins) { [int]$mins } else { 60 }
        if ($once -notmatch '^[Nn]') { $p['IsUsableOnce'] = $true }
        & $path @p
    }}
    @{ Key='G'; Label='Get-M365UserLicenses     — report assigned licenses for a set of users'; Action={
        $path = Join-Path $ROOT 'scripts\Entra\Get-M365UserLicenses.ps1'
        $csv  = Read-Host "  CSV/TXT path (or leave blank for a UPN list)"
        if ($csv) {
            & $path -CsvPath $csv
        } else {
            $users = Read-Host "  UPNs/emails (comma-separated)"
            & $path -UserList ($users -split '\s*,\s*')
        }
    }}
    @{ Key='H'; Label='Import-CA-Baseline       — import the community CA baseline'; Action={
        $path   = Join-Path $ROOT 'scripts\Entra\Import-ConditionalAccessBaseline.ps1'
        $action = Read-Host "  Action [Import/SetState] [Import]"
        if ($action -match '^(setstate)$') {
            $target = Read-Host "  Target state [disabled/enabledForReportingButNotEnforced/enabled]"
            & $path -Action SetState -TargetState $target
        } else {
            $state = Read-Host "  Policy state on import [disabled/enabledForReportingButNotEnforced] [disabled]"
            $p = @{}
            if ($state) { $p['PolicyStateOnImport'] = $state }
            & $path @p
        }
    }}
    @{ Key='I'; Label='Set-UserManager          — report/bulk-set manager for a set of users'; Action={
        $path = Join-Path $ROOT 'scripts\Entra\Set-UserManager.ps1'
        $mode = Read-Host "  Select users by [G]roup name / [D]epartment / [C]urrent manager / [U]PN list"
        $p = @{}
        switch -Regex ($mode) {
            '^[Gg]' { $p['GroupName']      = Read-Host "  Group display name" }
            '^[Dd]' { $p['Department']     = Read-Host "  Department" }
            '^[Cc]' { $p['CurrentManager'] = Read-Host "  Current manager UPN or object ID" }
            default { $p['UserList']       = (Read-Host "  UPNs (comma-separated)") -split '\s*,\s*' }
        }
        $newMgr = Read-Host "  New manager UPN (leave blank to only report current managers)"
        if ($newMgr) { $p['NewManager'] = $newMgr }
        & $path @p
    }}
)

$MspSubmenu = @(
    @{ Key='1'; Label='New-MspAdmin              — create MSP admin account in tenant'; Action={
        New-MspAdmin
    }}
    @{ Key='2'; Label='Set-MspAdminAsGroupOwner  — set MSP admin as group owner'; Action={
        Set-MspAdminAsGroupOwner
    }}
    @{ Key='3'; Label='Reset-MspAdminPassword    — reset MSP admin password'; Action={
        Reset-MspAdminPassword
    }}
)

# ── Menu items ────────────────────────────────────────────────────────────────
# Script items  : Key, FKey, Category, Label, Script, Params
# Action items  : Key, FKey, Category, Label, Action, [NoWait]
#   NoWait=$true  — item manages its own UI loop (submenus); skip "press any key"
$menu = @(
    [PSCustomObject]@{ Key='1'; FKey=[ConsoleKey]::F1; Category='Testing'
        Label='Test-Ports          — check open TCP ports on any host'
        Script="$ROOT\scripts\Network\Test-Ports.ps1"
        Params={
            $target  = Read-Host "  Target (IP or hostname)"
            $ports   = Read-Host "  Ports  (e.g. 80,443 or 1294:1494 or 80,1294:1494)"
            $timeout = Read-Host "  Timeout ms [500]"
            if (-not $timeout) { $timeout = 500 }
            $show    = Read-Host "  Show closed ports? [y/N]"
            $a = @{ Target=$target; Ports=$ports; TimeoutMs=[int]$timeout }
            if ($show -match '^[Yy]') { $a['ShowClosed']=$true }
            return $a
        }
    }
    [PSCustomObject]@{ Key='2'; FKey=[ConsoleKey]::F2; Category='Exchange'
        Label='Migrate-Calendar    — migrate M365 group calendar to room mailbox'
        Script="$ROOT\scripts\Exchange\Migrate-Calendar.ps1"
        Params={
            $tenantId  = Read-Host "  TenantId (blank = GDAP customer / the tenant you sign in to)"
            $adminUPN  = Read-Host "  AdminUPN (optional)"
            $groupMail = Read-Host "  Source group mail"
            $a = @{ SourceGroupMail=$groupMail }
            if ($tenantId) { $a['TenantId']=$tenantId }
            if ($adminUPN) { $a['AdminUPN']=$adminUPN }
            return $a
        }
    }
    [PSCustomObject]@{ Key='3'; FKey=[ConsoleKey]::F3; Category='Exchange'
        Label='Set-Calendar-rights — grant calendar permissions to a user'
        Script="$ROOT\scripts\Exchange\Set-Calendar-rights.ps1"
        Params={
            $user    = Read-Host "  User (UPN, or name without domain)"
            $mailbox = Read-Host "  Target mailbox (UPN, or name without domain)"
            $rights  = Read-Host "  Access rights (e.g. Reviewer, Editor, Owner)"
            return @{ User=$user; TargetMailbox=$mailbox; AccessRights=$rights }
        }
    }
    [PSCustomObject]@{ Key='4'; FKey=[ConsoleKey]::F4; Category='Testing'
        Label='Test-SMTP           — one-time SMTP connectivity test'
        Script="$ROOT\scripts\SMTP\testsmtp.ps1"
        Params={
            $server = Read-Host "  SMTP server [smtp.office365.com]"
            $from   = Read-Host "  From address"
            $to     = Read-Host "  To address"
            $a = @{}
            if ($server) { $a['SmtpServer']=$server }
            if ($from)   { $a['From']=$from }
            if ($to)     { $a['To']=$to }
            return $a
        }
    }
    [PSCustomObject]@{ Key='5'; FKey=[ConsoleKey]::F5; Category='Testing'
        Label='Test-SMTP (5 min)   — recurring SMTP test every 5 minutes'
        Script="$ROOT\scripts\SMTP\testsmtp_5min.ps1"
        Params={
            $server = Read-Host "  SMTP server [smtp.office365.com]"
            $from   = Read-Host "  From address"
            $to     = Read-Host "  To address"
            $a = @{}
            if ($server) { $a['SmtpServer']=$server }
            if ($from)   { $a['From']=$from }
            if ($to)     { $a['To']=$to }
            return $a
        }
    }
    [PSCustomObject]@{ Key='6'; FKey=[ConsoleKey]::F6; Category='Device'
        Label='Restart-Time-Sync   — force Windows time service sync'
        Script="$ROOT\scripts\Device\Time sync\Restart-Time-Sync.ps1"
        Params={ return @{} }
    }
    [PSCustomObject]@{ Key='7'; FKey=[ConsoleKey]::F7; Category='Device'
        Label='Detect-AudioDevices — list connected audio devices'
        Script="$ROOT\scripts\Device\audio\detect-audiodevices.ps1"
        Params={ return @{} }
    }
    [PSCustomObject]@{ Key='8'; FKey=[ConsoleKey]::F8; Category='Device'
        Label='Disable-InternalMic — disable internal microphone via policy'
        Script="$ROOT\scripts\Device\audio\Disable-internalmic.ps1"
        Params={ return @{} }
    }
    [PSCustomObject]@{ Key='I'; FKey=$null; Category='Device'
        Label='Remove-OemBloatware — remove OEM + generic Store bloatware'
        Script="$ROOT\scripts\Device\Remove-OemBloatware.ps1"
        Params={
            $apply = Read-Host "  Remove apps now (not just preview)? [y/N]"
            $a = @{}
            if ($apply -match '^[Yy]') { $a['Apply'] = $true }
            return $a
        }
    }
    [PSCustomObject]@{ Key='T'; FKey=$null; Category='Device'
        Label='Update-TeamsClient  — update new Teams + meeting add-in when outdated'
        Script="$ROOT\scripts\Device\Update-TeamsClient.ps1"
        Params={
            $apply = Read-Host "  Install the update now (not just check)? [y/N]"
            $a = @{}
            if ($apply -notmatch '^[Yy]') { $a['WhatIf'] = $true }
            else { $a['Confirm'] = $false }   # already answered here, don't ask twice
            return $a
        }
    }
    [PSCustomObject]@{ Key='R'; FKey=$null; Category='Device'
        Label='Repair-AppxStore    — repair AppX packages failing with 0x80070490 (Teams, Outlook, FSLogix)'
        Script="$ROOT\scripts\Device\Repair-AppxPackageStore.ps1"
        Params={
            $names = Read-Host "  Packages [teams,outlook] (e.g. outlook,copilot - * = everything)"
            $hosts = Read-Host "  Session hosts, e.g. lem-avd-4,lem-avd-5 (empty = this machine)"
            $apply = Read-Host "  Repair now (not just diagnose)? [y/N]"
            # teams / outlook / copilot are shorthands the script itself understands.
            $a = @{ Name = if ($names) { @($names -split '[,;]' | ForEach-Object { $_.Trim() }) } else { @('teams', 'outlook') } }
            if ($hosts) { $a['ComputerName'] = @($hosts -split '[,;\s]' | Where-Object { $_ }) }
            if ($apply -notmatch '^[Yy]') { $a['CheckOnly'] = $true }
            else {
                $a['Confirm'] = $false   # already answered here, don't ask twice
                $prov = Read-Host "  Also install the apps for all users (provision)? [y/N]"
                if ($prov -match '^[Yy]') {
                    $a['Provision'] = $true
                    $wg = Read-Host "  Take them from winget instead of Microsoft's installer? [y/N]"
                    if ($wg -match '^[Yy]') { $a['UseWinget'] = $true }
                    $lt = Read-Host "  The very newest build (not only what FSLogix asks for)? [y/N]"
                    if ($lt -match '^[Yy]') { $a['Latest'] = $true }
                    $ro = Read-Host "  Remove every older build afterwards? [y/N]"
                    if ($ro -match '^[Yy]') { $a['RemoveOld'] = $true }
                }
            }
            return $a
        }
    }
    [PSCustomObject]@{ Key='J'; FKey=$null; Category='Device'
        Label='SessionHostImage    — prepare a multi-session image / AVD hosts for Teams, Outlook, Copilot (FSLogix)'
        Script="$ROOT\scripts\RDS\Update-SessionHostImage.ps1"
        Params={
            $hosts = Read-Host "  Session hosts, e.g. avd-0,avd-1,avd-2 (empty = this machine)"
            $apply = Read-Host "  Fix now (not just check)? [y/N]"
            $a = @{}
            if ($hosts) { $a['ComputerName'] = @($hosts -split '[,;\s]' | Where-Object { $_ }) }
            if ($apply -notmatch '^[Yy]') {
                $a['CheckOnly'] = $true
                $cap = Read-Host "  Is this the image VM, about to be captured? [y/N]"
                if ($cap -match '^[Yy]') { $a['ForCapture'] = $true }
            } else {
                $a['Confirm'] = $false   # already answered here, don't ask twice
            }
            return $a
        }
    }
    [PSCustomObject]@{ Key='K'; FKey=$null; Category='Device'
        Label='FSLogix-Shrink      — shrink FSLogix profile disks on a share, or check compaction at sign-out'
        Script="$ROOT\scripts\RDS\Invoke-FSLogixShrink.ps1"
        Params={
            $share = Read-Host "  Profile share, e.g. \\sa.file.core.windows.net\profiles\Profiles (empty = check this host)"
            if (-not $share) { return @{ CheckHost = $true } }
            $a = @{ Path = $share }
            $apply = Read-Host "  Shrink now (not just list the disks)? [y/N]"
            if ($apply -notmatch '^[Yy]') { $a['ReportOnly'] = $true }
            else {
                $min = Read-Host "  Skip disks smaller than GB [5]"
                if ($min) { $a['IgnoreLessThanGB'] = [int]$min }
            }
            return $a
        }
    }
    [PSCustomObject]@{ Key='Y'; FKey=$null; Category='Device'
        Label='M365AppWatchdog     — test Teams, Outlook, Copilot, Snipping Tool, Photos with the IT accounts, repair, report to n8n'
        Script="$ROOT\scripts\RDS\Watch-M365Apps.ps1"
        Params={
            Write-Host '  1  Run one check now (repairs what it finds)'
            Write-Host '  2  Run one check, report only'
            Write-Host '  3  Install the scheduled task on this host'
            Write-Host '  4  Send a test message to n8n'
            Write-Host '  5  Remove the scheduled task'
            $choice = Read-Host '  Choice [2]'
            switch ($choice) {
                '1' { return @{} }
                '3' {
                    $a = @{ Confirm = $false }   # already answered here, don't ask twice
                    $url = Read-Host '  n8n webhook URL (production)'
                    if ($url) { $a['WebhookUrl'] = $url }
                    $token = Read-Host '  Webhook token (X-Watchdog-Token, empty = none)'
                    if ($token) { $a['WebhookToken'] = $token }
                    $accounts = Read-Host '  Accounts to test with [itceadmin]'
                    if ($accounts) { $a['Account'] = @($accounts -split '[,;\s]' | Where-Object { $_ }) }
                    return $a
                }
                '4' { return @{ TestNotification = $true } }
                '5' { return @{ Uninstall = $true; Confirm = $false } }
                default { return @{ NoRepair = $true } }
            }
        }
    }
    [PSCustomObject]@{ Key='Q'; FKey=$null; Category='Device'
        Label='M365AppsLog         — collect what happened with Teams, Outlook, Copilot, Snipping Tool, Photos per user, and what the watchdog did'
        Script="$ROOT\scripts\RDS\Get-M365AppsLog.ps1"
        Params={
            $a = @{}
            $users = Read-Host '  Users (empty = everyone)'
            if ($users) { $a['User'] = @($users -split '[,;\s]' | Where-Object { $_ }) }
            $apps = Read-Host '  Apps: Teams, Outlook, Copilot, SnippingTool, Photos (empty = all)'
            if ($apps) { $a['App'] = @($apps -split '[,;\s]' | Where-Object { $_ }) }
            $hours = Read-Host '  Hours back [24]'
            if ($hours) { $a['Hours'] = [int] $hours }
            return $a
        }
    }
    [PSCustomObject]@{ Key='/'; FKey=$null; Category='Reporting'
        Label='GPOInventory        — export every GPO with links, dates and settings to CSV + HTML, optional RSoP (read only, needs RSAT GPMC)'
        Script="$ROOT\scripts\ActiveDirectory\Export-GPOInventory.ps1"
        Params={
            $a = @{}
            $search = Read-Host '  Search text in GPOs (empty = none)'
            if ($search) { $a['Search'] = $search }
            $pc = Read-Host '  RSoP for server (empty = skip)'
            if ($pc) {
                $a['RsopComputer'] = $pc
                $a['RsopUser'] = Read-Host '  RSoP user (DOMAIN\user)'
            }
            return $a
        }
    }
    [PSCustomObject]@{ Key='*'; FKey=$null; Category='Device'
        Label='OutlookBaselineGPO  — create or update the user GPO with the classic Outlook baseline for session hosts (plan first)'
        Script="$ROOT\scripts\RDS\New-OutlookBaselineGPO.ps1"
        Params={
            $a = @{}
            $name = Read-Host '  GPO name [U - Outlook Baseline]'
            if ($name) { $a['GpoName'] = $name }
            $ou = Read-Host '  Link to OU (DN, empty = do not link)'
            if ($ou) { $a['LinkTo'] = $ou }
            if ((Read-Host '  Mailboxes still on-prem / hybrid? (y/N)') -eq 'y') { $a['KeepScpLookup'] = $true }
            if ((Read-Host '  Plan only (-WhatIf)? (Y/n)') -ne 'n') { $a['WhatIf'] = $true }
            return $a
        }
    }
    [PSCustomObject]@{ Key='-'; FKey=$null; Category='Device'
        Label='OutlookSharedMbx    — why shared mailboxes stop updating in classic Outlook on this session host (read only)'
        Script="$ROOT\scripts\RDS\Test-OutlookSharedMailboxes.ps1"
        Params={
            $a = @{}
            $days = Read-Host '  Days of event log [7]'
            if ($days) { $a['Days'] = [int] $days }
            return $a
        }
    }
    [PSCustomObject]@{ Key='+'; FKey=$null; Category='Device'
        Label='M365AppsHostRepair  — repair and test Teams, Outlook, Photos on this session host in one go, and say whether it needs a restart'
        Script="$ROOT\scripts\RDS\Repair-M365AppsHost.ps1"
        Params={
            Write-Host '  1  Check only - change nothing'
            Write-Host '  2  Repair and test'
            Write-Host '  3  Repair and test, then restart when due and nobody is signed in'
            $choice = Read-Host '  Choice [1]'
            switch ($choice) {
                '2' { return @{ Confirm = $false } }   # already answered here, don't ask twice
                '3' { return @{ Restart = $true; Confirm = $false } }
                default { return @{ CheckOnly = $true } }
            }
        }
    }
    [PSCustomObject]@{ Key='='; FKey=$null; Category='Device'
        Label='M365AppsInstall     — install or update the watchdog on session hosts from this checkout, keeping their settings'
        Script="$ROOT\scripts\RDS\Install-M365AppsWatchdog.ps1"
        Params={
            $a = @{ Confirm = $false }   # answered here, don't ask twice
            $hosts = Read-Host '  Session hosts (empty = this machine)'
            if ($hosts) { $a['ComputerName'] = @($hosts -split '[,;\s]' | Where-Object { $_ }) }
            $url = Read-Host '  n8n webhook URL (empty = keep what each host has)'
            if ($url) {
                $a['WebhookUrl'] = $url
                $token = Read-Host '  Webhook token (empty = keep)'
                if ($token) { $a['WebhookToken'] = $token }
            }
            Write-Host '  Then: 1 nothing   2 check only   3 repair and test   4 repair, test and restart when due'
            switch (Read-Host '  Choice [1]') {
                '2' { $a['Then'] = 'Check' }
                '3' { $a['Then'] = 'Repair' }
                '4' { $a['Then'] = 'Repair'; $a['Restart'] = $true }
            }
            return $a
        }
    }
    [PSCustomObject]@{ Key='V'; FKey=$null; Category='Device'
        Label='Init-TempDisk       — restore the temp disk (D:) and keep the pagefile on it'
        Script="$ROOT\scripts\Device\TempDisk\Init-TempDisk.ps1"
        Params={
            $apply = Read-Host "  Repair it now (not just report)? [y/N]"
            $a = @{}
            if ($apply -notmatch '^[Yy]') { $a['CheckOnly'] = $true }
            else { $a['Confirm'] = $false }   # already answered here, don't ask twice
            return $a
        }
    }
    [PSCustomObject]@{ Key='N'; FKey=$null; Category='Device'; NoWait=$true
        Label='Printers            — install printers from a JSON file, or export them to a zip'
        Action={ Invoke-Submenu -Title 'Device — Printers' -Items $PrinterSubmenu }
    }
    [PSCustomObject]@{ Key='9'; FKey=[ConsoleKey]::F9; Category='Startup'
        Label='Install-Modules     — bootstrap: install all required PS modules'
        Script="$ROOT\scripts\Startup\Install-Modules.ps1"
        Params={ return @{} }
    }
    [PSCustomObject]@{ Key='U'; FKey=$null; Category='Startup'
        Label='Update-Modules      — check/update the required modules (and optionally all others)'
        Script="$ROOT\scripts\Startup\Update-Modules.ps1"
        Params={
            $a = @{}
            $all = Read-Host '  Also update every other installed module? [y/N]'
            if ($all -notmatch '^[Yy]') { $a['RequiredOnly'] = $true }
            $check = Read-Host '  Only check, change nothing? [y/N]'
            if ($check -match '^[Yy]') { $a['CheckOnly'] = $true }
            return $a
        }
    }
    [PSCustomObject]@{ Key='Z'; FKey=$null; Category='Startup'
        Label='Test-RequiredModules — modules scripts load that RequiredModules.psd1 misses'
        Script="$ROOT\scripts\Startup\Test-RequiredModules.ps1"
        Params={ return @{} }
    }
    [PSCustomObject]@{ Key='X'; FKey=$null; Category='Startup'
        Label='Update-ScriptIndex  — rebuild scripts/INDEX.md, the A-Z list of every script'
        Script="$ROOT\scripts\Startup\Update-ScriptIndex.ps1"
        Params={
            $check = Read-Host '  Only check whether the index is stale, change nothing? [y/N]'
            $a = @{}
            if ($check -match '^[Yy]') { $a['Check'] = $true }
            return $a
        }
    }
    [PSCustomObject]@{ Key='M'; FKey=$null; Category='Startup'
        Label='Convert-MarkdownToHtml — build a styled HTML page from a markdown doc (IT Glue)'
        Script="$ROOT\scripts\Startup\Convert-MarkdownToHtml.ps1"
        Params={
            $default = "$ROOT\scripts\Device\Update-TeamsClient-ITGlue.md"
            $path = Read-Host "  Markdown file [$default]"
            if (-not $path) { $path = $default }
            $a = @{ Path = $path }
            $check = Read-Host '  Only check whether the HTML is stale, change nothing? [y/N]'
            if ($check -match '^[Yy]') { $a['Check'] = $true }
            return $a
        }
    }
    [PSCustomObject]@{ Key='L'; FKey=$null; Category='Startup'
        Label='Test-MarkdownLinks  — check every readme link: files and in-page anchors'
        Script="$ROOT\scripts\Startup\Test-MarkdownLinks.ps1"
        Params={ return @{} }
    }
    [PSCustomObject]@{ Key='A'; FKey=[ConsoleKey]::F10; Category='Reporting'
        Label='Licensing-Report    — generate monthly Pax8 + Ingram Excel report'
        Script="$ROOT\scripts\Reporting\Licensing\genereer_rapport.ps1"
        Params={ return @{} }
    }
    [PSCustomObject]@{ Key='P'; FKey=$null; Category='Reporting'
        Label='SharePoint-Perms    — who can reach which site, via which group, at what level'
        Script="$ROOT\scripts\Reporting\Get-SharePointPermissionsReport.ps1"
        Params={
            $site = Read-Host '  One site collection URL (empty = whole tenant)'
            $a = @{}
            if ($site) {
                $a['SiteUrl'] = $site
            } else {
                $tenant = Read-Host '  Tenant URL (https://contoso.sharepoint.com)'
                if (-not $tenant) { Write-Warning 'A tenant URL is required for a tenant-wide run.'; return $null }
                $a['TenantUrl'] = $tenant
            }
            $scope = Read-Host '  Scope [Site/List/Item] [Item]'
            if ($scope -match '^(?i)(site|list|item)$') { $a['Scope'] = $scope }
            $eff = Read-Host '  Also write the per-user effective access CSV? [y/N]'
            if ($eff -match '^[Yy]') { $a['IncludeEffectiveAccess'] = $true }
            $xl = Read-Host '  Also write one Excel workbook with all sheets? [Y/n]'
            if ($xl -notmatch '^[Nn]') { $a['Excel'] = $true }
            return $a
        }
    }
    [PSCustomObject]@{ Key='W'; FKey=$null; Category='SharePoint'
        Label='SharePoint-Revoke    — take one user''s access away, sharing links included'
        Script="$ROOT\scripts\SharePoint\Revoke-SharePointUserAccess.ps1"
        Params={
            $upn = Read-Host '  User to revoke (UPN or e-mail address)'
            if (-not $upn) { Write-Warning 'A user is required.'; return $null }
            $a = @{ UserPrincipalName = $upn }
            $site = Read-Host '  One site collection URL (empty = whole tenant)'
            if ($site) {
                $a['SiteUrl'] = $site
            } else {
                $tenant = Read-Host '  Tenant URL (https://contoso.sharepoint.com)'
                if (-not $tenant) { Write-Warning 'A tenant URL is required for a tenant-wide run.'; return $null }
                $a['TenantUrl'] = $tenant
            }
            $grp = Read-Host '  Also list the Entra groups that grant access? [Y/n]'
            if ($grp -notmatch '^[Nn]') { $a['IncludeGroupAccess'] = $true }
            # Default no: this one reaches past SharePoint into Teams, mailboxes and licences.
            $rmg = Read-Host '  Also REMOVE the user from the Entra groups seen granting access? [y/N]'
            if ($rmg -match '^[Yy]') { $a['RemoveFromEntraGroups'] = $true }
            # Report first, on purpose: -Apply is a deliberate second run against a list you have read.
            $apply = Read-Host '  Actually revoke now? Answering no only reports [y/N]'
            if ($apply -match '^[Yy]') { $a['Apply'] = $true; $a['Confirm'] = $false }
            return $a
        }
    }
    [PSCustomObject]@{ Key='O'; FKey=$null; Category='SharePoint'
        Label='SharePoint-Trace     — where did a file go: renamed, moved, deleted (audit log)'
        Script="$ROOT\scripts\SharePoint\Trace-SharePointFile.ps1"
        Params={
            $what = Read-Host '  File name (wildcards allowed) or full URL of the file'
            if (-not $what) { Write-Warning 'A file name or URL is required.'; return $null }
            $a = if ($what -match '^https?://') { @{ Url = $what } } else { @{ Name = $what } }
            $site = Read-Host '  Only this site or OneDrive URL (empty = whole tenant)'
            if ($site) { $a['SiteUrl'] = $site }
            $from = Read-Host '  From (Brussels time, e.g. 01-09-2026 or 01-09-2026 08:00; empty = last 30 days)'
            if ($from) { $a['StartDate'] = $from }
            $to = Read-Host '  To (empty = now; a date alone includes that whole day)'
            if ($to) { $a['EndDate'] = $to }
            $act = Read-Host '  Also show opens, edits and downloads? Slower [y/N]'
            if ($act -match '^[Yy]') { $a['IncludeActivity'] = $true }
            return $a
        }
    }
    [PSCustomObject]@{ Key='S'; FKey=$null; Category='SharePoint'
        Label='SharePoint-Structure — provision/check metadata, libraries and rights'
        Action={
            $dir = Join-Path $ROOT 'scripts\SharePoint\Provisioning'
            Write-Host ''
            Write-Host '  0  Build it all  — app registration + steps 1-3 + verification' -ForegroundColor White
            Write-Host '  1  Metadata      — term set, site columns, content types' -ForegroundColor Gray
            Write-Host '  2  Libraries     — libraries, channel folders, content types, views, permissions' -ForegroundColor Gray
            Write-Host '  3  Share status  — audit sharing and update the Deelstatus column' -ForegroundColor Gray
            Write-Host '  4  Drift check   — compare the tenant with the config (read only)' -ForegroundColor Gray
            Write-Host '  5  Channel members — put the security group''s people into the private channel' -ForegroundColor Gray
            Write-Host '  6  Cleanup       — remove what was built (reports only unless you confirm)' -ForegroundColor DarkYellow
            Write-Host ''
            $step   = Read-Host '  Step [0-6]'
            $config = Read-Host '  Config file [Enter = the one filled-in *.config.json]'

            $script = switch ($step) {
                '0'     { 'Install-SharePointStructure.ps1' }
                '1'     { 'New-SharePointMetadata.ps1' }
                '2'     { 'Set-SharePointLibraries.ps1' }
                '3'     { 'Update-SharePointShareStatus.ps1' }
                '4'     { 'Test-SharePointStructure.ps1' }
                '5'     { 'Sync-SharePointChannelMember.ps1' }
                '6'     { 'Remove-SharePointStructure.ps1' }
                default { $null }
            }
            if (-not $script) { Write-Warning 'No such step.'; return }

            $a = @{}
            if ($config) { $a['ConfigPath'] = (Join-Path $dir $config) }

            if ($step -eq '0') {
                # The all-in-one registers its own app, so it asks for nothing here.
                $temp = Read-Host '  Remove the app registration again afterwards? [y/N]'
                if ($temp -match '^[Yy]') { $a['TemporaryApp'] = $true }
            } elseif ($step -eq '5') {
                # Signs in to Graph on its own - no PnP app registration involved.
                $prune = Read-Host '  Also remove people the groups no longer list? [y/N]'
                if ($prune -match '^[Yy]') { $a['Prune'] = $true }
            } elseif ($step -eq '6') {
                # Reports unless -Apply, so the question here is the one that matters.
                $a['Interactive'] = $true
                $client = Read-Host '  ClientId of the PnP app registration [Enter = pnp.appid.json]'
                if ($client) { $a['ClientId'] = $client }
                Write-Host ''
                Write-Host '  Without confirmation this only reports what it would remove.' -ForegroundColor DarkGray
                $go = Read-Host '  Actually remove? [y/N]'
                if ($go -match '^[Yy]') {
                    $a['Apply'] = $true
                    $files = Read-Host '  Also remove libraries that still hold files? [y/N]'
                    if ($files -match '^[Yy]') { $a['IncludeContent'] = $true }
                    $team = Read-Host '  Also remove the Team itself, with all its files? [y/N]'
                    if ($team -match '^[Yy]') { $a['Scope'] = @('All', 'Team') }
                }
            } else {
                $a['Interactive'] = $true
                $client = Read-Host '  ClientId of the PnP app registration [Enter = pnp.appid.json]'
                if ($client) { $a['ClientId'] = $client }
            }

            # The drift check never writes, so it is the one step that skips the question.
            if ($step -notin @('4', '6')) {
                $apply = Read-Host '  Apply the changes now (not just -WhatIf)? [y/N]'
                if ($apply -notmatch '^[Yy]') { $a['WhatIf'] = $true }
            }

            & (Join-Path $dir $script) @a
        }
    }
    [PSCustomObject]@{ Key='F'; FKey=$null; Category='Startup'
        Label='Enable-LauncherStartup — run launcher at Windows sign-in'
        Action={
            Set-StartupLauncher -Enable $true
        }
    }
    [PSCustomObject]@{ Key='G'; FKey=$null; Category='Startup'
        Label='Disable-LauncherStartup — remove launcher from Windows startup'
        Action={
            Set-StartupLauncher -Enable $false
        }
    }
    # ── M365 management (via functies.ps1, lazy-loaded on first use) ──────────
    [PSCustomObject]@{ Key='B'; FKey=$null; Category='M365'
        Label='Connect-Tenant      — select customer tenant'
        Action={
            if (-not (Import-Functies)) { return }
            $domain = Read-Host "  Customer domain (e.g. contoso.com)"
            Connect-Tenant -Domain $domain
        }
    }
    [PSCustomObject]@{ Key='H'; FKey=$null; Category='M365'
        Label='Test-GdapConnection — validate delegated GDAP for a customer tenant'
        Action={
            if (-not (Import-Functies)) { return }
            $domain = Read-Host "  Customer domain (optional, blank uses current/default)"
            if ($domain) { Test-GdapConnection -Domain $domain }
            else { Test-GdapConnection }
        }
    }
    [PSCustomObject]@{ Key='C'; FKey=$null; Category='M365'; NoWait=$true
        Label='Exchange Online      — mailbox management'
        Action={
            if (-not (Import-Functies)) { return }
            Invoke-Submenu -Title 'M365 — Exchange Online' -Items $ExchangeSubmenu
        }
    }
    [PSCustomObject]@{ Key='D'; FKey=$null; Category='M365'; NoWait=$true
        Label='Entra ID / Graph    — user and tenant management'
        Action={
            if (-not (Import-Functies)) { return }
            Invoke-Submenu -Title 'M365 — Entra ID / Graph' -Items $EntraSubmenu
        }
    }
    [PSCustomObject]@{ Key='E'; FKey=$null; Category='M365'; NoWait=$true
        Label='MSP Admin           — MSP admin account management'
        Action={
            if (-not (Import-Functies)) { return }
            Invoke-Submenu -Title 'M365 — MSP Admin' -Items $MspSubmenu
        }
    }
)

# ── Display main menu ─────────────────────────────────────────────────────────
# NOTE: Named Show-MainMenu to avoid conflict with Show-Menu in functies.ps1
function Show-MainMenu {
    Clear-Host
    Write-Host ""
    Write-Host "  ================================================" -ForegroundColor Cyan
    Write-Host "   M365-Scripts — Launcher" -ForegroundColor Cyan
    Write-Host "  ================================================" -ForegroundColor Cyan
    Write-Host ""

    $currentCategory = ""
    foreach ($item in $menu) {
        if ($item.Category -ne $currentCategory) {
            if ($currentCategory -ne "") { Write-Host "" }
            Write-Host "  $($item.Category.ToUpper())" -ForegroundColor DarkGray
            $currentCategory = $item.Category
        }
        if ($item.FKey) {
            $fNum     = [int]$item.FKey - [int][ConsoleKey]::F1 + 1
            $keyLabel = "[$($item.Key)] / [F$fNum]"
        } else {
            $keyLabel = "[$($item.Key)]"
        }
        Write-Host ("  {0,-22} {1}" -f $keyLabel, $item.Label)
    }

    Write-Host ""
    Write-Host "  [0] / [Esc]  Exit"
    Write-Host ""
    Write-Host "  ================================================" -ForegroundColor Cyan
    Write-Host ""
    Write-Host "  Press a key to launch:" -ForegroundColor Yellow
}

# ── Run a menu item ───────────────────────────────────────────────────────────
function Invoke-MenuItem {
    param([PSCustomObject] $item)

    $isSubmenu = $item.PSObject.Properties['NoWait'] -and $item.NoWait

    # Action-based item (M365 functions / submenus)
    if ($item.PSObject.Properties['Action'] -and $item.Action) {
        if (-not $isSubmenu) {
            Clear-Host
            Write-Host ""
            Write-Host "  ── $($item.Category) / $($item.Label.Split('—')[0].Trim()) ──" -ForegroundColor Cyan
            Write-Host ""
        }
        try {
            & $item.Action
        } catch {
            Write-Host ""
            Write-Host "  [ERROR] $($_.Exception.Message)" -ForegroundColor Red
        }
        if (-not $isSubmenu) {
            Write-Host ""
            Write-Host "  Press any key to return to the menu..." -ForegroundColor DarkGray
            $null = [Console]::ReadKey($true)
        }
        return
    }

    # Script-based item
    if (-not (Test-Path $item.Script)) {
        Write-Host ""
        Write-Host "  [ERROR] Script not found: $($item.Script)" -ForegroundColor Red
        Write-Host "  Press any key to return..."
        $null = [Console]::ReadKey($true)
        return
    }

    Clear-Host
    Write-Host ""
    Write-Host "  ── $($item.Category) / $($item.Label.Split('—')[0].Trim()) ──" -ForegroundColor Cyan
    Write-Host ""

    $params = & $item.Params

    Write-Host ""
    Write-Host "  Running..." -ForegroundColor DarkGray
    Write-Host ""

    if ($params.Count -gt 0) {
        & $item.Script @params
    } else {
        & $item.Script
    }

    Write-Host ""
    Write-Host "  Press any key to return to the menu..." -ForegroundColor DarkGray
    $null = [Console]::ReadKey($true)
}

# ── Main loop ─────────────────────────────────────────────────────────────────
while ($true) {
    Show-MainMenu

    $keyInfo = [Console]::ReadKey($true)
    $char    = $keyInfo.Key

    if ($keyInfo.KeyChar -eq '0' -or $char -eq [ConsoleKey]::Escape) {
        Clear-Host
        break
    }

    $selected = $menu | Where-Object {
        $_.Key -eq $keyInfo.KeyChar.ToString().ToUpper() -or
        ($_.FKey -and $_.FKey -eq $char)
    } | Select-Object -First 1

    if ($selected) {
        Invoke-MenuItem -item $selected
    }
}
