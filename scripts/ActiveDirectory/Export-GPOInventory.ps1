#Requires -Version 5.1
#Requires -Modules GroupPolicy
<#
.SYNOPSIS
    Export every GPO in the domain: links, status, dates and the settings inside, to CSV and HTML.

.DESCRIPTION
    Read only. Run on a DC or a machine with RSAT Group Policy.

    Writes to one folder:
      - GPO-Overview.csv   one row per GPO: status, created/modified, WMI filter, where it is linked
                           (OU, enabled, enforced), whether it has user/computer settings, unlinked flag
      - GPO-Settings.csv   one row per setting: Administrative Templates policies (name, state, category),
                           Group Policy Preferences registry items (action, key, value, data), and for
                           every other extension (scripts, drive maps, printers, security, ...) the
                           extension name with the item names it contains
      - AllGPOs.html       the standard GPMC report of every GPO in one file
      - Reports\<GPO>.html one GPMC report per GPO
      - RSoP_<computer>_<user>.html  only with -RsopComputer and -RsopUser: what actually applies to that
                           user on that server (loopback included)

    With -Search the console lists the GPOs whose report contains that text (e.g. a registry value name).

.PARAMETER OutputPath
    Folder for the export. Default .\GPOInventory_<domain>_<timestamp>

.PARAMETER Search
    Text to look for in every GPO report, e.g. 'ExcludeExplicitO365Endpoint'.

.PARAMETER RsopComputer
    Session host to build the resultant set of policy for (with -RsopUser).

.PARAMETER RsopUser
    User (DOMAIN\user) who has signed in on -RsopComputer at least once.

.EXAMPLE
    .\Export-GPOInventory.ps1

.EXAMPLE
    .\Export-GPOInventory.ps1 -Search 'Outlook'

.EXAMPLE
    .\Export-GPOInventory.ps1 -RsopComputer RDS01 -RsopUser 'CONTOSO\jdoe'
#>
[CmdletBinding()]
param(
    [string] $OutputPath,
    [string] $Search,
    [string] $RsopComputer,
    [string] $RsopUser
)

$ErrorActionPreference = 'Stop'
Import-Module GroupPolicy

$domain = $env:USERDNSDOMAIN
if (-not $OutputPath) { $OutputPath = Join-Path (Get-Location) ("GPOInventory_{0}_{1}" -f $domain, (Get-Date -Format 'yyyyMMdd-HHmmss')) }
$reportDir = Join-Path $OutputPath 'Reports'
New-Item -ItemType Directory -Path $reportDir -Force | Out-Null

function Get-SafeName([string] $Name) { ($Name -replace '[\\/:*?"<>|]', '_').Trim() }

function Get-Child([System.Xml.XmlNode] $Node, [string] $Name) {
    # GPMC report XML uses a different namespace per extension; match on local name.
    if ($Node) { $Node.SelectNodes("./*[local-name()='$Name']") }
}

$gpos = @(Get-GPO -All | Sort-Object DisplayName)
Write-Host "$($gpos.Count) GPO(s) in $domain" -ForegroundColor Cyan

$overview = [System.Collections.Generic.List[object]]::new()
$settings = [System.Collections.Generic.List[object]]::new()
$hits     = [System.Collections.Generic.List[string]]::new()
$i = 0

foreach ($gpo in $gpos) {
    $i++
    Write-Progress -Activity 'GPO export' -Status $gpo.DisplayName -PercentComplete ($i / $gpos.Count * 100)

    $xmlText = Get-GPOReport -Guid $gpo.Id -ReportType Xml
    Get-GPOReport -Guid $gpo.Id -ReportType Html -Path (Join-Path $reportDir ((Get-SafeName $gpo.DisplayName) + '.html'))
    if ($Search -and $xmlText -match [regex]::Escape($Search)) { $hits.Add($gpo.DisplayName) }

    [xml] $x = $xmlText
    $root  = $x.DocumentElement
    $links = @(Get-Child $root 'LinksTo' | ForEach-Object {
        $som = (Get-Child $_ 'SOMPath').InnerText
        $en  = (Get-Child $_ 'Enabled').InnerText
        $enf = (Get-Child $_ 'NoOverride').InnerText
        '{0}{1}{2}' -f $som, $(if ($en -ne 'true') { ' [link disabled]' }), $(if ($enf -eq 'true') { ' [enforced]' })
    })

    $sections = @{}
    foreach ($scope in 'Computer', 'User') {
        $sec = Get-Child $root $scope | Select-Object -First 1
        $sections[$scope] = $sec
    }

    $overview.Add([pscustomobject]@{
        Name             = $gpo.DisplayName
        Id               = $gpo.Id
        Status           = $gpo.GpoStatus
        Created          = $gpo.CreationTime
        Modified         = $gpo.ModificationTime
        WmiFilter        = $gpo.WmiFilter.Name
        Linked           = [bool] $links.Count
        Links            = $links -join ' | '
        HasComputerData  = [bool] (Get-Child $sections['Computer'] 'ExtensionData').Count
        HasUserData      = [bool] (Get-Child $sections['User'] 'ExtensionData').Count
        ComputerVersion  = $gpo.Computer.DSVersion
        UserVersion      = $gpo.User.DSVersion
        Owner            = $gpo.Owner
        Description      = $gpo.Description
    })

    foreach ($scope in 'Computer', 'User') {
        foreach ($ed in @(Get-Child $sections[$scope] 'ExtensionData')) {
            $extName = (Get-Child $ed 'Name').InnerText
            $ext     = Get-Child $ed 'Extension' | Select-Object -First 1
            if (-not $ext) { continue }
            $handled = $false

            # Administrative Templates
            foreach ($p in @(Get-Child $ext 'Policy')) {
                $handled = $true
                $settings.Add([pscustomobject]@{
                    Gpo = $gpo.DisplayName; Scope = $scope; Extension = $extName; Kind = 'Policy'
                    Setting = (Get-Child $p 'Name').InnerText; State = (Get-Child $p 'State').InnerText
                    Detail = (Get-Child $p 'Category').InnerText
                })
            }
            # Group Policy Preferences: registry
            foreach ($reg in @($ext.SelectNodes(".//*[local-name()='Registry']"))) {
                $pr = Get-Child $reg 'Properties' | Select-Object -First 1
                if (-not $pr) { continue }
                $handled = $true
                $action = @{ C = 'Create'; R = 'Replace'; U = 'Update'; D = 'Delete' }[$pr.action]
                $settings.Add([pscustomobject]@{
                    Gpo = $gpo.DisplayName; Scope = $scope; Extension = $extName; Kind = 'GPP Registry'
                    Setting = ('{0}\{1}\{2}' -f $pr.hive, $pr.key, $(if ($pr.name) { $pr.name } else { '(Default)' }))
                    State = $action; Detail = ('{0} {1}' -f $pr.type, $pr.value).Trim()
                })
            }
            # Everything else: list the extension and the item names in it
            if (-not $handled) {
                $names = @($ext.SelectNodes(".//*[@name]") | ForEach-Object { $_.GetAttribute('name') } | Where-Object { $_ } | Select-Object -Unique)
                if (-not $names) { $names = @($ext.SelectNodes("./*/*[local-name()='Name']") | ForEach-Object InnerText | Select-Object -Unique) }
                $settings.Add([pscustomobject]@{
                    Gpo = $gpo.DisplayName; Scope = $scope; Extension = $extName; Kind = 'Other'
                    Setting = ($names -join '; '); State = ''; Detail = 'see Reports\' + (Get-SafeName $gpo.DisplayName) + '.html'
                })
            }
        }
    }
}
Write-Progress -Activity 'GPO export' -Completed

$overview | Export-Csv (Join-Path $OutputPath 'GPO-Overview.csv') -NoTypeInformation -Encoding UTF8 -Delimiter ';'
$settings | Export-Csv (Join-Path $OutputPath 'GPO-Settings.csv') -NoTypeInformation -Encoding UTF8 -Delimiter ';'
Get-GPOReport -All -ReportType Html -Path (Join-Path $OutputPath 'AllGPOs.html')

if ($RsopComputer -and $RsopUser) {
    $rsop = Join-Path $OutputPath ("RSoP_{0}_{1}.html" -f $RsopComputer, (Get-SafeName $RsopUser))
    try {
        Get-GPResultantSetOfPolicy -Computer $RsopComputer -User $RsopUser -ReportType Html -Path $rsop | Out-Null
        Write-Host "RSoP: $rsop"
    } catch {
        Write-Warning "RSoP for $RsopUser on $RsopComputer failed: $($_.Exception.Message)"
    }
}

# ---------------- Summary ----------------
Write-Host ''
$overview | Sort-Object Modified -Descending | Format-Table Name, Status, Modified, Linked, Links -AutoSize -Wrap
$unlinked = @($overview | Where-Object { -not $_.Linked })
if ($unlinked) { Write-Host ("Not linked anywhere: {0}" -f ($unlinked.Name -join ', ')) -ForegroundColor Yellow }
if ($Search) {
    if ($hits.Count) { Write-Host ("'{0}' found in: {1}" -f $Search, ($hits -join ', ')) -ForegroundColor Green }
    else { Write-Host "'$Search' not found in any GPO." -ForegroundColor Yellow }
}
Write-Host "`nExport: $OutputPath" -ForegroundColor Cyan
