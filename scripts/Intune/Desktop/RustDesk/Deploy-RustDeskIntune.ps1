#Requires -Version 7.0
<#
.SYNOPSIS
    Zet RustDesk met een eigen server als verplichte Win32-app in Intune; elk apparaat levert zijn
    RustDesk-ID en een eigen willekeurig wachtwoord versleuteld af.

.DESCRIPTION
      1. Downloadt de x64-MSI van RustDesk van GitHub, vergelijkt hem met de SHA-256 die GitHub bij
         de release geeft en controleert de Authenticode-handtekening.
      2. Pakt de MSI, Install-/Uninstall-RustDesk-Intune.ps1 en het configuratiebestand in tot een
         .intunewin.
      3. Maakt de Intune-app aan en wijst hem als Required toe aan de opgegeven Entra-groep, of
         werkt een bestaande app bij als de RustDesk-versie, de scripts of de configuratie wijzigden.
         De toewijzing blijft dan staan; elk apparaat krijgt een nieuw wachtwoord en meldt dat.

    Aanmelden, de tijdelijke App Registration en de omweg voor de fout in de module
    IntuneWin32App 1.5.0 zijn gelijk aan ../ClaudeDesktop/Deploy-ClaudeDesktopIntune.ps1; zie de
    readme daar voor de achtergrond.

    Het configuratiebestand bevat een token en hoort niet in git. Het gaat wel mee in het pakket: een
    lokale beheerder van een apparaat kan het lezen. Met het token kun je alleen iets afleveren,
    niets opvragen.

.PARAMETER AssignmentGroupName
    Displaynaam van een bestaande Entra ID-groep; alleen gebruikt bij de eerste aanmaak.

.PARAMETER ConfigPath
    JSON-bestand met Server, ServerKey, ReportUrl, ReportToken, ReportKeyModulus, ReportKeyExponent.

.PARAMETER RustDeskVersion
    Versie van RustDesk (standaard: de nieuwste release op GitHub).

.PARAMETER WorkingDirectory
    Werkmap; de submap Source wordt voor en na elke run geleegd. Standaard: C:\Temp\RustDeskDeploy.

.PARAMETER AppDisplayName
    Naam van de app in Intune, ook gebruikt om hem bij een volgende run terug te vinden.

.PARAMETER MinimumSupportedWindowsRelease
    Requirement rule: minimale Windows-release.

.PARAMETER TenantId
    Tenant-ID of domein. Standaard de GDAP-klanttenant ($global:cid), anders je aanmeldtenant.

.PARAMETER ClientId
    Optioneel: eigen permanente App Registration voor app-only, met -CertificateThumbprint.

.PARAMETER CertificateThumbprint
    Vingerafdruk van het certificaat voor -ClientId.

.PARAMETER AppOnly
    App-only met ClientId en CertificateThumbprint uit graph.appid.json.

.PARAMETER IntuneWinAppUtilPath
    Pad naar een al aanwezige IntuneWinAppUtil.exe.

.PARAMETER PackageOnly
    Alleen het .intunewin-bestand bouwen, niets in Intune wijzigen (om met de hand te uploaden).

.PARAMETER Force
    Sla de bevestiging over.

.EXAMPLE
    .\Deploy-RustDeskIntune.ps1 -AssignmentGroupName "SG-Apps-RustDesk-Pilot" -ConfigPath C:\Beheer\rustdesk.config.json
#>

[CmdletBinding()]
param(
    [string]$AssignmentGroupName,

    [Parameter(Mandatory = $true)]
    [string]$ConfigPath,

    [string]$RustDeskVersion,

    [string]$WorkingDirectory = 'C:\Temp\RustDeskDeploy',

    [string]$AppDisplayName = 'RustDesk (backup remote support)',

    [string]$MinimumSupportedWindowsRelease = 'W10_21H2',

    [string]$TenantId,

    [string]$ClientId,

    [string]$CertificateThumbprint,

    [switch]$AppOnly,

    [string]$IntuneWinAppUtilPath,

    [switch]$PackageOnly,

    [switch]$Force
)

if (-not $PackageOnly -and -not $AssignmentGroupName) { throw 'Geef -AssignmentGroupName op (of gebruik -PackageOnly).' }

. (Join-Path $PSScriptRoot '..\..\..\Startup\Connect-M365.ps1')

# ── Cleanup tracking ─────────────────────────────────────────────────────────
$script:TempAppObjectId  = $null
$script:Graph            = $null

# ── Cultuur tijdelijk op invariant zetten ────────────────────────────────────
# De IntuneWin32App-module heeft een bekende, nog niet gemergede bug (upstream issue #210):
# de token-vervaldatum wordt met .ToString()/.Parse() weggeschreven en teruggelezen zonder
# expliciete cultuur op te geven. Op een systeem met dd/MM/jjjj-notatie (zoals nl-NL) crasht
# dat zodra de module de datum terugleest ("was not recognized as a valid DateTime"), wat
# elke retry na de eerste laat mislukken op een heel andere fout dan de eigenlijke Graph-fout.
# Invariant culture (M/d/jjjj) is intern consistent, dus dit voorkomt de crash zonder dat de
# module zelf gepatcht hoeft te worden.
$script:OriginalCulture   = [System.Threading.Thread]::CurrentThread.CurrentCulture
$script:OriginalUICulture = [System.Threading.Thread]::CurrentThread.CurrentUICulture
[System.Threading.Thread]::CurrentThread.CurrentCulture   = [System.Globalization.CultureInfo]::InvariantCulture
[System.Threading.Thread]::CurrentThread.CurrentUICulture = [System.Globalization.CultureInfo]::InvariantCulture

function Write-Step {
    param([string]$Message, [ConsoleColor]$ForegroundColor = 'Cyan')
    Write-Host ("`n==> {0}" -f $Message) -ForegroundColor $ForegroundColor
}

function Write-Info {
    param([string]$Message, [ConsoleColor]$ForegroundColor = 'DarkGray')
    Write-Host ("    {0}" -f $Message) -ForegroundColor $ForegroundColor
}

function Confirm-Action {
    param([Parameter(Mandatory = $true)][string]$Message)
    if ($Force) { return $true }
    Write-Host ""
    Write-Host "    $Message" -ForegroundColor Yellow
    $response = Read-Host "    Typ JA om door te gaan"
    return ($response -eq 'JA')
}

function Get-ScriptsHashHex {
    # SHA256 over de scripts en de configuratie, zodat een wijziging daarin ook zonder nieuwe
    # RustDesk-versie als "inhoud gewijzigd" telt.
    param([Parameter(Mandatory = $true)][string[]]$Paths)
    $sha256 = [System.Security.Cryptography.SHA256]::Create()
    try {
        $combined = ($Paths | ForEach-Object { Get-Content -Path $_ -Raw }) -join "`n---`n"
        $bytes = [System.Text.Encoding]::UTF8.GetBytes($combined)
        $hash  = $sha256.ComputeHash($bytes)
        return ([System.BitConverter]::ToString($hash) -replace '-', '').ToLowerInvariant().Substring(0, 12)
    } finally {
        $sha256.Dispose()
    }
}

function Set-Win32AppArchitectureRequirement {
    # Werkt om een bevestigde bug in IntuneWin32App-module 1.5.0 heen: Set-IntuneWin32App.ps1
    # (de UPDATE-cmdlet) eist ten onrechte een '@odata.type'-property op de basis -RequirementRule
    # (architecture + minimumSupportedWindowsRelease zijn platte win32LobApp-properties, geen
    # polymorf lid van de 'rules'-collectie — zie Microsoft Graph win32LobApp-documentatie:
    # https://learn.microsoft.com/en-us/graph/api/resources/intune-apps-win32lobapp — dus die
    # @odata.type hoort daar sowieso niet bij). New-IntuneWin32AppRequirementRule zet 'm nooit,
    # dus deze check slaat ALTIJD aan. Erger nog: de "break" die daarop volgt zit niet in een
    # loop/switch, dus breekt — empirisch geverifieerd — de HELE Process-block van
    # Set-IntuneWin32App af, ruim vóór de eigenlijke Graph-PATCH-call verderop in die functie.
    # Zolang -RequirementRule aan Set-IntuneWin32App werd meegegeven, werd dus NOOIT iets van die
    # aanroep (Notes, AppVersion, DetectionRule, Icon, CompanyPortalFeaturedApp) daadwerkelijk
    # naar Intune weggeschreven. Add-IntuneWin32App (eerste aanmaak) heeft dit euvel niet — die
    # gebruikt een andere, correcte interne bodyconstructie zonder @odata.type-eis — dus alleen
    # de update-route heeft deze losse PATCH nodig, rechtstreeks via de sessie die
    # Connect-MSIntuneGraph al opzette ($Global:AuthenticationHeader).
    param(
        [Parameter(Mandatory = $true)][string]$AppId,
        [Parameter(Mandatory = $true)][System.Collections.IDictionary]$RequirementRule
    )
    if (-not $Global:AuthenticationHeader) {
        throw "Geen actieve Intune Graph-sessie (Global:AuthenticationHeader ontbreekt) — Connect-MSIntuneGraph moet al zijn uitgevoerd."
    }
    # Alleen allowedArchitectures (+ @odata.type) meesturen — niet ook het oudere
    # applicableArchitectures. Per de Graph-documentatie zet de API applicableArchitectures
    # automatisch op "none" zodra allowedArchitectures een waarde krijgt; beide velden zelf
    # expliciet meesturen in dezelfde PATCH is een aannemelijke oorzaak van een 400 Bad Request
    # (twee elkaar deels overlappende architecture-properties tegelijk zetten).
    $body = @{
        '@odata.type'                    = '#microsoft.graph.win32LobApp'
        allowedArchitectures             = $RequirementRule['allowedArchitectures']
        minimumSupportedWindowsRelease   = $RequirementRule['minimumSupportedWindowsRelease']
    } | ConvertTo-Json -Depth 5

    try {
        Invoke-RestMethod -Method Patch `
            -Uri "https://graph.microsoft.com/v1.0/deviceAppManagement/mobileApps/$AppId" `
            -Headers $Global:AuthenticationHeader -Body $body -ContentType 'application/json' -ErrorAction Stop | Out-Null
    } catch {
        # De blote exceptionmessage van Invoke-RestMethod op PS5.1 is alleen "Response status code
        # does not indicate success: 400 (Bad Request)" — zonder de echte Graph error.code/message
        # uit de response body. Die er expliciet bij pakken, anders is dit niet te diagnosticeren.
        # PowerShell 7 zet de response body in ErrorDetails; de StreamReader-route hieronder is
        # die van Windows PowerShell 5.1 en vindt op PS7 niets (HttpResponseMessage).
        $graphErrorDetail = $_.ErrorDetails.Message
        try {
            if (-not $graphErrorDetail -and $_.Exception.Response -and $_.Exception.Response.PSObject.Methods['GetResponseStream']) {
                $streamReader = New-Object System.IO.StreamReader($_.Exception.Response.GetResponseStream())
                try {
                    $streamReader.BaseStream.Position = 0
                    $responseBody = $streamReader.ReadToEnd()
                    $graphErrorDetail = $responseBody
                } finally {
                    $streamReader.Dispose()
                }
            }
        } catch {}

        if ($graphErrorDetail) {
            throw "Graph PATCH van architecture requirement mislukt: $graphErrorDetail"
        } else {
            throw
        }
    }
}

function New-TempAppRegistration {
    # Zelfde patroon als Remove-SharePointFileVersionsByDate.ps1: een kortlevende App
    # Registration + service principal, met alleen het app-only Graph-recht dat nodig is voor
    # deze run (hier: DeviceManagementApps.ReadWrite.All voor de IntuneWin32App-module).
    param(
        [Parameter(Mandatory = $true)][string]$AppName,
        [Parameter(Mandatory = $true)][string]$UsedTenantId
    )

    Write-Info "Tijdelijke App Registration '$AppName' aanmaken..." -ForegroundColor Cyan
    $app = New-MgApplication -DisplayName $AppName -ErrorAction Stop
    $sp  = New-MgServicePrincipal -AppId $app.AppId -ErrorAction Stop

    $graphSp = Get-MgServicePrincipal -Filter "appId eq '00000003-0000-0000-c000-000000000000'" -ErrorAction Stop
    $appRole = $graphSp.AppRoles | Where-Object { $_.Value -eq 'DeviceManagementApps.ReadWrite.All' }
    if (-not $appRole) {
        throw "Kon Graph app role 'DeviceManagementApps.ReadWrite.All' niet vinden."
    }
    New-MgServicePrincipalAppRoleAssignment `
        -ServicePrincipalId $sp.Id `
        -PrincipalId        $sp.Id `
        -ResourceId         $graphSp.Id `
        -AppRoleId          $appRole.Id `
        -ErrorAction Stop | Out-Null
    Write-Info "[OK]   DeviceManagementApps.ReadWrite.All toegekend."

    # 1-daags secret: deze run is kort, de tijdelijke app (incl. secret) wordt aan het einde
    # van de run verwijderd door Remove-TempApp. Kortere levensduur = kleinere blootstelling
    # als opruimen om wat voor reden ooit niet lukt.
    $secret = Add-MgApplicationPassword `
        -ApplicationId      $app.Id `
        -PasswordCredential @{ displayName = 'temp'; endDateTime = (Get-Date).AddDays(1) } `
        -ErrorAction Stop

    return [PSCustomObject]@{
        AppObjectId  = $app.Id
        AppId        = $app.AppId
        ClientSecret = $secret.SecretText
    }
}

function Remove-TempApp {
    param([string]$ObjectId)
    if (-not $ObjectId) { return }
    Write-Info "Tijdelijke App Registration verwijderen..."
    try {
        Remove-MgApplication -ApplicationId $ObjectId -ErrorAction Stop
        Write-Info "[OK]   Tijdelijke App Registration verwijderd."
    } catch {
        Write-Host "    [WARN] Kon tijdelijke App Registration niet verwijderen (Object ID: $ObjectId)." -ForegroundColor Yellow
        Write-Host "    [WARN] Verwijder deze handmatig in Entra ID > App registrations." -ForegroundColor Yellow
    }
}

function Get-ClientCertificate {
    # Connect-MSIntuneGraph wil een X509Certificate2-object (-ClientCert), geen vingerafdruk.
    param([Parameter(Mandatory = $true)][string]$Thumbprint)
    foreach ($store in 'Cert:\CurrentUser\My', 'Cert:\LocalMachine\My') {
        $cert = Get-Item -Path (Join-Path $store $Thumbprint) -ErrorAction SilentlyContinue
        if ($cert -and $cert.HasPrivateKey) { return $cert }
    }
    throw "Certificaat $Thumbprint met privésleutel niet gevonden in CurrentUser\My of LocalMachine\My."
}

# ── Voorbereiding ─────────────────────────────────────────────────────────────
$modules = @('IntuneWin32App')
if (-not $PackageOnly) { $modules += 'Microsoft.Graph.Authentication', 'Microsoft.Graph.Applications', 'Microsoft.Graph.Groups' }
$missingModules = @($modules | Where-Object { -not (Get-Module -ListAvailable -Name $_) })
if ($missingModules.Count -gt 0) {
    Write-Host "  [ERROR] Ontbrekende module(s): $($missingModules -join ', ')" -ForegroundColor Red
    Write-Host "  Installeer met: .\scripts\Startup\Install-Modules.ps1" -ForegroundColor Yellow
    exit 1
}

$sourceDir = Join-Path $WorkingDirectory 'Source'
$outputDir = Join-Path $WorkingDirectory 'Output'
if (Test-Path $sourceDir) { Remove-Item -Path $sourceDir -Recurse -Force }
New-Item -ItemType Directory -Path $sourceDir, $outputDir -Force | Out-Null

try {
    $config = Get-Content -Path $ConfigPath -Raw | ConvertFrom-Json
    foreach ($name in 'Server', 'ServerKey', 'ReportUrl', 'ReportToken', 'ReportKeyModulus', 'ReportKeyExponent') {
        if (-not $config.$name) { throw "'$name' ontbreekt in $ConfigPath." }
    }

    # ── RustDesk-MSI ─────────────────────────────────────────────────────────
    Write-Step 'RustDesk-MSI downloaden'
    $releasePath = if ($RustDeskVersion) { "tags/$RustDeskVersion" } else { 'latest' }
    $release = Invoke-RestMethod -Uri "https://api.github.com/repos/rustdesk/rustdesk/releases/$releasePath" -ErrorAction Stop
    $newVersion = $release.tag_name
    $asset = $release.assets | Where-Object { $_.name -eq "rustdesk-$newVersion-x86_64.msi" }
    if (-not $asset -or $asset.digest -notmatch '^sha256:[0-9a-f]{64}$') { throw "Geen x64-MSI met SHA-256 in release $newVersion." }
    $msiPath = Join-Path $sourceDir 'rustdesk.msi'
    Invoke-WebRequest -Uri $asset.browser_download_url -OutFile $msiPath -ErrorAction Stop
    if ((Get-FileHash -Path $msiPath -Algorithm SHA256).Hash -ne $asset.digest.Substring(7)) { throw 'De SHA-256 van de MSI klopt niet.' }
    $signature = Get-AuthenticodeSignature -FilePath $msiPath
    if ($signature.Status -ne 'Valid') { throw "De handtekening van de MSI is niet geldig: $($signature.Status)." }
    Write-Info "[OK]   RustDesk $newVersion, getekend door $($signature.SignerCertificate.Subject)"

    # ── Pakket bouwen ────────────────────────────────────────────────────────
    Write-Step 'Package bouwen (.intunewin)'
    $installScript = Join-Path $PSScriptRoot 'Install-RustDesk-Intune.ps1'
    $uninstallScript = Join-Path $PSScriptRoot 'Uninstall-RustDesk-Intune.ps1'
    $detectScriptPath = Join-Path $PSScriptRoot 'Detect-RustDesk-Intune.ps1'
    Copy-Item -Path $installScript, $uninstallScript -Destination $sourceDir -Force
    Copy-Item -Path $ConfigPath -Destination (Join-Path $sourceDir 'rustdesk.config.json') -Force
    $newScriptsHash = Get-ScriptsHashHex -Paths @($installScript, $uninstallScript, $detectScriptPath, $ConfigPath)
    $packageParams = @{ SourceFolder = $sourceDir; SetupFile = 'Install-RustDesk-Intune.ps1'; OutputFolder = $outputDir; Force = $true }
    if ($IntuneWinAppUtilPath) { $packageParams['IntuneWinAppUtilPath'] = $IntuneWinAppUtilPath }
    $intuneWinFile = (New-IntuneWin32AppPackage @packageParams -ErrorAction Stop).Path
    if (-not $intuneWinFile -or -not (Test-Path $intuneWinFile)) { throw 'New-IntuneWin32AppPackage leverde geen .intunewin op.' }
    Write-Info "[OK]   Package gebouwd: $intuneWinFile"
    if ($PackageOnly) {
        Write-Info 'Alleen gebouwd (-PackageOnly); Intune is niet gewijzigd.' -ForegroundColor Green
        return
    }

    # ── Microsoft Graph ──────────────────────────────────────────────────────
    if ($AppOnly -and -not $ClientId) {
        try {
            $reg = Get-M365AppRegistration -TenantId (Resolve-M365TenantId -TenantId $TenantId)
        } catch {
            throw
        }
        $ClientId = $reg.ClientId
        $CertificateThumbprint = $reg.CertificateThumbprint
        if (-not $TenantId) { $TenantId = $reg.Tenant }
    }
    $useAppOnly = [bool]$ClientId
    if ($useAppOnly -and -not $CertificateThumbprint) {
        throw "-ClientId vereist -CertificateThumbprint (Connect-MSIntuneGraph krijgt hetzelfde certificaat)."
    }
    Write-Step "Verbinden met Microsoft Graph ($(if ($useAppOnly) { 'app-only' } else { 'delegated' }))"
    if (-not $useAppOnly) {
        Write-Info "Vereiste rol: Global Administrator, of Application Administrator + een rol die app-rechten mag consenten." -ForegroundColor Yellow
    }
    try {
        $graphScopes = if ($useAppOnly) { @() } else { @('Application.ReadWrite.All', 'AppRoleAssignment.ReadWrite.All', 'Group.Read.All') }
        $script:Graph = Connect-M365Graph -Scopes $graphScopes -TenantId $TenantId -ClientId $ClientId -CertificateThumbprint $CertificateThumbprint
        Write-Info "[OK]   Verbonden ($($script:Graph.AuthType), tenant $($script:Graph.TenantId))."
    } catch {
        throw "Verbinden met Microsoft Graph mislukt: $($_.Exception.Message)"
    }

    $effectiveTenantId = $script:Graph.TenantId
    if (-not $effectiveTenantId) {
        throw "Kon tenant ID niet bepalen. Geef -TenantId op."
    }

    # ── Doelgroep opzoeken (alleen nodig bij eerste aanmaak, maar we falen liever nu snel dan
    #    pas nadat de tijdelijke App Registration en de Intune-app al zijn aangemaakt) ──
    Write-Step "Toewijzingsgroep opzoeken"
    $escapedGroupName = $AssignmentGroupName.Replace("'", "''")
    $groups = @(Get-MgGroup -Filter "displayName eq '$escapedGroupName'" -ErrorAction Stop)
    if ($groups.Count -eq 0) {
        throw "Entra-groep '$AssignmentGroupName' niet gevonden."
    } elseif ($groups.Count -gt 1) {
        throw "Meerdere Entra-groepen met de naam '$AssignmentGroupName' gevonden — gebruik een unieke naam."
    }
    $assignmentGroup = $groups[0]
    Write-Info "[OK]   Groep gevonden: $($assignmentGroup.DisplayName) ($($assignmentGroup.Id))"

    # ── Tijdelijke App Registration ──────────────────────────────────────────
    # Connect-MSIntuneGraph haalt een eigen token op en kan de Graph PowerShell-sessie niet
    # gebruiken. Delegated krijgt de module daarom een kortlevende tijdelijke app; app-only
    # krijgt ze het certificaat van -ClientId.
    if ($useAppOnly) {
        $intuneConnect = @{ TenantID = $effectiveTenantId; ClientID = $ClientId; ClientCert = (Get-ClientCertificate -Thumbprint $CertificateThumbprint) }
    } else {
        Write-Step "Tijdelijke App Registration aanmaken (DeviceManagementApps.ReadWrite.All)"
        $ts = Get-Date -Format 'yyyyMMdd_HHmmss'
        $tempApp = New-TempAppRegistration -AppName "RustDeskDeploy-Temp-$ts" -UsedTenantId $effectiveTenantId
        $script:TempAppObjectId = $tempApp.AppObjectId
        $intuneConnect = @{ TenantID = $effectiveTenantId; ClientID = $tempApp.AppId; ClientSecret = $tempApp.ClientSecret }
    }

    # ── Verbinden met Intune Graph via de tijdelijke app (met propagatie-retry) ─────────────
    Write-Step "Verbinden met Intune (IntuneWin32App, app-only$(if (-not $useAppOnly) { ' via tijdelijke App Registration' }))"
    # Connect-MSIntuneGraph meldt een mislukte token-aanvraag (bv. AADSTS7000215 doordat het
    # secret van de zojuist aangemaakte app nog niet is gerepliceerd) via Write-Warning, niet
    # via een terminating error — -ErrorAction Stop op zichzelf vangt dat dus niet af. Door
    # -WarningAction Stop mee te geven wordt zo'n waarschuwing wél een exception die de retry-
    # lus kan opvangen. Een echte vervolgcall (Get-IntuneWin32App) valideert bovendien dat er
    # ook daadwerkelijk een bruikbaar token is, niet alleen dat Connect-MSIntuneGraph zonder
    # fouten doorliep.
    $connected = $false
    $maxAttempts = 12
    $retryDelaySeconds = 10
    for ($i = 1; $i -le $maxAttempts; $i++) {
        try {
            Connect-MSIntuneGraph @intuneConnect -ErrorAction Stop -WarningAction Stop | Out-Null
            Get-IntuneWin32App -ErrorAction Stop -WarningAction Stop | Out-Null
            $connected = $true
            break
        } catch {
            if ($i -lt $maxAttempts) {
                Write-Info "Wachten op propagatie van de tijdelijke App Registration (poging $i/$maxAttempts): $($_.Exception.Message)"
                Start-Sleep -Seconds $retryDelaySeconds
            }
        }
    }
    if (-not $connected) {
        throw "Kon niet verbinden met Intune (na $maxAttempts pogingen)."
    }
    Write-Info "[OK]   Verbonden met Intune."

    # ── App aanmaken of bijwerken ────────────────────────────────────────────
    Write-Step "Intune Win32-app opzoeken: '$AppDisplayName'"
    # -DisplayName zoekt op een deel van de naam: hier alleen een exacte treffer gebruiken
    $existingApps = @(Get-IntuneWin32App -DisplayName $AppDisplayName -ErrorAction SilentlyContinue | Where-Object { $_.displayName -eq $AppDisplayName })
    if ($existingApps.Count -gt 1) { throw "Meerdere apps met de naam '$AppDisplayName' gevonden." }
    $existingApp = $existingApps | Select-Object -First 1
    $state = "RustDeskVersion=$newVersion; ScriptsHash=$newScriptsHash;"
    $notes = "$state LastUpdated=$(Get-Date -Format o); Deployed by Deploy-RustDeskIntune.ps1"
    $detectionRule = New-IntuneWin32AppDetectionRuleScript -ScriptFile $detectScriptPath -EnforceSignatureCheck $false -RunAs32Bit $false
    $requirementRule = New-IntuneWin32AppRequirementRule -Architecture 'x64' -MinimumSupportedWindowsRelease $MinimumSupportedWindowsRelease

    if ($existingApp -and "$($existingApp.notes)".StartsWith($state)) {
        Write-Info "'$AppDisplayName' is al actueel ($newVersion)." -ForegroundColor Green
    }
    elseif ($existingApp) {
        if (-not (Confirm-Action "'$AppDisplayName' (ID $($existingApp.id)) bijwerken naar $newVersion in PRODUCTIE-Intune? Elk apparaat krijgt een nieuw wachtwoord.")) {
            throw 'Afgebroken door gebruiker.'
        }
        Update-IntuneWin32AppPackageFile -ID $existingApp.id -FilePath $intuneWinFile -ErrorAction Stop | Out-Null
        # Zonder -RequirementRule: zie Set-Win32AppArchitectureRequirement
        Set-IntuneWin32App -ID $existingApp.id -AppVersion $newVersion -Notes $notes -DetectionRule $detectionRule -RestartBehavior 'suppress' -ErrorAction Stop | Out-Null
        Set-Win32AppArchitectureRequirement -AppId $existingApp.id -RequirementRule $requirementRule
        Write-Info "[OK]   App bijgewerkt naar $newVersion." -ForegroundColor Green
    }
    else {
        if (-not (Confirm-Action "Nieuwe app '$AppDisplayName' aanmaken in PRODUCTIE-Intune en toewijzen (Required) aan groep '$($assignmentGroup.DisplayName)'?")) {
            throw 'Afgebroken door gebruiker.'
        }
        $powershell = '%SystemRoot%\Sysnative\WindowsPowerShell\v1.0\powershell.exe -ExecutionPolicy Bypass -File'
        $newApp = Add-IntuneWin32App `
            -FilePath             $intuneWinFile `
            -DisplayName          $AppDisplayName `
            -Description          'RustDesk met eigen server, als reserve voor hulp op afstand. Elk apparaat heeft een eigen wachtwoord.' `
            -Publisher            'RustDesk' `
            -AppVersion           $newVersion `
            -Notes                $notes `
            -InstallCommandLine   "$powershell Install-RustDesk-Intune.ps1" `
            -UninstallCommandLine "$powershell Uninstall-RustDesk-Intune.ps1" `
            -InstallExperience    'system' `
            -RestartBehavior      'suppress' `
            -DetectionRule        $detectionRule `
            -RequirementRule      $requirementRule `
            -ErrorAction Stop
        Add-IntuneWin32AppAssignmentGroup -Include -ID $newApp.id -GroupID $assignmentGroup.Id -Intent 'required' -Notification 'hideAll' -ErrorAction Stop | Out-Null
        Write-Info "[OK]   App aangemaakt (ID $($newApp.id)) en toegewezen aan '$($assignmentGroup.DisplayName)'." -ForegroundColor Green
    }
}
catch {
    Write-Host "`n  [ERROR] $($_.Exception.Message)" -ForegroundColor Red
    exit 1
}
finally {
    # De bronmap bevat de configuratie met het token
    Remove-Item -Path $sourceDir -Recurse -Force -ErrorAction SilentlyContinue
    if ($script:TempAppObjectId) { Remove-TempApp -ObjectId $script:TempAppObjectId }
    if ($script:Graph) { Disconnect-M365Graph $script:Graph }
    [System.Threading.Thread]::CurrentThread.CurrentCulture   = $script:OriginalCulture
    [System.Threading.Thread]::CurrentThread.CurrentUICulture = $script:OriginalUICulture
}
exit 0
