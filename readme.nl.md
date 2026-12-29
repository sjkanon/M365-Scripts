[English](readme.md) · **Nederlands** · [Français](readme.fr.md)

# M365-Scripts

> Een verzameling PowerShell-scripts en M365-beheertools voor MSP-engineers, onderhouden door Sjoerd Kanon.

---

## Inhoud

- [Mappen](#mappen)
- [Aan de slag](#aan-de-slag)
- [Een script vinden](#een-script-vinden)
- [Snelstarter](#snelstarter)
- [Vereisten](#vereisten)
- [Menu](#menu)
- [Scriptcategorieën](#scriptcategorieën)
  - [M365-beheer](#️-m365-beheer)
  - [Exchange](#-exchange)
  - [Entra ID / Graph](#-entra-id--graph)
  - [Intune en Autopilot](#-intune-en-autopilot)
  - [SharePoint en OneDrive](#-sharepoint-en-onedrive)
  - [Testen en diagnose](#-testen-en-diagnose)
  - [Rapportage](#-rapportage)
  - [Infrastructuur en apparaten](#️-infrastructuur-en-apparaten)
  - [Eigen tools](#-eigen-tools)
  - [Azure-infrastructuur](#️-azure-infrastructuur)
  - [Herschreven legacy-toolkits](#️-herschreven-legacy-toolkits)
- [Repositorystructuur](#repositorystructuur)
- [Bijdragen](#bijdragen)
- [Versiegeschiedenis](#versiegeschiedenis)

---

## Mappen

Elke workload heeft een eigen map onder [`scripts/`](scripts/readme.nl.md), en elke map heeft een readme: waar elk script voor dient, de parameters, voorbeelden en opmerkingen. Begin hier en klik door; bovenaan elke readme staat een kruimelpad om weer omhoog te gaan.

| Map | Omschrijving |
|--------|-------------|
| [`ActiveDirectory/`](scripts/ActiveDirectory/readme.nl.md) | Monitoring van on-prem AD DS (bewaking van accountvergrendelingen, GPO-inventaris) — richt zich rechtstreeks op een DC/fileserver, niet op Entra ID |
| [`Azure/`](scripts/Azure/readme.nl.md) | Beheer van Azure IaaS-VM's (conversie van de schijfcontroller) — richt zich rechtstreeks op Azure via `Az`, niet op de M365-tenant |
| [`Entra/`](scripts/Entra/readme.nl.md) | Gebruikerslevenscyclus, managers toewijzen, licentierapportage, Conditional Access-baseline, tijdelijke CA-vensters, TAP-codes, audit van M365-groepen (Microsoft Graph) |
| [`Exchange/`](scripts/Exchange/readme.nl.md) | Agendamigratie/-rechten, distributiegroepen, audits van mailboxen/agenda's/DKIM/doorsturen |
| [`Graph/`](scripts/Graph/readme.nl.md) | Beheer van Microsoft Graph-toepassingsmachtigingen |
| [`Intune/`](scripts/Intune/readme.nl.md) | Autopilot-inschrijving, updater voor het iOS-compliancebeleid, uitrol van bedrijfsachtergrond/-vergrendelscherm |
| [`SharePoint/`](scripts/SharePoint/readme.nl.md) | Contentbewerkingen in SharePoint Online / OneDrive — prullenbak terugzetten per site of tenantbreed (PnP PowerShell, automatische app-registratie), en waar een bestand gebleven is: hernoemd, verplaatst of verwijderd (auditlog) |
| [`Reporting/`](scripts/Reporting/readme.nl.md) | Rapport laatste aanmelding van computers, SharePoint-opslagrapport, maandelijks licentierapport |
| [`Device/`](scripts/Device/readme.nl.md) | Onderhoud van Windows-endpoints — activatie, opschonen, tijdelijke bestanden, tijdsynchronisatie, audio, OpenVPN-diagnose, tijdelijke schijf + pagefile op Azure/AVD, printerdrivers + printers vanuit een JSON-bestand, en hun export naar een zip |
| [`Linux/`](scripts/Linux/readme.nl.md) | Linux-servers (Debian/Ubuntu, 3CX Phone System) — schijfopschoning in bash: pakketten, journal, logs, temp, gebruikerscaches, Docker, 3CX-logs en -back-ups |
| [`Network/`](scripts/Network/readme.nl.md) | Controle van TCP-poorten, diagnose van authenticatie/netwerk, stresstest van bestands-I/O |
| [`RDS/`](scripts/RDS/readme.nl.md) | Diagnose van aanmeldingen op RDP / RD Web Access, live monitoring van sessies, diagnose en verkleining van FSLogix-profielschijven, sessiehost-image klaarmaken (Teams, Outlook, Copilot) |
| [`SMTP/`](scripts/SMTP/readme.nl.md) | Connectiviteitstests voor een SMTP-relay (eenmalig en terugkerend) |
| [`Deployment/`](scripts/Deployment/readme.nl.md) | USB-toolkit voor Windows-installatie en Autopilot-inschrijving tijdens OOBE |
| [`DNS/`](scripts/DNS/readme.nl.md) | DNS-records opzoeken en importeren in AD-geïntegreerde DNS-zones |
| [`Teams/`](scripts/Teams/readme.nl.md) | Export en archivering van Microsoft Teams / SharePoint |
| [`Startup/`](scripts/Startup/readme.nl.md) | Functiebibliotheek [`functies.ps1`](scripts/Startup/functies.ps1) voor M365 + module-bootstrap + syntaxcontrole, gedot-sourcet door het menu |
| [`Custom Scripts/`](scripts/Custom%20Scripts/readme.nl.md) | Scripts die aan hun pad vastzitten — uitrol van het Office-thema (de download-URL wijst hard naar dit pad in de repo) |
| [`TenantOnboarding/`](scripts/TenantOnboarding/readme.nl.md) | Inrichten van nieuwe tenants, multi-tenant-/GDAP-rapportage, app-uitrol, apparaatconfiguratie, OneDrive-beheer, gebruikersbeheer — gemoderniseerd vanuit een uitgefaseerde interne toolkit voor tenantinrichting |
| [`Office365Toolkit/`](scripts/Office365Toolkit/readme.nl.md) | Herschreven Security-/Exchange-/Intune-functies die nog nuttig waren uit de uitgefaseerde toolkit `directorcia/Office365` (CIAOPS) |
| [`PatronToolkit/`](scripts/PatronToolkit/readme.nl.md) | Herschreven Entra-/Exchange-/Intune-/Security-/SharePoint-/Teams-functies die nog nuttig waren uit de uitgefaseerde toolkit `directorcia/patron` |
| [`LegacyUtilities/`](scripts/LegacyUtilities/readme.nl.md) | Diverse gemoderniseerde scripts (Exchange, Entra, Teams, Network, Device, Workspace 365) uit allerlei kleine tools van de uitgefaseerde interne toolkit |

Ken je de naam van het script maar niet de map? [`scripts/INDEX.md`](scripts/INDEX.md) zet elk script van A tot Z op een rij.

---

## Aan de slag

```powershell
.\load.ps1
```

Bij de eerste keer starten doet [`load.ps1`](load.ps1) het volgende:

1. Het vraagt je admin-UPN en weergavenaam — die worden opgeslagen in een `load.config.ps1` die door git wordt genegeerd
2. Het vraagt of je standaard de gedelegeerde GDAP-modus wilt gebruiken, en slaat eventueel een standaard klantdomein op
3. Het vraagt of Graph standaard met device code moet aanmelden
4. Het controleert de vereiste modules — ontbrekend, ouder dan het minimum, of met een update op de PowerShell Gallery — en installeert of werkt ze bij
5. Het importeert de kernmodules
6. Het opent het interactieve menu

Daarna slaat het de vragen over. De modulecontrole (stap 4) draait bij elke start zonder te vragen; die bevraagt de gallery hooguit eens per 24 uur, en als alles actueel is geeft het één regel. `.\load.ps1 -SkipModuleCheck` slaat hem één keer over.

Om de launcher automatisch te starten bij het aanmelden in Windows:

```powershell
.\load.ps1 -SetupStartup
```

Om de opstartsnelkoppeling later weer te verwijderen:

```powershell
.\load.ps1 -RemoveStartup
```

> Je kunt [`.\menu.ps1`](menu.ps1) ook rechtstreeks starten — dan vraagt het als terugvaloptie om je UPN.
> Modules handmatig opnieuw installeren of bijwerken: [`.\scripts\Startup\Install-Modules.ps1`](scripts/Startup/Install-Modules.ps1) of [`.\scripts\Startup\Update-Modules.ps1`](scripts/Startup/Update-Modules.ps1). De lijst met modules staat in [`RequiredModules.psd1`](scripts/Startup/RequiredModules.psd1) — voeg daar een module toe en elke machine installeert hem bij de volgende start. De docs-hook meldt een module die een script laadt maar die niet in de lijst staat.

---

## Een script vinden

| Waar | Wat het je oplevert |
|-------|-------------------|
| [`scripts/INDEX.md`](scripts/INDEX.md) | Elk script van A tot Z op één pagina — naam, map en wat het doet. Gebruik Ctrl-F hierop als je ongeveer weet wat je zoekt, maar niet waar het staat |
| [`scripts/readme.md`](scripts/readme.nl.md) | De andere richting: waar elke workloadmap voor dient |
| [`.\menu.ps1`](menu.ps1) | De samengestelde interactieve launcher voor de dagelijkse taken |
| `f <term>` | Fuzzy zoeken vanuit je shell, beschreven onder [Snelstarter](#snelstarter) hieronder |
| Elke map-readme | Elke scriptnaam in een `Scripts`-tabel linkt rechtstreeks naar het bestand, met een `docs`-link naar de bijbehorende sectie op dezelfde pagina |

[`INDEX.md`](scripts/INDEX.md) wordt gegenereerd uit de eigen `.SYNOPSIS`-headers van de scripts door [`scripts/Startup/Update-ScriptIndex.ps1`](scripts/Startup/Update-ScriptIndex.ps1) — voer het opnieuw uit (of met `-Check`) telkens wanneer een script wordt toegevoegd, hernoemd, verplaatst of verwijderd.

Die links worden gecontroleerd, niet verondersteld: [`scripts/Startup/Test-MarkdownLinks.ps1`](scripts/Startup/Test-MarkdownLinks.ps1) loopt elke readme langs en faalt op een bestand dat er niet is, of een anker zonder kop erachter.

---

## Snelstarter

[`f.ps1`](f.ps1) maakt één kort commando per script in [scripts/](scripts/), zodat je niet eerst naar een map hoeft te navigeren. Dot-source het vanuit je profiel:

```powershell
notepad $PROFILE
. "C:\Users\<you>\Git\M365-Scripts\f.ps1"
```

De punt vooraan is niet optioneel — zonder die punt draait het bestand in een eigen scope en zijn de commando's meteen weer weg. `.\f.ps1 -Install` schrijft de regel voor je (en doet niets als hij er al staat).

Na het herstarten van je shell:

```powershell
f-test-dkimconfig -Domain contoso.com
f-dkimconfig -Domain contoso.com          # korte vorm, als het zelfstandig naamwoord uniek is
f-get-mailboxsizes
f-m365                                    # de hele catalogus
f-m365 mailbox                            # gefilterd
```

De wrappers kopiëren het parameterblok van het doelscript uit de AST, zodat `-Dom<Tab>` aanvult en een `ValidateSet` wordt afgedwongen voordat er iets draait. Standaardwaarden worden bewust uit de wrapper weggelaten: alleen gebonden parameters worden doorgegeven, zodat de eigen standaardwaarden van het script blijven gelden.

### Fuzzy zoeken

Voor als je ongeveer weet hoe een script heet maar niet precies, zoekt `f` op naam, map en `.SYNOPSIS`:

```powershell
f dkim                    # één treffer -> voert het uit
f entra group             # meerdere treffers -> genummerde keuzelijst
f dkim -Domain contoso.com
f -List mailbox           # toon treffers, voer niets uit
f -Show trace             # pad, synopsis en parameters
f -Edit bloatware         # open in $env:EDITOR, VS Code of notepad
```

### Opmerkingen

| | |
|---|---|
| Naamgeving | `f-<volledige-scriptnaam>` bestaat altijd; `f-<noun>` wordt alleen toegevoegd waar het eenduidig blijft. Het werkwoord weghalen levert hier 11 botsingen op (`Detect-`, `Install-` en `Uninstall-ClaudeDesktop-Intune` worden hetzelfde zelfstandig naamwoord), dus op de volledige naam kun je altijd rekenen. |
| Cache | Gegenereerde wrappers staan in `.f-index.json` (door git genegeerd). Elk script parsen kost ~500 ms, de cache lezen ~30 ms, en daardoor blijft het starten van de shell snel. De cache ververst zichzelf wanneer een script wordt toegevoegd, verwijderd of gewijzigd; `f-refresh` dwingt het af. |
| Botsingen | Bestaande commando's worden nooit overschreven. Een profiel kan meer dan één van deze catalogi laden — `ScriptRunner.Profile.ps1` in *itce-testing* is eigenaar van `f-scripts`, en daarom heet deze catalogus `f-m365`. Alles wat wordt overgeslagen, wordt bij het laden gemeld. |
| Verwijderen | `.\f.ps1 -Uninstall` haalt het gemarkeerde blok uit `$PROFILE`. Een met de hand geschreven dot-source-regel wordt gemeld, niet verwijderd. |

---

## Vereisten

| Vereiste | Details |
|-------------|---------|
| PowerShell | 7.0+ (cross-platform); afzonderlijke scripts ondersteunen PS 5.1 op Windows |
| Rechten | Microsoft 365-beheerrechten voor de betreffende workload |
| Aanmelden | Elk M365-script meldt aan via [`Connect-M365.ps1`](scripts/Startup/readme.nl.md#connect-m365ps1): Microsoft Graph eerst, **standaard delegated** (device code en GDAP-klant uit `load.config.ps1`), app-only met `-ClientId`/`-CertificateThumbprint` of `-AppOnly` (`graph.appid.json`). Exchange Online, Teams en PnP alleen waar Graph geen API heeft |
| Execution Policy | Alleen Windows: `Set-ExecutionPolicy RemoteSigned -Scope CurrentUser` |

---

## Menu

De launcher ([`menu.ps1`](menu.ps1)) dekt alle tools in deze repo. Druk op een toets om te starten:

| Toets | Categorie | Tool |
|-----|----------|------|
| `1` / `F1` | Testing | [Test-Ports](scripts/Network/Test-Ports.ps1) — controle van TCP-poorten |
| `2` / `F2` | Exchange | [Migrate-Calendar](scripts/Exchange/Migrate-Calendar.ps1) |
| `3` / `F3` | Exchange | [Set-Calendar-rights](scripts/Exchange/Set-Calendar-rights.ps1) |
| `4` / `F4` | Testing | [Test-SMTP (eenmalig)](scripts/SMTP/testsmtp.ps1) |
| `5` / `F5` | Testing | [Test-SMTP (elke 5 min)](scripts/SMTP/testsmtp_5min.ps1) |
| `6` / `F6` | Device | [Restart-Time-Sync](scripts/Device/Time%20sync/Restart-Time-Sync.ps1) |
| `7` / `F7` | Device | [Detect-AudioDevices](scripts/Device/audio/detect-audiodevices.ps1) |
| `8` / `F8` | Device | [Disable-InternalMic](scripts/Device/audio/Disable-internalmic.ps1) |
| `I` | Device | [Remove-OemBloatware](scripts/Device/Remove-OemBloatware.ps1) — OEM- en generieke Store-bloatware verwijderen |
| `T` | Device | [Update-TeamsClient](scripts/Device/Update-TeamsClient.ps1) — de nieuwe Teams en de Outlook-invoegtoepassing voor vergaderingen bijwerken als ze verouderd zijn |
| `R` | Device | [Repair-AppxPackageStore](scripts/Device/Repair-AppxPackageStore.ps1) — AppX-pakketten repareren die falen met 0x80070490 (Teams, nieuwe Outlook, FSLogix) |
| `K` | Device | [FSLogix-Shrink](scripts/RDS/Invoke-FSLogixShrink.ps1) — FSLogix-profielschijven op een share verkleinen, of de compressie bij afmelden controleren |
| `J` | Device | [Update-SessionHostImage](scripts/RDS/Update-SessionHostImage.ps1) — een multi-session-image / AVD-hosts klaarmaken voor Teams, Outlook en Copilot met FSLogix |
| `Y` | Device | [Watch-M365Apps](scripts/RDS/Watch-M365Apps.ps1) — watchdog: Teams, Outlook, Copilot, Knipprogramma en Foto's testen met de IT-accounts, herstellen, melden aan n8n |
| `Q` | Device | [Get-M365AppsLog](scripts/RDS/Get-M365AppsLog.ps1) — verzamel wat er per gebruiker met Teams, Outlook, Copilot, Knipprogramma en Foto's gebeurde, en wat de watchdog deed |
| `+` | Device | [Repair-M365AppsHost](scripts/RDS/Repair-M365AppsHost.ps1) — Teams, Outlook en Foto's op deze sessiehost in één keer herstellen en testen, en zeggen of hij een herstart nodig heeft |
| `=` | Device | [Install-M365AppsWatchdog](scripts/RDS/Install-M365AppsWatchdog.ps1) — de watchdog op sessiehosts installeren of bijwerken vanuit deze checkout, met behoud van hun instellingen |
| `N` | Device | Printers — [Install-Printer](scripts/Device/Printer/Install-Printer.ps1) (drivers van GitHub + printers vanuit een JSON-bestand) of [Export-Printer](scripts/Device/Printer/Export-Printer.ps1) (printers, instellingen en drivers van deze machine naar een zip) of [New-PrinterGroup](scripts/Device/Printer/New-PrinterGroup.ps1) (één AD- of Entra ID-groep per printer) |
| `9` / `F9` | Startup | [Install-Modules](scripts/Startup/Install-Modules.ps1) |
| `U` | Startup | [Update-Modules](scripts/Startup/Update-Modules.ps1) — de vereiste modules controleren/bijwerken, desgewenst ook alle andere geïnstalleerde modules |
| `Z` | Startup | [Test-RequiredModules](scripts/Startup/Test-RequiredModules.ps1) — modules die scripts laden maar die niet in `RequiredModules.psd1` staan |
| `X` | Startup | [Update-ScriptIndex](scripts/Startup/Update-ScriptIndex.ps1) — [`scripts/INDEX.md`](scripts/INDEX.md) opnieuw opbouwen, de A–Z-lijst van alle scripts |
| `L` | Startup | [Test-MarkdownLinks](scripts/Startup/Test-MarkdownLinks.ps1) — elke readme-link controleren: bestanden en ankers binnen de pagina |
| `M` | Startup | [Convert-MarkdownToHtml](scripts/Startup/Convert-MarkdownToHtml.ps1) — een opgemaakte HTML-pagina bouwen uit een markdown-document, voor IT Glue |
| `A` / `F10` | Reporting | [Licensing-Report](scripts/Reporting/Licensing/genereer_rapport.ps1) |
| `P` | Reporting | [SharePoint-Perms](scripts/Reporting/Get-SharePointPermissionsReport.ps1) — rapporteren wie waar toegang toe heeft, op elk niveau |
| `S` | SharePoint | [SharePoint-Structure](scripts/SharePoint/Provisioning/readme.nl.md) — metadata, bibliotheken en rechten inrichten/controleren |
| `F` | Startup | [Enable-LauncherStartup](menu.ps1) — launcher toevoegen aan Opstarten van Windows |
| `G` | Startup | [Disable-LauncherStartup](menu.ps1) — launcher verwijderen uit Opstarten van Windows |
| `B` | M365 | [Connect-Tenant](scripts/Startup/readme.nl.md#functiesps1) |
| `H` | M365 | [Test-GdapConnection](scripts/Startup/readme.nl.md#functiesps1) — gedelegeerde GDAP-toegang valideren |
| `C` | M365 | [Submenu Exchange Online](scripts/Startup/readme.nl.md#functiesps1) |
| `D` | M365 | [Submenu Entra ID / Graph](scripts/Startup/readme.nl.md#functiesps1) |
| `E` | M365 | [Submenu MSP Admin](scripts/Startup/readme.nl.md#functiesps1) |

De M365-opties (`B`, `C`, `D`, `E`, `H`) laden [`functies.ps1`](scripts/Startup/functies.ps1) pas bij het eerste gebruik — Graph-authenticatie wordt alleen gestart als het nodig is.

**Exchange-submenu (`C`)**

| Toets | Tool |
|-----|------|
| `8` | [Test-CalendarPermissions](scripts/Exchange/Test-CalendarPermissions.ps1) — rechten op agendamappen auditen (alle mailboxen of één) |
| `9` | [Test-MailboxPermissions](scripts/Exchange/Test-MailboxPermissions.ps1) — Full Access, Send As en Send on Behalf auditen |
| `A` | [Test-GroupPermissions](scripts/Exchange/Test-DistributionGroupPermissions.ps1) — beheerders van distributiegroepen, Send As, Send on Behalf en aantallen leden auditen |
| `B` | [Test-DkimConfig](scripts/Exchange/Test-DkimConfig.ps1) — DKIM-ondertekeningsconfiguratie en DNS-records (CNAME/TXT) valideren |
| `C` | [Get-ExternalForwards](scripts/Exchange/Get-ExternalForwards.ps1) — mailboxen met extern doorsturen auditen |
| `D` | [Get-MailboxSizes](scripts/Exchange/Get-MailboxSizes.ps1) — rapport van mailboxgroottes, gesorteerd op gebruikte opslag |
| `E` | [Move-InboxToArchive](scripts/Exchange/Move-InboxToArchive.ps1) — berichten uit Postvak IN archiveren naar de map Archief |
| `F` | [Set-DL-Dynamic-Static](scripts/Exchange/Set-Distributionlist-dynamic-static.ps1) — een dynamische distributiegroep omzetten naar een statische groep |
| `H` | [Get-CalendarMappings](scripts/Exchange/Get-CalendarMappings.ps1) — waar een agenda in Outlook is toegevoegd, naast de rechten (zoeken op trefwoord, bv. `balie`, of alle/geselecteerde mailboxen) |
| `I` | [Convert-SharedCalendar](scripts/Exchange/Convert-SharedCalendarToResource.ps1) — een gedeelde agenda uit de mailbox van een gebruiker verhuizen naar een ruimte-/apparatuurmailbox (toont altijd eerst een voorbeeld) |
| `J` | [Move-SharedCalendar](scripts/Exchange/Move-SharedCalendar.ps1) — alles in één: een agenda op trefwoord zoeken, verhuizen naar een resourcemailbox, en oplijsten wie moet overstappen |
| `K` | [Get-DLMembers](scripts/Exchange/Get-DistributionGroupMembers.ps1) — elke distributielijst met haar leden exporteren naar Excel, of alleen de lijsten met één adres, één domein of een domeinboom (`-Recurse` om geneste lijsten uit te klappen) |
| `L` | [Restore-MailboxMessages](scripts/Exchange/Restore-MailboxMessages.ps1) — mail terugzetten die op een bepaalde dag, of vanaf een datum tot nu, is verplaatst of verwijderd, en tonen wie het deed (toont altijd eerst een voorbeeld) |
| `M` | [Send-MailboxForward](scripts/Exchange/Send-MailboxForward.ps1) — een mailbox doorsturen naar een ander adres: een doorstuurregel voor nieuwe mail plus de mail van de afgelopen N dagen (toont altijd eerst een voorbeeld) |

**Entra ID-submenu (`D`)**

| Toets | Tool |
|-----|------|
| `A` | [Test-M365GroupMembership](scripts/Entra/Test-M365GroupMembership.ps1) — eigenaren en leden van M365-groepen / Teams auditen |
| `B` | [New-M365User](scripts/Entra/New-M365User.ps1) — één nieuwe gebruiker aanmaken (automatisch gegenereerd wachtwoord, optioneel licentie) |
| `C` | [Import-M365Users](scripts/Entra/Import-M365Users.ps1) — gebruikers in bulk aanmaken vanuit CSV, standaard een proefdraai |
| `D` | [New-TemporaryCA](scripts/Entra/New-TemporaryConditionalAccessPolicy.ps1) — tijdelijk Conditional Access-beleid aanmaken voor een gebruiker/groep (duur of begin-/einddatum en -tijd) |
| `E` | [Remove-TemporaryCA](scripts/Entra/Remove-TemporaryConditionalAccessPolicies.ps1) — verlopen of alle tijdelijke CA-beleidsregels verwijderen |
| `F` | [New-UserTAP](scripts/Entra/New-UserTemporaryAccessPass.ps1) — een Temporary Access Pass aanmaken voor een gebruiker |
| `G` | [Get-M365UserLicenses](scripts/Entra/Get-M365UserLicenses.ps1) — toegewezen licenties rapporteren voor een reeks gebruikers |
| `H` | [Import-CA-Baseline](scripts/Entra/Import-ConditionalAccessBaseline.ps1) — de community-baseline voor Conditional Access importeren |
| `I` | [Set-UserManager](scripts/Entra/Set-UserManager.ps1) — manager rapporteren/in bulk instellen voor een reeks gebruikers |

---

## Scriptcategorieën

### ☁️ M365-beheer

📂 Map: [`Startup/`](scripts/Startup/readme.nl.md)

Interactieve M365-beheerfuncties via Microsoft Graph en Exchange Online. Worden als bibliotheek geladen via het menu. CSV- en logexports gaan naar `C:\Temp\` op Windows of `~/Downloads/` op macOS.

| Gebied | Functies |
|------|----------|
| Exchange Online | Toegang tot gedeelde mailboxen, landinstelling, aliassen, distributiegroepen, automatisch antwoord, kopie van verzonden items |
| Entra ID / Graph | Tenantbeheerders, domeinen, licenties, gebruikers, wachtwoord resetten, aanmeldlogboeken, bulk aanmaken/verwijderen, tijdelijke CA-vensters, TAP-codes |
| MSP Admin | MSP-beheeraccount aanmaken/beheren over klanttenants heen |

---

### 📧 Exchange

📂 Map: [`Exchange/`](scripts/Exchange/readme.nl.md)

Scripts voor agenda- en mailboxbeheer.

- Agendamigratie tussen gebruikers
- Rechten op agendamappen instellen (ondersteuning voor NL/FR/EN-landinstelling)
- **[Get-DistributionGroupMembers.ps1](scripts/Exchange/Get-DistributionGroupMembers.ps1)** — wie in welke distributielijst zit, als één Excel-werkmap die zo naar de klant kan
  - Werkblad `Overzicht` (één rij per lijst) en werkblad `Leden` (één rij per lid), beide filterbare tabellen met een vastgezette kopregel, kopteksten in het Nederlands
  - `-Member jan@contoso.com` beantwoordt "in welke lijsten zit deze persoon?"; `-Member @be.verizon.com` beantwoordt dat voor één domein en `-Member *.verizon.com` voor een domein en al zijn subdomeinen, waarbij aliassen en `ExternalEmailAddress` meetellen zodat externe contactpersonen echt gevonden worden
  - `-Recurse` klapt geneste lijsten uit — zonder die optie is iemand die alleen via een geneste groep mail ontvangt onzichtbaar, en meldt een filter "geen treffers" op een lijst die wel bij hem aflevert
- **Get-MessageTraceReport.ps1** — nagaan wie wat heeft ontvangen, op welk exact tijdstip, en waarnaartoe het is doorgestuurd
- **[Remove-PhishingMessage.ps1](scripts/Exchange/Remove-PhishingMessage.ps1)** — een phishingbericht verwijderen uit één, meerdere of alle mailboxen; standaard een proefdraai
  - Twee engines: **Purview** Content Search + purge (tenantbreed, de enige die HardDelete kan) en **Graph** (per mailbox, geen vertraging van de zoekindex, rapport per bericht)
  - `Recycle` / `SoftDelete` / `HardDelete`; weigert te draaien zonder inhoudsselector, zodat een datumbereik alleen nooit op elk bericht kan matchen
  - Herhaalt purge-rondes automatisch om de limiet van Purview van 10 items per mailbox heen, en schrijft een CSV van alles wat gematcht en verwijderd is
- **[Restore-MailboxMessages.ps1](scripts/Exchange/Restore-MailboxMessages.ps1)** — berichten terugzetten die op een bepaalde dag zijn verplaatst of verwijderd, en rapporteren wie het deed; standaard alleen een voorbeeld
- **[Send-MailboxForward.ps1](scripts/Exchange/Send-MailboxForward.ps1)** — alle mail van een mailbox doorsturen naar een ander adres: een doorstuurregel voor nieuwe mail, plus de mail van de afgelopen N dagen via een tijdelijke app registration; standaard alleen een voorbeeld
  - Verwijderde berichten gaan terug via `Restore-RecoverableItems` (Deleted Items, Recoverable Items, Purges); verplaatste berichten worden via het auditlogboek naar hun oorspronkelijke map herleid en via Graph teruggezet
  - Noemt de actor uit het Unified Audit Log — account, eigenaar/gemachtigde/beheerder, client, IP — en vermeldt welke acties op de mailbox niet worden geaudit

---

### 👤 Entra ID / Graph

📂 Map: [`Entra/`](scripts/Entra/readme.nl.md), [`Graph/`](scripts/Graph/readme.nl.md)

Scripts voor het beheer van de gebruikerslevenscyclus via Microsoft Graph.

- Eén M365-gebruiker aanmaken (automatisch gegenereerd wachtwoord, optioneel licentie)
- Gebruikers in bulk aanmaken vanuit CSV — standaard een proefdraai, wachtwoorden in de CSV-uitvoer
- Gebruikers in bulk verwijderen vanuit CSV — standaard een proefdraai, CSV-rapport

---

### 📱 Intune en Autopilot

📂 Map: [`Intune/`](scripts/Intune/readme.nl.md)

Scripts voor apparaatinschrijving, Autopilot-registratie en beheer van compliancebeleid.

- Windows Autopilot-hardware-informatie ophalen
- CMD-hulpmiddel voor Autopilot-inschrijving
- **[Compare-IntuneConfig.ps1](scripts/Intune/Compare-IntuneConfig.ps1)** — de Intune-configuratie van een klanttenant vergelijken met een back-up van een MSP-baseline (driftdetectie), via de module `IntuneBackupAndRestore` — alleen-lezen
- **iOS Compliance Updater** — houdt de minimale iOS-versie in Intune automatisch up-to-date
  - Haalt de nieuwste iOS-versie op uit de RSS-feed van Apple (met terugval op de Apple Support-pagina)
  - Vergelijkt die met het huidige minimum in het beleid en past het aan via de Microsoft Graph API
  - Eenmalige inrichting via [`Setup.ps1`](scripts/Intune/iOS-Compliance-Updater/Setup.ps1) (maakt de App Registration aan, kent rechten toe, schrijft `config.json`)
  - Draait wekelijks als geplande taak in Windows (SYSTEM, elke maandag om 07:00)
  - Proefdraaimodus (`-WhatIf`) — toont wat er zou veranderen zonder het toe te passen
- **Desktop** — vergrendelscherm aan Start en bureaublad toevoegen; bedrijfsachtergrond instellen via Intune:
  - [`Set-CorporateWallpaper.ps1`](scripts/Intune/Desktop/Background/Desktop/Set-CorporateWallpaper.ps1) — generiek, herbruikbaar per klant; alleen het CONFIGURATION-blok moet worden aangepast
  - [`Make-lockscreen.ps1`](scripts/Intune/Desktop/Background/Lockscreen/Make-lockscreen.ps1) — past dezelfde bedrijfsafbeelding toe als Windows-vergrendelscherm via PersonalizationCSP
  - [`Deploy-RustDeskIntune.ps1`](scripts/Intune/Desktop/RustDesk/Deploy-RustDeskIntune.ps1) — RustDesk met je eigen server als reserve voor hulp op afstand; elk apparaat levert ID en wachtwoord versleuteld af
  - Downloadt de achtergrond van een openbare URL; vergelijkt de SHA256-hash met het bestaande bestand — slaat over als hij al actueel is, past toe als hij nieuw of gewijzigd is
  - De vergrendelschermflow downloadt van internet via `Invoke-WebRequest`, valideert afbeeldingsheaders (`jpg/png/bmp`), blokkeert HTML-antwoorden en normaliseert gangbare GitHub-blob/raw-URL's
  - Past toe via PersonalizationCSP (MDM-afdwinging), WinAPI (direct), HKCU-register (stijl) en het Default User-profiel (nieuwe accounts)
  - Log: `C:\ProgramData\Microsoft\IntuneManagementExtension\Logs\CorporateWallpaper-<CLIENTNAME>.log`
  - Log vergrendelscherm: `C:\ProgramData\Microsoft\IntuneManagementExtension\Logs\CorporateLockscreen-<CLIENTNAME>.log`
  - Uitrollen via Intune: **Run as SYSTEM**, 64-bit PowerShell

  | Variabele | Omschrijving |
  |---|---|
  | `$ImageUrl` | Openbare URL naar de achtergrondafbeelding (PNG of JPG) |
  | `$WallpaperStyle` | `10` = Vullen · `6` = Passend · `2` = Uitrekken · `0` = Naast elkaar · `22` = Over meerdere schermen |
  | `$ClientName` | Klantnaam — gebruikt in de naam van het logbestand en het lokale afbeeldingspad |

---

### 📁 SharePoint en OneDrive

📂 Map: [`SharePoint/`](scripts/SharePoint/readme.nl.md)

Contentbewerkingen op SharePoint Online-sites en OneDrive via PnP PowerShell.

#### Bestand traceren

**[Trace-SharePointFile.ps1](scripts/SharePoint/Trace-SharePointFile.ps1)** — "waar is mijn bestand gebleven?" voor OneDrive en SharePoint, uit het Unified Audit Log (Exchange Online, geen PnP). Alleen-lezen.

- Volgt hernoemingen, verplaatsingen, kopieën, verwijderingen en terugzettingen van één bestand op naam (jokertekens), oude URL of item-ID — een keten `A → B → C` eindigt bij C
- Speelt hernoemingen, verplaatsingen en verwijderingen van mappen af op het bestand, omdat die elk bestand erin verplaatsen zonder record per bestand
- Elke tijd in Brusselse tijd met de UTC-offset; `-StartDate` / `-EndDate` in Belgische notatie (`15-09-2026 08:30`), een einddatum zonder tijd neemt de hele dag mee
- Leest per dag en splitst een stuk met meer dan 50.000 records, probeert mislukte zoekopdrachten opnieuw; laatst bekende locatie en status per item, CSV plus de ruwe auditrecords als JSON

#### Gebruikerstoegang intrekken

**[Revoke-SharePointUserAccess.ps1](scripts/SharePoint/Revoke-SharePointUserAccess.ps1)** — de tegenhanger van het rechtenrapport: dat vertelt wie waar bij kan, dit script neemt het weg. Rapporteert standaard, verwijdert met `-Apply`, en schrijft een CSV van elke gevonden toekenning en wat ermee gebeurd is.

- Eerst de sitecollectiebeheerder, omdat die elke roltoewijzing daaronder overstijgt
- Directe roltoewijzingen op de site, een subsite, een lijst of bibliotheek, een map of één bestand
- Lidmaatschap van SharePoint-groepen, en **deellinks** — de `SharingLinks.*`-groepen waar "Iedereen met de link" en "Specifieke personen" iemand in werkelijkheid in zetten
- Het wijzigt bewust nooit het lidmaatschap van Entra ID-groepen: een gebruiker die binnenkomt via een beveiligingsgroep of Microsoft 365-groep houdt die toegang, en verwijderen uit SharePoint neemt die niet weg. Die routes worden gerapporteerd met de naam van de groep, zodat offboarding twee stappen is en de tweede zichtbaar
- Toekenningen aan `Everyone` blijven om dezelfde reden, maar omgekeerd, ongemoeid — er één verwijderen trekt de toegang in voor de hele tenant, niet voor deze persoon
- `ConfirmImpact = 'High'`, dus het vraagt per verwijdering om bevestiging, tenzij `-Confirm:$false`

**[Test-SharePointAccessScripts.ps1](scripts/SharePoint/Test-SharePointAccessScripts.ps1)** verifieert dit script en het rechtenrapport zonder een tenant aan te raken: de app-only-authenticatielaag die beide delen moet byte-identiek blijven, en de intrekkingstrechter moet een proefdraai vastleggen zonder hem uit te voeren, onder `-Apply` uitvoeren en vastleggen, en de toekenningen die hij niet mag verwijderen blijven weigeren.

#### Maptoegang per submap

**[Set-SharePointFolderAccess.ps1](scripts/SharePoint/Set-SharePointFolderAccess.ps1)** — "mensen mogen alleen bij hun eigen submap": één JSON-config noemt de owners, de submappen van een map en wie in elke submap hoort. Het maakt per submap een Entra-beveiligingsgroep plus een Owners-groep (Volledig beheer overal; de owners zijn eigenaar van elke groep, zodat de teamleads het lidmaatschap zelf beheren in Mijn groepen), maakt ontbrekende mappen en eventueel persoonlijke mappen per persoon aan, geeft elke groep lezen/schrijven op zijn submap en Lezen op de bovenliggende map, sluit al het andere in de bovenliggende map af voor de owners, en verwijdert iedereen anders - Leden, Bezoekers, oude toekenningen, deellinks. Rapporteert standaard, wijzigt met `-Apply`, leest het resultaat terug en schrijft een CSV.

#### OneDrive-snelkoppeling naar een map

**[Add-OneDriveShortcut.ps1](scripts/SharePoint/Add-OneDriveShortcut.ps1)** — "Snelkoppeling toevoegen aan Mijn bestanden" voor een lijst gebruikers tegelijk: een snelkoppeling naar één SharePoint-map in de root van ieders OneDrive, gebruikers uit UPN's, een CSV of een Entra-groep. Meldt je gedelegeerd aan, werkt via een tijdelijke app-registratie met alleen de rechten die de run nodig heeft en verwijdert die weer. Rapporteert standaard, maakt aan met `-Apply`, slaat over wie er al een heeft.

#### Prullenbak terugzetten

Verwijderde bestanden en mappen terugzetten uit de prullenbak van een site of OneDrive — standaard een proefdraai, `-Apply` om echt terug te zetten.

- Eén site (`-SiteUrl`, werkt ook voor OneDrive) of elke SharePoint-site in de tenant (`-AllSites`) — de tenantbrede ronde slaat OneDrive-, systeem- en vergrendelde sites over, en een falende site breekt de run niet af
- Beperk de ronde met `-SiteFilter` en probeer het eerst op een handvol sites met `-MaxSites`
- Filteren op naam, oorspronkelijke map, wie het verwijderde en een tijdvenster van verwijdering
- Prullenbak van de eerste fase (gebruiker) en de tweede fase (sitecollectie), of beide
- Zet eerst mappen terug, ondiepe paden eerst — een bestand kan niet worden teruggezet in een map die zelf nog verwijderd is
- Maakt de benodigde Entra-app-registratie automatisch aan bij de eerste run tegen een tenant, en cachet dan de client-ID in `pnp.appid.json` (door git genegeerd) — latere runs gaan meteen naar de interactieve aanmelding
- `-GrantSiteAdmin` maakt je per site tijdelijk sitecollectiebeheerder en verwijdert die rechten achteraf weer — nodig voor de OneDrive van een andere gebruiker en in de praktijk vereist voor `-AllSites`
- Zet terug in batches van maximaal 200 via één serveraanroep (`-BatchSize`) — een mislukte batch valt terug op item voor item, zodat één slecht bestand de rest niet meesleurt
- Tijdmeting overal: hoe lang het lezen van de prullenbak duurde, een schatting vooraf, een voortgangsbalk met live ETA, en de werkelijke duur in de samenvatting
- CSV-rapport van elk item, teruggezet of mislukt, inclusief de site, de SharePoint-fout, het batchnummer en hoe lang het duurde

#### Structuur inrichten

Een complete SharePoint-structuur inrichten en onderhouden — metadatamodel, inhoudstypen, bibliotheken en groepsrechten — vanuit één JSON-config. Zie [`scripts/SharePoint/Provisioning/`](scripts/SharePoint/Provisioning/readme.nl.md).

- [`Install-SharePointStructure.ps1`](scripts/SharePoint/Provisioning/Install-SharePointStructure.ps1) — **de opbouw in één commando**: registreert zelf de Entra-app, voert de drie inrichtingsstappen uit in de enige volgorde die werkt, verifieert het resultaat, en verwijdert met `-TemporaryApp` de app-registratie weer, zodat er niets achterblijft in een tenant die je niet dagelijks beheert
- Het model zit in de config, niet in de code: een tweede MSP-klant is een tweede configbestand, geen tweede fork van vier scripts
- [`New-SharePointMetadata.ps1`](scripts/SharePoint/Provisioning/New-SharePointMetadata.ps1) — termenset voor beheerde metadata, sitekolommen en inhoudstypen, op **elke** site in de config (een privékanaal in Teams is een eigen sitecollectie, en een sitekolom reikt daar niet overheen)
- [`Set-SharePointLibraries.ps1`](scripts/SharePoint/Provisioning/Set-SharePointLibraries.ps1) — bibliotheken, kanaalmappen in Teams, koppeling van inhoudstypen, volgorde van inhoudstypen per map, standaardkolomwaarden, gegroepeerde weergaven, en één Entra ID-beveiligingsgroep per pijler per toegangsniveau; `-EnsureGroups` maakt de groepen onderweg aan
- [`Update-SharePointShareStatus.ps1`](scripts/SharePoint/Provisioning/Update-SharePointShareStatus.ps1) — leidt een kolom Deelstatus af uit de rechten die werkelijk op elk bestand staan (Anyone-link, gast, organisatielink of niets) en markeert alles met de tag Intern/Vertrouwelijk dat achter een externe link staat; exitcode 2 voor een geplande RMM-taak
- [`Test-SharePointStructure.ps1`](scripts/SharePoint/Provisioning/Test-SharePointStructure.ps1) — alleen-lezen driftcontrole die elk verschil indeelt als Missing / Different / Extra; exitcode 2 betekent dat iemand iets heeft gewijzigd
- Alle vier zijn idempotent en ondersteunen `-WhatIf`; interactief of app-only met een certificaat
- Merkoverstijgende weergaven (`Scope = RecursiveAll`) maken "merk als tag" echt: *Alles - Northwind* is één platte lijst over elke pijlermap heen, inclusief alles met de tag **Beide** — één bestand, twee merken, geen kopieën. Plus *Nog te taggen*, *Extern gedeeld* en *Te archiveren*
- [`SharePoint-Handleiding.md`](scripts/SharePoint/Provisioning/SharePoint-Handleiding.md) — Nederlandstalige eindgebruikersdocumentatie om aan de klant te geven: de drie manieren om een bestand toe te voegen en waarom ze zich anders gedragen, wat elk label betekent, en wat er gebeurt op het moment dat je iets tagt
- Gedocumenteerd in plaats van verstopt: unieke rechten op een map van een **standaard**kanaal zijn wat dit model vraagt en wat Microsoft niet ondersteunt — leden blijven het kanaal zien en krijgen een fout op het tabblad Bestanden. `-SkipChannelFolderPermissions` is het voorzichtige alternatief

---

### 🧪 Testen en diagnose

Audit- en diagnosescripts, ingedeeld per workload. Maken waar van toepassing zelf verbinding — hergebruiken een bestaande sessie of verbinden automatisch. CSV-exports gaan naar `C:\Temp\` op Windows of `~/Downloads/` op macOS.

#### Exchange Online

📂 Map: [`Exchange/`](scripts/Exchange/readme.nl.md)

- Rechten op agendamappen auditen (onafhankelijk van de landinstelling, exporteert CSV)
- Delegatie via Full Access, Send As en Send on Behalf auditen (exporteert CSV)
- Beheerders van distributiegroepen, Send As, Send on Behalf en aantallen leden auditen (exporteert CSV)
- DKIM-ondertekeningsconfiguratie en DNS-records (CNAME/TXT) valideren; somt de vereiste acties op
- Mailboxen auditen die extern doorsturen naar domeinen buiten de tenant (beveiligingsaudit, exporteert CSV)
- Mailboxgroottes en aantallen items rapporteren, gesorteerd op gebruikte opslag (exporteert CSV)

#### Entra ID / Graph

📂 Map: [`Entra/`](scripts/Entra/readme.nl.md)

- Eigenaren en leden van M365-groepen (incl. Teams) auditen — één rij per vermelding, exporteert CSV
- Tijdelijk Conditional Access-beleid aanmaken voor installatievensters (duur of exact lokaal begin/einde)
- Tijdelijk CA-beleid automatisch opruimen op het eindtijdstip (zelfde sessie) en een opruimscript voor gemiste sessies
- Temporary Access Pass-codes (TAP) aanmaken voor onboarding/ondersteuning van gebruikers

#### SharePoint Online

📂 Map: [`SharePoint/`](scripts/SharePoint/readme.nl.md)

- Opslaggebruik rapporteren over alle sites in een tenant — huidige bestandsgroottes + versiegeschiedenis per bibliotheek en per bestand
- In twee fasen: eerst alle sites en documentbibliotheken opsommen, daarna de opslaggegevens ophalen
- Snelle modus (alleen quotagegevens) of volledige recursieve scan met `-Apply`

#### Netwerk en connectiviteit

📂 Map: [`Network/`](scripts/Network/readme.nl.md)

- TCP-connectiviteit testen op elke host — losse poorten, bereiken (`1294:1494`), combinaties (`80,443,1294:1494`)
- Eenmalige SMTP-test met interactieve vraag om referenties
- Terugkerende SMTP-test (elke 5 minuten) met opgeslagen, versleuteld wachtwoord
- Diagnose van authenticatie en netwerk — Logboeken (mislukte aanmeldingen, Kerberos, NTLM, beschikbaarheid van DC's), tijdsynchronisatie, DNS, TCP, UNC-shares, optionele logscan; exporteert een txt-rapport naar `C:\Temp\`
- Diagnose van bestands-I/O — lus van schrijven/toevoegen/lezen/verwijderen op elk pad; deelt fouten in als AUTH/NETWORK/TIMEOUT/DISK/PATH; legt bij elke fout FileSystemWatcher-gebeurtenissen vast, een verschil van de NTFS-rechten ten opzichte van de baseline, open proceshandles (Handle.exe wordt automatisch gedownload van Sysinternals), een momentopname van nieuwe processen, Kerberos-tickets en het beveiligingslogboek; stopt na 3 fouten
- **UniFi** — HTML-rapport met netwerkdocumentatie (apparaten, firmware, uptime, per site) en tooling voor firmware-upgrades voor een UniFi Controller/UniFi OS-console; referenties via `Get-Credential`, nooit hardgecodeerd

#### Apparaat

📂 Map: [`Device/`](scripts/Device/readme.nl.md)

- Diagnose van OpenVPN Connect — PnP-adapters, services, routes, DNS, Logboeken, conflicterende VPN-software; exporteert een txt-rapport naar `C:\Temp\`

#### RDS

📂 Map: [`RDS/`](scripts/RDS/readme.nl.md)

- Diagnose van RDP + RD Web Access ([`Test-RDSDiagnostics.ps1`](scripts/RDS/Test-RDSDiagnostics.ps1)) — achterhalen waarom gebruikers niet kunnen aanmelden op een RDP- of RDWeb-server:
  - Services (TermService, SessionEnv, UmRdpService), RDP in-/uitgeschakeld, NLA, sessielimieten, RD Licensing, firewallregels, actieve sessies
  - Geldigheid en vervaldatum van het HTTPS-certificaat op RDWeb; status van de IIS-app-pool en RD Gateway (alleen lokaal)
  - Controles van het gebruikersaccount: ingeschakeld, vergrendeld, wachtwoord verlopen, lidmaatschap van Remote Desktop Users
  - Analyse van logboeken: mislukte aanmeldingen (4625), vergrendelingen (4740), Kerberos-fouten (4771), redenen voor verbreken van sessies (20/40)
  - Logbestand met tijdstempel opgeslagen in `C:\Temp\`; `-IncludeEventLogs` voor analyse van gebeurtenissen

- Outlook-baseline-GPO ([`New-OutlookBaselineGPO.ps1`](scripts/RDS/New-OutlookBaselineGPO.ps1)) — maakt of werkt één gebruikers-GPO bij voor klassieke Outlook op sessiehosts: gedeelde mailboxen online, AutoDiscover rechtstreeks naar Microsoft 365, geen migratie naar nieuwe Outlook, geen hardwareversnelling; `-WhatIf`, toont GPO's die botsen

- Gedeelde mailboxen werken niet bij in klassieke Outlook ([`Test-OutlookSharedMailboxes.ps1`](scripts/RDS/Test-OutlookSharedMailboxes.ps1)) — per aangemelde gebruiker op een sessiehost: cached-mode-beleid (`CacheOthersMail`), AutoDiscover-overrides, leeftijd van de OST en vrije ruimte in de FSLogix-container, Office-build, Outlook-/FSLogix-events; alleen lezen, CSV + hints

- Realtime RDS-monitor ([`Watch-RDSLive.ps1`](scripts/RDS/Watch-RDSLive.ps1)) — bevraagt de logboeken elke N seconden en streamt nieuwe gebeurtenissen naar de console + een logbestand:
  - Sessiegebeurtenissen: aanmelden (21), opnieuw verbinden (22/25), afmelden (23), verbreken (24), aanmelden mislukt (20), reden van verbreken (40) met leesbare redencodes
  - Beveiliging: mislukte RDP-aanmeldingen (4625 type 10), accountvergrendelingen (4740)
  - Licenties: gebeurtenissen van `TerminalServices-Licensing/Admin` + provider `TermServLicensing` in het systeemlogboek
  - Hartslagregel per bevraging met het aantal actieve sessies en het aantal nieuwe gebeurtenissen
  - Rechtstreeks uitvoeren op elke RDS-/RDWeb-server; `-IntervalSeconds` (standaard 20), `-NoLogFile` om geen bestand te schrijven

- FSLogix-profieldiagnose ([`Get-FSlogix-errors.ps1`](scripts/RDS/Get-FSlogix-errors.ps1)) — verzamelt versie, configuratie, gekoppelde containers, SMB-/Azure Files-status en FSLogix-/schijfgebeurtenissen op een AVD-sessiehost in één transcript

- FSLogix-schijven verkleinen ([`Invoke-FSLogixShrink.ps1`](scripts/RDS/Invoke-FSLogixShrink.ps1)) — geeft de ruimte terug die dynamische profiel-/ODFC-VHDX-bestanden vasthouden:
  - Downloadt Invoke-FslShrinkDisk (FSLogix-team) op een vastgezette commit en controleert de SHA-256
  - `-ReportOnly` toont elke container op de share, grootste eerst; anders verkleint het ze en vat het teruggewonnen GB en niet-verwerkte (gekoppelde) schijven samen
  - `-CheckHost` controleert of de ingebouwde compressie van FSLogix bij afmelden kan draaien (versie, `VHDCompactDisk`, `defragsvc`, dynamische schijven)

- Sessiehost-image ([`Update-SessionHostImage.ps1`](scripts/RDS/Update-SessionHostImage.ps1)) — maakt een Windows 11 multi-session-image of AVD-host geschikt voor de nieuwe Teams, de nieuwe Outlook en Copilot met FSLogix, zonder FSLogix te wijzigen:
  - Controleert WebView2, de AppX-frameworks waar de apps van afhangen, klaargezette builds en afwijkingen per gebruiker, Teams op AVD (SlimCore, de WebRTC-redirector die op 1 oktober 2026 met pensioen ging), Shared Computer Activation en de aanmeldbroker
  - Werkt Teams, Outlook, Copilot, de vergaderinvoegtoepassing en WebView2 bij elke run bij naar hun nieuwste build (zelfupdate van Teams alleen uit waar FSLogix dat nodig heeft) en herstelt de apps via `Repair-AppxPackageStore.ps1` en `Update-TeamsClient.ps1`; `-ComputerName` vergelijkt de hele pool, `-ForCapture` controleert of Sysprep kan

- App-watchdog ([`Watch-M365Apps.ps1`](scripts/RDS/Watch-M365Apps.ps1)) — een geplande taak (System) die de nieuwe Teams, de nieuwe Outlook, Copilot, Knipprogramma (Snipping Tool) en Foto's (Photos) test met ons eigen account (`itceadmin`) op een sessiehost:
  - Controleert of de host de apps klaarzet, en per aangemeld account of elke app geregistreerd en intact is en in die sessie echt start
  - Controleert ook elke andere aangemelde gebruiker, en elke app die een gebruiker niet kon openen (TWinUI 5961) of waarvan de registratie mislukte (AppX 401/404), en registreert die opnieuw in de eigen sessie van die gebruiker zonder venster - nooit terwijl hij bij hem draait, nooit een reset; elke melding noemt de gebruiker
  - Herstelt de host via `Repair-AppxPackageStore.ps1 -Provision` (met een afkoelperiode) en ons eigen account door de app opnieuw te registreren of te resetten, zonder sessies van klanten aan te raken; meldt `repaired` / `repair-failed` / `recovered` als JSON aan een n8n-webhook
  - Vóór een herstel: verzamelt het bewijs met `Get-M365AppsLog.ps1` en meldt `repairing` aan n8n, met elke gebruiker erin; daarna opent hij de app voor een gebruiker die hem probeerde te openen
  - Meldt elke crash en hang van de drie apps op de host (Application Error 1000 / Application Hang 1002), ook die van klanten, gegroepeerd per app, module en foutcode

- App-logverzamelaar ([`Get-M365AppsLog.ps1`](scripts/RDS/Get-M365AppsLog.ps1)) — alleen lezend, na een klacht: per gebruiker wat er geregistreerd is en draait, de AppX-/AppReadiness-/FSLogix-events, register en logs, en de taak, status en logs van de watchdog — afgezet tegen waar de watchdog op zou uitkomen, met zijn blinde vlekken (zoals de unified Copilot-app); één zip
- Hostherstel in één keer ([`Repair-M365AppsHost.ps1`](scripts/RDS/Repair-M365AppsHost.ps1)) — op een host met de watchdog: FSLogix `InstallAppxPackages = 0` (met back-up), de package store en Teams / Outlook op de nieuwste build, een watchdog-run als test, een voor/na per app en gebruiker, en of een herstart nodig is (`-Restart` als er niemand is aangemeld)
- Watchdog-installer ([`Install-M365AppsWatchdog.ps1`](scripts/RDS/Install-M365AppsWatchdog.ps1)) — installeert of werkt de watchdog, zijn hulpscripts en `Repair-M365AppsHost.ps1` bij op één host of de pool via remoting, met behoud van de webhook en instellingen van elke host, bestanden gecontroleerd op SHA-256; desgewenst daarna een controle of herstel per host

---

### 📊 Rapportage

📂 Map: [`Reporting/`](scripts/Reporting/readme.nl.md)

#### Rapport laatste aanmelding van computers

De datum van de laatste aanmelding rapporteren voor alle computerobjecten in een of meer OU's en exporteren naar CSV.

- Bevraagt Active Directory naar computers in opgegeven OU's (bv. `OU=Laptops`, `OU=Computers`)
- Twee nauwkeurigheidsmodi: `LastLogonTimestamp` (snel, maximaal 14 dagen vertraging) of `-AllDCs` (bevraagt elke DC naar de exacte `LastLogon`)
- Vier statussen: **Active** · **Active (pwd recent)** · **Stale** · **Never** · **Disabled**
- `Active (pwd recent)`: apparaat dat ten onrechte als verouderd is gemarkeerd door de replicatievertraging van 14 dagen — een `PasswordLastSet` van minder dan 35 dagen bevestigt dat de machine online is (computeraccounts wisselen hun wachtwoord automatisch zo'n elke 30 dagen)
- CSV-kolommen: Name, Status, Enabled, LastLogon, DaysSinceLogon, PasswordLastSet, DaysSincePasswordSet, OS, IPv4, OU-pad, Created, Description
- Ondersteunt meerdere OU's in één run; `-IncludeDisabled` om uitgeschakelde objecten mee te nemen

#### SharePoint-rechtenrapport

**[Get-SharePointPermissionsReport.ps1](scripts/Reporting/Get-SharePointPermissionsReport.ps1)** — wie bij welke SharePoint kan, via welke groep, op welk niveau. Alleen-lezen: elke aanroep die het doet is een GET.

- Begint met één geconsolideerd overzicht — één rij per persoon per site, met de groep waarlangs de toegang loopt en het niveau dat die geeft. Toekenningen en lidmaatschap staan anders in aparte rapporten, en "Site Owners heeft Full Control" plus "Site Owners bevat vijf mensen" is nog geen antwoord
- Daaronder: sitecollectiebeheerders, roltoewijzingen op web/lijst/item, onderbroken overerving, SharePoint-groepen met hun leden, Entra-groepen herleid tot transitief lidmaatschap, deellinks met hun soort, externe en gastprincipals, toekenningen aan `Everyone`
- Een item wordt alleen als eigen bereik gerapporteerd als het unieke rechten heeft, zodat het rapport de rechtenstructuur in kaart brengt in plaats van per bestand een rij te herhalen
- Roltoewijzingen zijn niet leesbaar via Graph en vallen niet onder de rollen Read/Write/Manage van SharePoint, dus het maakt een kortlevende app met certificaat en `Sites.FullControl.All` aan en verwijdert die weer. Een clientgeheim werkt niet — SharePoint Online weigert app-only-tokens op basis van een geheim
- `-Excel` schrijft één werkmap met een werkblad per rapport plus kant-en-klare draaitabellen; de CSV's worden altijd geschreven en de werkmap wordt daaruit opgebouwd
- Hervat na een onderbreking vanaf de laatst voltooide lijst, en meldt aan het eind of elk bereik ook echt gelezen kon worden

#### SharePoint-opslagrapport

**[Get-SharePointStorageReport.ps1](scripts/Reporting/Get-SharePointStorageReport.ps1)** — tenantbrede opslag per site, bibliotheek, versiegeschiedenis en prullenbak, de langste paden getoetst aan de limieten van SharePoint en Windows, met totalen per sitecollectie die vergelijkbaar zijn met het beheercentrum.

#### SharePoint-versies opschonen

**[Remove-SharePointFileVersionsByDate.ps1](scripts/Reporting/Remove-SharePointFileVersionsByDate.ps1)** — bestandsversies rapporteren (en met `-Apply` verwijderen) die ouder zijn dan een grensdatum. De huidige versie blijft altijd behouden.

#### Licentierapport

📂 Map: [`Reporting/Licensing/`](scripts/Reporting/Licensing/readme.nl.md)

Generator voor het maandelijkse licentie- en Azure-kostenrapport.

- Combineert factuurgegevens van Pax8 (CSV) en Ingram (Excel) tot één opgemaakte Excel
- Tabblad per klant met Azure-verbruik, licenties en een uitsplitsing van Acronis
- Overzichtstabblad met totalen en marge per klant
- PowerShell-launcher met controle vooraf
- Optionele geplande taak in Windows (draait op de 6e van elke maand)

---

### 🖥️ Infrastructuur en apparaten

#### USB-installatietoolkit

📂 Map: [`Deployment/`](scripts/Deployment/readme.nl.md)

USB-toolkit voor Windows-installatie en Autopilot-inschrijving tijdens OOBE.

- Interactief menu (Apparaatbeheer, Autopilot, AD-join, apparaat hernoemen, productcode, Windows Update, herstarten)
- Browser voor klantinstallaties vanuit het menu van de USB-toolkit:
  - Lokale map `Install` per klant (`D`)
  - Netwerkshare uit `INSTALL_SHARE` in `start.local.cmd` per klant (`E`)
- Kopieer voor de lokale optie `D` zowel [`Browse-InstallScripts.ps1`](scripts/Deployment/Browse-InstallScripts.ps1) als de volledige map `Install` naast [`start.bat`](scripts/Deployment/start.bat)
- Vóór de opties `D` en `E` maakt of werkt de toolkit de lokale beheerder `LocalAdmin` bij met het wachtwoord uit `start.local.cmd` (verborgen gevraagd als het ontbreekt), voegt die toe aan `Administrators`, en zet de OOBE-overslaanvlaggen
- Verhoogt zichzelf, OOBE-compatibel via Shift+F10
- Gesplitste "Alles in één": `A` = Intune (Hernoemen + Autopilot + Update), `C` = AD (Hernoemen + Domein-join + Update)

#### Audiobeheer

📂 Map: [`Device/audio/`](scripts/Device/audio/readme.nl.md)

Drie scripts die samenwerken om interne microfoons op endpoints te detecteren, uit te schakelen en weer terug te draaien — uitgerold via NinjaOne.

| Script | Doel |
|---|---|
| [`detect-audiodevices.ps1`](scripts%5CDevice%5Caudio%5Cdetect-audiodevices.ps1) | Inventaris van alle audio-endpoints op het toestel |
| [`Disable-internalmic.ps1`](scripts%5CDevice%5Caudio%5CDisable-internalmic.ps1) | Interne microfoon(s) uitschakelen, headsets worden overgeslagen |
| [`Rollback-InternalMic.ps1`](scripts%5CDevice%5Caudio%5CRollback-InternalMic.ps1) | Eerder uitgeschakelde interne microfoons weer activeren |

**NinjaOne-uitrol (alle drie de scripts):**

| Instelling | Waarde |
|---|---|
| Run as | **SYSTEM** |
| Scriptparameters | _(geen)_ |
| Vereist custom field | `AudioDeviceInventory` (device, tekstveld/textarea) |
| Exitcode | `0` = succes · `1` = fout (script gemarkeerd als mislukt) |

> Het custom field `AudioDeviceInventory` moet als custom field op apparaatniveau in NinjaOne zijn aangemaakt voordat je de scripts uitrolt. De uitvoer van elk script wordt daarin weggeschreven via `Ninja-Property-Set AudioDeviceInventory`.

#### Tijdsynchronisatie

📂 Map: [`Device/Time sync/`](scripts/Device/Time%20sync/readme.nl.md)

- De Windows Time-service herstarten en synchronisatie afdwingen

#### Windows opschonen

📂 Map: [`Device/`](scripts/Device/readme.nl.md)

Grondige opschoning van schijfruimte voor Windows-endpoints.

- Schoont tijdelijke mappen van gebruiker/systeem op, de downloadcache van Windows Update, de cache van Delivery Optimization, Prefetch, geheugendumps, WER-wachtrijen, de miniatuurcache, de DirectX-shadercache, de Prullenbak, browsercaches (Edge, Chrome, Firefox) en logboeken
- Opschoning van het DISM-componentarchief (`/StartComponentCleanup /ResetBase`) na Windows-updates
- DNS-cache leegmaken
- Standaard een proefdraai — toont de terug te winnen ruimte per categorie zonder iets te verwijderen
- Draai met `-Apply` om echt op te schonen; afzonderlijke categorieën kun je overslaan met `-SkipBrowserCache`, `-SkipEventLogs`, `-SkipDism`, `-SkipRecycleBin`
- Exporteert een CSV-rapport met vrijgemaakte bytes per categorie naar `C:\Temp\`

#### OEM-bloatware verwijderen

📂 Map: [`Device/`](scripts/Device/readme.nl.md)

- Detecteert de fabrikant van het apparaat (HP/Lenovo/Dell) en verwijdert bekende OEM-bloatware via `winget`, plus een generieke lijst van consumentenapps uit de Microsoft Store (Xbox, Solitaire, Bing News/Weather, Cortana, Clipchamp)
- Standaard een proefdraai; `-Apply` om echt te verwijderen. CSV-rapport van gevonden/verwijderde apps naar `C:\Temp\`

#### Clouddrives koppelen

📂 Map: [`Device/DriveMapping/`](scripts/Device/DriveMapping/readme.nl.md)

- Koppelt documentbibliotheken van SharePoint/OneDrive via WebDAV (`net use`) aan vaste stationsletters, voor gebruik als aanmeldscript per gebruiker (Intune Win32-app of geplande taak)
- Gestuurd door een mappings-CSV (`DriveLetter`, `Url`, optioneel `Label`); standaard een proefdraai, `-Apply` om echt te koppelen
- Geen opgeslagen referenties — steunt op de bestaande tenantsessie van de aangemelde gebruiker (net als WebDAV-toegang via de browser)

#### Tijdelijke schijf en pagefile (Azure / AVD)

📂 Map: [`Device/TempDisk/`](scripts/Device/TempDisk/readme.nl.md)

Twee scripts die de vluchtige tijdelijke schijf (`D:`) van een Azure-VM of AVD-sessiehost op zijn plaats houden, en de pagefile erop.

| Script | Doel |
|---|---|
| [`Init-TempDisk.ps1`](scripts/Device/TempDisk/Init-TempDisk.ps1) | De tijdelijke schijf herstellen als `D:` en de pagefile erop configureren |
| [`Register-InitTempDiskTask.ps1`](scripts/Device/TempDisk/Register-InitTempDiskTask.ps1) | Dat script op het apparaat installeren en het bij elke opstart als SYSTEM uitvoeren |

- De tijdelijke schijf wordt gewist bij elke deallocate, resize of verhuizing naar een andere host — en Windows leest de pagefileconfiguratie bij het opstarten, dus een pagefile op een stationsletter die er bij het opstarten niet is, wordt nooit aangemaakt en de machine pagineert weer op `C:`
- Herstelt het volume (alleen RAW-schijven — een schijf die nog partities heeft, wordt gemeld en nooit geformatteerd), verplaatst een optisch station weg van `D:` als het in de weg zit, laat de pagefile dan naar `D:\pagefile.sys` wijzen en verwijdert de vermelding voor elk ander station
- Windows leest die configuratie alleen bij het opstarten, dus `-RestartIfNeeded` (wat de opstarttaak gebruikt) herstart de machine één keer als dat het enige is wat nog rest - nooit na een mislukte run, nooit terwijl er iemand is aangemeld, en hooguit één keer per uur. Het aftellen geldt alleen als er iemand is aangemeld om het te zien; bij het opstarten herstart het binnen enkele seconden
- `-CheckOnly` rapporteert zonder iets te wijzigen (exitcode `2` = er is werk te doen); `-WhatIf` doorloopt de hele flow; `-Quiet` houdt een gezonde opstart stil

#### Printers vanuit JSON

📂 Map: [`Device/Printer/`](scripts/Device/Printer/readme.nl.md)

| Script | Doel |
|---|---|
| [`Export-Printer.ps1`](scripts/Device/Printer/Export-Printer.ps1) | De printers van een machine exporteren - instellingen als JSON-bestand, drivers, volledige printtickets - naar één zip in `C:\Temp`, klaar voor `Install-Printer.ps1` |
| [`New-PrinterGroup.ps1`](scripts/Device/Printer/New-PrinterGroup.ps1) | Eén AD- of Entra ID-beveiligingsgroep per printer (`SG-U-PRINTM-<printer>`) vanuit een printer x gebruiker-matrix, en de groeps-SID's als rechten in `printers.json` |
| [`Install-Printer.ps1`](scripts/Device/Printer/Install-Printer.ps1) | Printerdrivers (gedownload van GitHub) en printers installeren zoals beschreven in een JSON-bestand |

- Eén JSON zegt welke drivers er zijn, waar elk vandaan komt — een GitHub-release-asset, een map in een GitHub-repository, een willekeurige https-URL of een share — en welke TCP/IP-printers ze gebruiken. `-Printer` kiest een deel ervan
- Downloadt alleen wat ontbreekt of ouder is dan de `version` in de JSON; optionele `sha256`, controle van de catalogushandtekening, daarna `pnputil /add-driver /install` + `Add-PrinterDriver`, poort, printer en afdrukstandaarden (duplex, kleur, papierformaat). `"ensure": "absent"` verwijdert een printer
- Gehard zodat een run niet half kan mislukken: de hele JSON en elke INF worden gevalideerd voordat er iets verandert, één run tegelijk per machine, een vastgelopen spooler wordt herstart en de stap opnieuw geprobeerd, de JSON van een URL wordt als terugval bewaard, en een schone run schrijft een confighash onder `HKLM:\SOFTWARE\M365-Scripts\InstallPrinter` voor detectie
- Gemaakt voor de eerste opstart van een server of sessiehost uit een golden image: wacht op de Print Spooler en probeert downloads opnieuw terwijl het netwerk opkomt (`-WaitSeconds`), start zichzelf opnieuw als 64-bit, en is idempotent zodat het ook bij elke opstart kan draaien
- `-CheckOnly` rapporteert zonder iets te wijzigen (exitcode `2` = er is werk te doen); `-WhatIf` doorloopt de hele flow; `-Quiet` houdt een host die in orde is stil

---

### 🔧 Eigen tools

#### Beheer van Windows-apparaten

📂 Map: [`Device/`](scripts/Device/readme.nl.md)

Scripts voor het beheren en onderhouden van Windows-apparaten.

**[Invoke-WindowsActivation.ps1](scripts/Device/Invoke-WindowsActivation.ps1)** — Windows activeren of licentie-instellingen beheren:
- Een retail- of generieke KMS-productcode installeren (`-ProductKey`)
- Een KMS-activeringsserver van het bedrijf configureren (`-KmsServer`, `-KmsPort`)
- Online of KMS-activering starten (`-Activate`)
- Activeringsstatus tonen via WMI en `slmgr /dli` (`-Status`)
- De productcode verwijderen vóór een reimage of licentieoverdracht (`-RemoveKey`)
- De teller van de respijtperiode resetten (`-ReArm`, max. ~3-5x per installatie)
- Standaard met bevestigingsvragen; gebruik `-Force` om ze over te slaan

**NinjaOne-uitrol:**

| Instelling | Waarde |
|---|---|
| Run as | **Administrator** |
| Custom fields | _(geen — uitvoer via console/scriptlog)_ |
| Exitcode | `0` = succes · `1` = fout |

> **Let op:** `-RemoveKey` en `-ReArm` vragen interactieve bevestiging. Voeg altijd `-Force` toe wanneer je deze via NinjaOne uitvoert, anders blijft het script hangen.

Veelgebruikte NinjaOne-scriptparameters:

| Scenario | Parameters |
|---|---|
| Status controleren | `-Status` |
| KMS-activatie | `-KmsServer kms.bedrijf.local -Activate -Status` |
| KMS met afwijkende poort | `-KmsServer kms.bedrijf.local -KmsPort 2500 -Activate` |
| Retail key installeren + activeren | `-ProductKey XXXXX-XXXXX-XXXXX-XXXXX-XXXXX -Activate -Status` |
| Key verwijderen (voor reimage) | `-RemoveKey -Force` |
| Grace period resetten | `-ReArm -Force` |

**[Invoke-WindowsCleanup.ps1](scripts/Device/Invoke-WindowsCleanup.ps1)** — terug te winnen schijfruimte scannen en eventueel vrijmaken:
- Tijdelijke bestanden van gebruiker + systeem, Windows Update-cache, Delivery Optimization, Prefetch
- Geheugendumps, WER-wachtrijen, miniatuur-/DirectX-shadercache, lettertypecache
- Prullenbak, browsercaches (Edge/Chrome met meerdere profielen + Firefox)
- Logboeken, DISM-componentarchief (`/StartComponentCleanup /ResetBase`)
- Applicatie- en systeemlogs: dynamische scan van heel C:\ op mappen `logs`/`log`/`logging`
- Standaard een proefdraai; gebruik `-Apply` om te verwijderen. Samenvatting per categorie met de vrijgemaakte ruimte

**[Invoke-LinuxCleanup.sh](scripts/Linux/Invoke-LinuxCleanup.sh)** — hetzelfde voor een Debian/Ubuntu-server, 3CX Phone System inbegrepen (bash, als root op de server; 📂 [`Linux/`](scripts/Linux/readme.nl.md)):
- APT-cache, `autoremove` (oude kernels), achtergebleven pakketconfiguratie, uitgeschakelde snap-revisies
- systemd-journal, geroteerde logs in `/var/log`, crashdumps, `/tmp`, gebruikerscaches en prullenbakken, optioneel Docker (`--docker`)
- Met 3CX geïnstalleerd: 3CX-logs, en back-ups voorbij de nieuwste N (`--keep-backups`); opnames worden alleen gerapporteerd, nooit verwijderd
- Standaard een proefdraai, `--apply` om te verwijderen, `--check-only` voor monitoring (exitcode `2` als er werk is)

**[Repair-AppxPackageStore.ps1](scripts/Device/Repair-AppxPackageStore.ps1)** — AppX-pakketten repareren (Teams, nieuwe Outlook, elk ander pakket) die falen met `0x80070490` / "Deployment Register operation ... from:  (AppxManifest.xml)":
- Stelt registraties vast waarvan de bestanden weg zijn, geprovisioneerde kopieën zonder bestanden, en verweesde vermeldingen in `AppxAllUserStore` (geen profiel, geen bestanden, geen manifest)
- Leest op FSLogix-hosts de fouten van `Microsoft-FSLogix-Apps`: welke exacte versie de profielen vragen tegenover wat deze host provisioneert, de FSLogix-build, `InstallAppxPackages`, ODFC `IncludeTeams`, en het AppX-installatiebeleid
- Somt **elke** app op die de afgelopen `-Days` dagen niet kon installeren, bijwerken of registreren (AppX-implementatielog + FSLogix-log), met de betekenis van elke foutcode
- Repareert in een vaste volgorde — deprovisioneren, opnieuw registreren, verwijderen, en dan elke registersleutel naar `.reg` back-uppen voordat hij wordt verwijderd — en leest alles terug; `-Provision` zet Teams / nieuwe Outlook voor alle gebruikers terug met het eigen installatieprogramma van Microsoft, of met `-UseWinget` via winget; `-WingetId` doet hetzelfde voor elke andere app
- `-CheckOnly` wijzigt niets; met `-Name '*'` worden systeem-/frameworkpakketten en Deprovisioned-markeringen nooit aangeraakt

#### DNS-beheer

📂 Map: [`DNS/`](scripts/DNS/readme.nl.md)

Scripts voor het beheren van DNS-records in Active Directory-geïntegreerde DNS-zones.

- Openbare DNS-records opzoeken via Google DNS (dig) en ze als A- of CNAME-records importeren in AD DNS
- Standaard een proefdraai — toont wat er zou worden aangemaakt voordat het wordt toegepast
- Idempotent — slaat records over die al bestaan

---

### ☁️ Azure-infrastructuur

📂 Map: [`Azure/`](scripts/Azure/readme.nl.md)

Scripts die zich via de module `Az` rechtstreeks op Azure IaaS richten — niet op de M365-tenant, en niet opgenomen in [`menu.ps1`](menu.ps1).

- **[Azure-NVMe-Conversion.ps1](scripts/Azure/VM/Azure-NVMe-Conversion.ps1)** — meegeleverd script van derden (Microsoft, MIT-licentie, uit `Azure/SAP-on-Azure-Scripts-and-Utilities`) dat het type schijfcontroller van een VM omzet tussen SCSI en NVMe, inclusief controles en correcties van de driverbereidheid in het gastbesturingssysteem voor zowel Windows- als Linux-gasten
- **[Search-AADDSUserActivity.ps1](scripts/Azure/Search-AADDSUserActivity.ps1)** — doorzoekt alle audittabellen van Azure AD Domain Services in Log Analytics voor één gebruiker in één `union`-query, in plaats van te gokken in welke tabel een gebeurtenis terechtkwam

---

### 🗄️ Herschreven legacy-toolkits

Een inmiddels uitgefaseerde interne PowerShell-repo (en twee geforkte GitHub-toolkits van derden die erin waren opgenomen) is script voor script doorgelicht en gemoderniseerd naar de huisstijl van deze repo — Graph/Exchange Online in plaats van de uitgefaseerde modules `MSOnline`/`AzureAD`, standaard een proefdraai met `-Apply` voor alles wat iets wijzigt, geen hardgecodeerde klantgegevens of geheimen. Geen van deze scripts is opgenomen in [`menu.ps1`](menu.ps1) — het zijn audit-, rapportage- en inrichtingsscripts die bedoeld zijn om rechtstreeks uit te voeren, volgens hetzelfde patroon als [`scripts/RDS/`](scripts/RDS/readme.nl.md), [`scripts/Azure/`](scripts/Azure/readme.nl.md) en [`scripts/Network/UniFi/`](scripts/Network/UniFi/readme.nl.md). Elke map heeft een eigen readme met volledige documentatie van parameters en gebruik.

| Map | Bron | Omvat |
|--------|--------|--------|
| [`TenantOnboarding/`](scripts/TenantOnboarding/readme.nl.md) | Interne toolkit voor tenantinrichting | Inrichten van nieuwe tenants (break-glass-beheerder, baselinegroepen/Intune-toewijzing), multi-tenant-/GDAP-rapportage van licenties + break-glass-wachtwoorden, uitrol van Win32-/Chocolatey-apps, apparaatconfiguratie (energiebeheer kiosk, Office verwijderen, indeling Startmenu), OneDrive-beheer, gebruikersbeheer via dynamische DG's/featuregroepen |
| [`Office365Toolkit/`](scripts/Office365Toolkit/readme.nl.md) | Fork van [`directorcia/Office365`](https://github.com/directorcia/Office365) (CIAOPS) | Secure Score-rapportage, opschonen van toestemmingen voor enterprise-apps, aanmeldblokkade voor gedeelde mailboxen, EOP-baseline, audits van mailboxhygiëne/doorstuurrisico, zoeken in het Unified Audit Log, inventaris van Intune-beleid |
| [`PatronToolkit/`](scripts/PatronToolkit/readme.nl.md) | Fork van [`directorcia/patron`](https://github.com/directorcia/patron) | MFA-registratie + export van CA-beleid, audits van toestemmingen voor enterprise-apps + verdachte inboxregels + gebundelde beveiligingswaarschuwingen, geconsolideerde e-mailbeveiligingsstatus + controles van mailboxauditing, SPF-/DMARC-validatie, rapporten van Intune-beleidstoewijzingen + Autopilot-apparaten, message trace, deelconfiguratie van SharePoint, Teams-configuratierapport |
| [`LegacyUtilities/`](scripts/LegacyUtilities/readme.nl.md) | Interne toolkit (diverse kleine scripts) | Rechten op mailboxmappen/gedelegeerde toegang, gedeelde mailboxen/contactpersonen in bulk aanmaken, contactsynchronisatie, opruimen van dubbele mailitems, lidmaatschap van M365-groepen, back-up van CA-beleid, klonen van Teams/Planner, stationskoppeling voor Azure Files, apparaataanpassingen voor NumLock/werkstation vergrendelen, inrichten van Workspace 365-omgevingen |

Beide GitHub-forks zijn functie voor functie doorgelicht in plaats van 1-op-1 overgezet — bijna identieke rapportagescripts met één doel zijn samengevoegd tot minder, goed geparametriseerde scripts, en functies die elders in deze repo al gedekt waren, zijn overgeslagen in plaats van gedupliceerd (zie de readme van elke map voor de volledige lijst van overgeslagen onderdelen en de motivering). Alle code is een nieuwe implementatie in de stijl van deze repo, niet gekopieerd uit de bronprojecten.

---

## Repositorystructuur

Elke map heeft een eigen [`readme.md`](readme.md) — deze boom is een plattegrond; volg de links voor de volledige documentatie van parameters en gebruik.

<pre>
<a href="readme.nl.md">M365-Scripts/</a>
├── <a href=".github/workflows/ci.yml">.github/workflows/ci.yml</a>         ← CI: syntax, analyzer, links, gegenereerde docs, ShellCheck
├── <a href=".gitignore">.gitignore</a>
├── <a href=".vscode">.vscode/</a>
│   └── <a href=".vscode/settings.json">settings.json</a>
├── <a href="load.ps1">load.ps1</a>                         ← Startpunt: inrichting bij eerste start + start het menu
├── <a href="menu.ps1">menu.ps1</a>                         ← Interactieve launcher (alle scripts + M365-functies)
├── <a href="readme.nl.md">readme.md</a>
└── <a href="scripts/readme.nl.md">scripts/</a>
    ├── <a href="scripts/readme.nl.md">readme.md</a>                    ← Index van alle categorieën hieronder
    ├── <a href="scripts/INDEX.md">INDEX.md</a>                     ← Elk script van A tot Z met zijn map (gegenereerd)
    ├── <a href="scripts/Azure/readme.nl.md">Azure/</a>                        ← richt zich rechtstreeks op Azure IaaS via Az, niet op de M365-tenant
    │   ├── <a href="scripts/Azure/readme.nl.md">readme.md</a>
    │   └── <a href="scripts/Azure/VM/readme.nl.md">VM/</a>
    │       ├── <a href="scripts/Azure/VM/readme.nl.md">readme.md</a>
    │       └── <a href="scripts/Azure/VM/Azure-NVMe-Conversion.ps1">Azure-NVMe-Conversion.ps1</a>   ← meegeleverd (Microsoft, MIT) — conversie van de schijfcontroller SCSI/NVMe
    ├── <a href="scripts/Entra/readme.nl.md">Entra/</a>
    │   ├── <a href="scripts/Entra/readme.nl.md">readme.md</a>
    │   ├── <a href="scripts/Entra/Set-UserManager.ps1">Set-UserManager.ps1</a>
    │   ├── <a href="scripts/Entra/Remove-M365Users.ps1">Remove-M365Users.ps1</a>
    │   ├── <a href="scripts/Entra/New-M365User.ps1">New-M365User.ps1</a>
    │   ├── <a href="scripts/Entra/Import-M365Users.ps1">Import-M365Users.ps1</a>
    │   ├── <a href="scripts/Entra/Get-M365UserLicenses.ps1">Get-M365UserLicenses.ps1</a>
    │   ├── <a href="scripts/Entra/Import-ConditionalAccessBaseline.ps1">Import-ConditionalAccessBaseline.ps1</a>
    │   └── <a href="scripts/Entra/Test-M365GroupMembership.ps1">Test-M365GroupMembership.ps1</a>   ← eigenaren en leden van M365-groepen / Teams auditen
    ├── <a href="scripts/Exchange/readme.nl.md">Exchange/</a>
    │   ├── <a href="scripts/Exchange/readme.nl.md">readme.md</a>
    │   ├── <a href="scripts/Exchange/Migrate-Calendar.ps1">Migrate-Calendar.ps1</a>
    │   ├── <a href="scripts/Exchange/Convert-SharedCalendarToResource.ps1">Convert-SharedCalendarToResource.ps1</a>  ← gedeelde agenda in de mailbox van een gebruiker → eigen ruimte-/apparatuurmailbox
    │   ├── <a href="scripts/Exchange/Move-SharedCalendar.ps1">Move-SharedCalendar.ps1</a>  ← alles in één: zoeken op trefwoord + omzetten + wie moet overstappen
    │   ├── <a href="scripts/Exchange/Set-Calendar-rights.ps1">Set-Calendar-rights.ps1</a>
    │   ├── <a href="scripts/Exchange/Set-Distributionlist-dynamic-static.ps1">Set-Distributionlist-dynamic-static.ps1</a>
    │   ├── <a href="scripts/Exchange/Move-InboxToArchive.ps1">Move-InboxToArchive.ps1</a>
    │   ├── <a href="scripts/Exchange/Restore-MailboxMessages.ps1">Restore-MailboxMessages.ps1</a>  ← mail terugzetten die op een datum is verplaatst/verwijderd, en wie het deed
    │   ├── <a href="scripts/Exchange/Send-MailboxForward.ps1">Send-MailboxForward.ps1</a>  ← mailbox doorsturen: regel voor nieuwe mail + de afgelopen N dagen
    │   ├── <a href="scripts/Exchange/Test-CalendarPermissions.ps1">Test-CalendarPermissions.ps1</a>
    │   ├── <a href="scripts/Exchange/Get-CalendarMappings.ps1">Get-CalendarMappings.ps1</a>  ← waar elke agenda in Outlook is toegevoegd, naast de rechten erachter
    │   ├── <a href="scripts/Exchange/Test-MailboxPermissions.ps1">Test-MailboxPermissions.ps1</a>
    │   ├── <a href="scripts/Exchange/Test-DistributionGroupPermissions.ps1">Test-DistributionGroupPermissions.ps1</a>
    │   ├── <a href="scripts/Exchange/Test-DkimConfig.ps1">Test-DkimConfig.ps1</a>
    │   ├── <a href="scripts/Exchange/Get-ExternalForwards.ps1">Get-ExternalForwards.ps1</a>
    │   ├── <a href="scripts/Exchange/Get-MailboxSizes.ps1">Get-MailboxSizes.ps1</a>
    │   └── <a href="scripts/Exchange/Get-DistributionGroupMembers.ps1">Get-DistributionGroupMembers.ps1</a>  ← wie in welke distributielijst zit, als Excel-werkmap voor de klant
    ├── <a href="scripts/Graph/readme.nl.md">Graph/</a>
    │   ├── <a href="scripts/Graph/readme.nl.md">readme.md</a>
    │   └── <a href="scripts/Graph/logic-permissies.ps1">logic-permissies.ps1</a>     ← een Graph-approl toekennen aan de managed identity van een Logic App
    ├── <a href="scripts/Intune/readme.nl.md">Intune/</a>
    │   ├── <a href="scripts/Intune/readme.nl.md">readme.md</a>
    │   ├── <a href="scripts/Intune/Compare-IntuneConfig.ps1">Compare-IntuneConfig.ps1</a>  ← drift van de Intune-config t.o.v. een MSP-baselineback-up (IntuneBackupAndRestore)
    │   ├── <a href="scripts/Intune/Get-Autopilot/readme.nl.md">Get-Autopilot/</a>
    │   │   ├── <a href="scripts/Intune/Get-Autopilot/readme.nl.md">readme.md</a>
    │   │   ├── <a href="scripts/Intune/Get-Autopilot/Get-WindowsAutoPilotInfo.ps1">Get-WindowsAutoPilotInfo.ps1</a>
    │   │   └── <a href="scripts/Intune/Get-Autopilot/GetAutoPilot.CMD">GetAutoPilot.CMD</a>
    │   ├── <a href="scripts/Intune/iOS-Compliance-Updater/readme.nl.md">iOS-Compliance-Updater/</a>
    │   │   ├── <a href="scripts/Intune/iOS-Compliance-Updater/readme.nl.md">readme.md</a>
    │   │   ├── <a href="scripts/Intune/iOS-Compliance-Updater/Update-iOSCompliancePolicy.ps1">Update-iOSCompliancePolicy.ps1</a>   ← hoofdscript (handmatig of als geplande taak)
    │   │   ├── <a href="scripts/Intune/iOS-Compliance-Updater/Setup.ps1">Setup.ps1</a>                        ← eenmalig: App Registration + config.json
    │   │   ├── <a href="scripts/Intune/iOS-Compliance-Updater/Install-ScheduledTask.ps1">Install-ScheduledTask.ps1</a>        ← wekelijkse geplande taak registreren
    │   │   └── <a href="scripts/Intune/iOS-Compliance-Updater/config.example.json">config.example.json</a>
    │   └── <a href="scripts/Intune/Desktop/readme.nl.md">Desktop/</a>                  ← bedrijfsachtergrond/-vergrendelscherm (het Office-thema staat in Custom Scripts/, zie hieronder)
    │       ├── <a href="scripts/Intune/Desktop/readme.nl.md">readme.md</a>
    │       ├── <a href="scripts/Intune/Desktop/Add%20Lockscreen%20to%20start%20and%20desktop/readme.nl.md">Add Lockscreen to start and desktop/</a>
    │       │   ├── <a href="scripts/Intune/Desktop/Add%20Lockscreen%20to%20start%20and%20desktop/readme.nl.md">readme.md</a>
    │       │   ├── <a href="scripts/Intune/Desktop/Add%20Lockscreen%20to%20start%20and%20desktop/add-lock.ps1">add-lock.ps1</a>               ← snelkoppeling "Lock Workstation" op de taakbalk
    │       │   └── <a href="scripts/Intune/Desktop/Add%20Lockscreen%20to%20start%20and%20desktop/add-shortcut-lock.ps1">add-shortcut-lock.ps1</a>
    │       ├── <a href="scripts/Intune/Desktop/RustDesk/readme.nl.md">RustDesk/</a>                 ← reserve voor hulp op afstand met je eigen server
    │       └── <a href="scripts/Intune/Desktop/Background/readme.nl.md">Background/</a>
    │           ├── <a href="scripts/Intune/Desktop/Background/readme.nl.md">readme.md</a>
    │           ├── <a href="scripts/Intune/Desktop/Background/Desktop/readme.nl.md">Desktop/</a>
    │           │   ├── <a href="scripts/Intune/Desktop/Background/Desktop/readme.nl.md">readme.md</a>
    │           │   ├── <a href="scripts/Intune/Desktop/Background/Desktop/Set-CorporateWallpaper.ps1">Set-CorporateWallpaper.ps1</a>  ← bedrijfsachtergrond via Intune (hashcontrole, PersonalizationCSP)
    │           │   └── <a href="scripts/Intune/Desktop/Background/Desktop/Remove-CorporateWallpaper.ps1">Remove-CorporateWallpaper.ps1</a>
    │           └── <a href="scripts/Intune/Desktop/Background/Lockscreen/readme.nl.md">Lockscreen/</a>
    │               ├── <a href="scripts/Intune/Desktop/Background/Lockscreen/readme.nl.md">readme.md</a>
    │               └── <a href="scripts/Intune/Desktop/Background/Lockscreen/Make-lockscreen.ps1">Make-lockscreen.ps1</a>         ← bedrijfsvergrendelscherm via Intune (gevalideerde download, PersonalizationCSP)
    ├── <a href="scripts/Device/readme.nl.md">Device/</a>
    │   ├── <a href="scripts/Device/readme.nl.md">readme.md</a>
    │   ├── <a href="scripts/Device/Invoke-WindowsActivation.ps1">Invoke-WindowsActivation.ps1</a> ← Windows activeren, productcode / KMS-server instellen
    │   ├── <a href="scripts/Device/Invoke-WindowsCleanup.ps1">Invoke-WindowsCleanup.ps1</a>    ← temp, cache, WU, DISM, browser, logboeken
    │   ├── <a href="scripts/Device/Clear-TempFiles.ps1">Clear-TempFiles.ps1</a>
    │   ├── <a href="scripts/Device/Remove-OemBloatware.ps1">Remove-OemBloatware.ps1</a>      ← HP/Lenovo/Dell- + generieke Store-bloatware verwijderen
    │   ├── <a href="scripts/Device/Repair-AppxPackageStore.ps1">Repair-AppxPackageStore.ps1</a>  ← AppX 0x80070490 repareren (verweesde store-vermeldingen, FSLogix-replay)
    │   ├── <a href="scripts/Device/Test-OpenVpnDiagnostics.ps1">Test-OpenVpnDiagnostics.ps1</a>  ← diagnose van OpenVPN Connect
    │   ├── <a href="scripts/Device/Update-TeamsClient.ps1">Update-TeamsClient.ps1</a>       ← nieuwe Teams + vergaderinvoegtoepassing bijwerken als er een nieuwere build is
    │   ├── <a href="scripts/Device/Update-TeamsClient.md">Update-TeamsClient.md</a>        ← hoe dat script stap voor stap beslist
    │   ├── <a href="scripts/Device/Update-TeamsClient-ITGlue.md">Update-TeamsClient-ITGlue.md</a> ← servicedeskversie (NL) om in IT Glue te plakken
    │   ├── <a href="scripts/Device/audio/readme.nl.md">audio/</a>
    │   │   ├── <a href="scripts/Device/audio/readme.nl.md">readme.md</a>
    │   │   ├── <a href="scripts/Device/audio/detect-audiodevices.ps1">detect-audiodevices.ps1</a>
    │   │   ├── <a href="scripts/Device/audio/Disable-internalmic.ps1">Disable-internalmic.ps1</a>
    │   │   └── <a href="scripts/Device/audio/Rollback-InternalMic.ps1">Rollback-InternalMic.ps1</a>
    │   ├── <a href="scripts/Device/DriveMapping/readme.nl.md">DriveMapping/</a>
    │   │   ├── <a href="scripts/Device/DriveMapping/readme.nl.md">readme.md</a>
    │   │   └── <a href="scripts/Device/DriveMapping/New-CloudDriveMapping.ps1">New-CloudDriveMapping.ps1</a>   ← SharePoint-/OneDrive-bibliotheken aan stationsletters koppelen (WebDAV)
    │   ├── <a href="scripts/Device/Printer/readme.nl.md">Printer/</a>
    │   │   ├── <a href="scripts/Device/Printer/readme.nl.md">readme.md</a>
    │   │   ├── <a href="scripts/Device/Printer/Export-Printer.ps1">Export-Printer.ps1</a>             ← printers, instellingen (JSON) en drivers van deze machine naar een zip
    │   │   ├── <a href="scripts/Device/Printer/Install-Printer.ps1">Install-Printer.ps1</a>            ← printerdrivers (van GitHub) + printers vanuit een JSON-bestand
    │   │   ├── <a href="scripts/Device/Printer/New-PrinterGroup.ps1">New-PrinterGroup.ps1</a>           ← één AD- of Entra ID-groep per printer vanuit een printer x gebruiker-matrix
    │   │   └── <a href="scripts/Device/Printer/printers.example.json">printers.example.json</a>          ← elk veld en elke driverbron
    │   ├── <a href="scripts/Device/TempDisk/readme.nl.md">TempDisk/</a>
    │   │   ├── <a href="scripts/Device/TempDisk/readme.nl.md">readme.md</a>
    │   │   ├── <a href="scripts/Device/TempDisk/Init-TempDisk.ps1">Init-TempDisk.ps1</a>              ← de vluchtige tijdelijke schijf herstellen als D: en de pagefile erop zetten
    │   │   └── <a href="scripts/Device/TempDisk/Register-InitTempDiskTask.ps1">Register-InitTempDiskTask.ps1</a>  ← dat script installeren en bij elke opstart als SYSTEM uitvoeren
    │   └── <a href="scripts/Device/Time%20sync/readme.nl.md">Time sync/</a>
    │       ├── <a href="scripts/Device/Time%20sync/readme.nl.md">readme.md</a>
    │       └── <a href="scripts/Device/Time%20sync/Restart-Time-Sync.ps1">Restart-Time-Sync.ps1</a>
    ├── <a href="scripts/Linux/readme.nl.md">Linux/</a>
    │   ├── <a href="scripts/Linux/readme.nl.md">readme.md</a>
    │   └── <a href="scripts/Linux/Invoke-LinuxCleanup.sh">Invoke-LinuxCleanup.sh</a>        ← bash: schijfopschoning voor Debian/Ubuntu, 3CX inbegrepen
    ├── <a href="scripts/Network/readme.nl.md">Network/</a>
    │   ├── <a href="scripts/Network/readme.nl.md">readme.md</a>
    │   ├── <a href="scripts/Network/Test-Ports.ps1">Test-Ports.ps1</a>
    │   ├── <a href="scripts/Network/Test-AuthNetworkDiagnostics.ps1">Test-AuthNetworkDiagnostics.ps1</a>   ← diagnose van authenticatie-/netwerkproblemen
    │   ├── <a href="scripts/Network/Test-FileIODiagnostics.ps1">Test-FileIODiagnostics.ps1</a>        ← bestands-I/O-test + realtime mapmonitor
    │   └── <a href="scripts/Network/UniFi/readme.nl.md">UniFi/</a>
    │       ├── <a href="scripts/Network/UniFi/readme.nl.md">readme.md</a>
    │       ├── <a href="scripts/Network/UniFi/UnifiApi.ps1">UnifiApi.ps1</a>                  ← gedeelde helper voor aanmelding/sessie (gedot-sourcet)
    │       ├── <a href="scripts/Network/UniFi/Get-UnifiNetworkReport.ps1">Get-UnifiNetworkReport.ps1</a>     ← HTML-rapport met netwerkdocumentatie
    │       └── <a href="scripts/Network/UniFi/Update-UnifiFirmware.ps1">Update-UnifiFirmware.ps1</a>       ← firmware-upgrades over sites heen oplijsten/starten
    ├── <a href="scripts/RDS/readme.nl.md">RDS/</a>
    │   ├── <a href="scripts/RDS/readme.nl.md">readme.md</a>
    │   ├── <a href="scripts/RDS/Get-FSlogix-errors.ps1">Get-FSlogix-errors.ps1</a>            ← diagnose van FSLogix- / Azure Files-profielen
    │   ├── <a href="scripts/RDS/Get-M365AppsLog.ps1">Get-M365AppsLog.ps1</a>               ← logverzamelaar: apps per gebruiker vs. de watchdog
    │   ├── <a href="scripts/RDS/Install-M365AppsWatchdog.ps1">Install-M365AppsWatchdog.ps1</a>      ← watchdog op de pool installeren/bijwerken, instellingen behouden
    │   ├── <a href="scripts/RDS/Invoke-FSLogixShrink.ps1">Invoke-FSLogixShrink.ps1</a>          ← FSLogix-profielschijven verkleinen, compressie controleren
    │   ├── <a href="scripts/RDS/New-OutlookBaselineGPO.ps1">New-OutlookBaselineGPO.ps1</a>        ← gebruikers-GPO: Outlook-baseline voor sessiehosts
    │   ├── <a href="scripts/RDS/Repair-M365AppsHost.ps1">Repair-M365AppsHost.ps1</a>           ← M365-apps op een host herstellen + testen, herstartoordeel
    │   ├── <a href="scripts/RDS/Test-OutlookSharedMailboxes.ps1">Test-OutlookSharedMailboxes.ps1</a>   ← gedeelde mailboxen blijven hangen in klassieke Outlook
    │   ├── <a href="scripts/RDS/Test-RDSDiagnostics.ps1">Test-RDSDiagnostics.ps1</a>           ← diagnose van mislukte RDP-/RDWeb-aanmeldingen
    │   ├── <a href="scripts/RDS/Update-SessionHostImage.ps1">Update-SessionHostImage.ps1</a>       ← Teams / Outlook / Copilot geschikt voor FSLogix op de image
    │   ├── <a href="scripts/RDS/Watch-M365Apps.ps1">Watch-M365Apps.ps1</a>                ← watchdog: Teams / Outlook / Copilot, herstel, n8n
    │   ├── <a href="scripts/RDS/Watch-M365Apps-ITGlue.md">Watch-M365Apps-ITGlue.md</a>    ← servicedeskversie (NL) om in IT Glue te plakken
    │   └── <a href="scripts/RDS/Watch-RDSLive.ps1">Watch-RDSLive.ps1</a>                 ← realtime monitor van sessies + licenties
    ├── <a href="scripts/SMTP/readme.nl.md">SMTP/</a>
    │   ├── <a href="scripts/SMTP/readme.nl.md">readme.md</a>
    │   ├── <a href="scripts/SMTP/testsmtp.ps1">testsmtp.ps1</a>
    │   └── <a href="scripts/SMTP/testsmtp_5min.ps1">testsmtp_5min.ps1</a>
    ├── <a href="scripts/Deployment/readme.nl.md">Deployment/</a>                   ← USB-installatietoolkit (OOBE / Autopilot)
    │   ├── <a href="scripts/Deployment/readme.nl.md">readme.md</a>
    │   ├── <a href="scripts/Deployment/start.bat">start.bat</a>
    │   ├── <a href="scripts/Deployment/autorun.inf">autorun.inf</a>
    │   └── <a href="scripts/Deployment/Browse-InstallScripts.ps1">Browse-InstallScripts.ps1</a>
    ├── <a href="scripts/DNS/readme.nl.md">DNS/</a>
    │   ├── <a href="scripts/DNS/readme.nl.md">readme.md</a>
    │   ├── <a href="scripts/DNS/Import-DnsRecords.ps1">Import-DnsRecords.ps1</a>   ← opzoeken via Google DNS + importeren in AD DNS
    │   └── <a href="scripts/DNS/example-records.csv">example-records.csv</a>
    ├── <a href="scripts/SharePoint/readme.nl.md">SharePoint/</a>
    │   ├── <a href="scripts/SharePoint/readme.nl.md">readme.md</a>
    │   ├── <a href="scripts/SharePoint/Find-SiteContent.ps1">Find-SiteContent.ps1</a>         ← een hele site doorzoeken (naam/pad/type/datum of volledige tekst) + de rechten op elke treffer rapporteren (PnP)
    │   ├── <a href="scripts/SharePoint/Search-SharePointContent.ps1">Search-SharePointContent.ps1</a> ← hetzelfde, tenantbreed via Graph app-only: delta + /permissions, deellinks en gasten (bestanden/mappen)
    │   ├── <a href="scripts/SharePoint/Restore-RecycleBinItems.ps1">Restore-RecycleBinItems.ps1</a>  ← verwijderde bestanden terugzetten uit een prullenbak: één site/OneDrive of tenantbreed (PnP, automatische app-registratie)
    │   ├── <a href="scripts/SharePoint/Trace-SharePointFile.ps1">Trace-SharePointFile.ps1</a>     ← waar is een bestand gebleven: hernoemingen, verplaatsingen, kopieën, verwijderingen (ook via een map) uit het auditlog, in Brusselse tijd
    │   ├── <a href="scripts/SharePoint/Revoke-SharePointUserAccess.ps1">Revoke-SharePointUserAccess.ps1</a> ← de toegang van één gebruiker op elk niveau intrekken, deellinks inbegrepen (rapporteert tenzij -Apply)
    │   ├── <a href="scripts/SharePoint/Set-SharePointFolderAccess.ps1">Set-SharePointFolderAccess.ps1</a> ← elke submap van een map een eigen Entra-groep + owners + persoonlijke mappen, iedereen anders eruit (rapporteert tenzij -Apply)
    │   ├── <a href="scripts/SharePoint/Test-SharePointAccessScripts.ps1">Test-SharePointAccessScripts.ps1</a> ← de twee toegangsscripts verifiëren zonder tenant (gedeeld auth-blok + intrekkingstrechter)
    │   └── <a href="scripts/SharePoint/Provisioning/readme.nl.md">Provisioning/</a>                ← een complete structuur inrichten vanuit één JSON-config (PnP + Graph)
    │       ├── <a href="scripts/SharePoint/Provisioning/readme.nl.md">readme.md</a>
    │       ├── <a href="scripts/SharePoint/Provisioning/SharePoint-Handleiding.md">SharePoint-Handleiding.md</a>      ← eindgebruikershandleiding (NL) om aan de klant te geven (sjabloon)
    │       ├── <a href="scripts/SharePoint/Provisioning/example.config.json">example.config.json</a>          ← voorbeeldmodel (CHANGEME) — klantconfigs ernaast worden door git genegeerd
    │       ├── <a href="scripts/SharePoint/Provisioning/Install-SharePointStructure.ps1">Install-SharePointStructure.ps1</a> ← alles in één run opbouwen, incl. (tijdelijke) app-registratie
    │       ├── <a href="scripts/SharePoint/Provisioning/SharePointStructure.Common.ps1">SharePointStructure.Common.ps1</a> ← gedeelde helpers (gedot-sourcet door elk script hier)
    │       ├── <a href="scripts/SharePoint/Provisioning/New-SharePointMetadata.ps1">New-SharePointMetadata.ps1</a>   ← termenset, sitekolommen, inhoudstypen (elke site in de config)
    │       ├── <a href="scripts/SharePoint/Provisioning/Set-SharePointLibraries.ps1">Set-SharePointLibraries.ps1</a>  ← bibliotheken/kanaalmappen, inhoudstypen, standaardwaarden, weergaven, groepsrechten
    │       ├── <a href="scripts/SharePoint/Provisioning/Update-SharePointShareStatus.ps1">Update-SharePointShareStatus.ps1</a> ← de kolom Deelstatus afleiden, overmatig delen markeren (exit 2)
    │       └── <a href="scripts/SharePoint/Provisioning/Test-SharePointStructure.ps1">Test-SharePointStructure.ps1</a> ← alleen-lezen driftcontrole t.o.v. de config (exit 2)
    ├── <a href="scripts/Teams/readme.nl.md">Teams/</a>
    │   ├── <a href="scripts/Teams/readme.nl.md">readme.md</a>
    │   └── <a href="scripts/Teams/Invoke-TeamsArchive.ps1">Invoke-TeamsArchive.ps1</a>  ← export + archivering van Teams/SharePoint (Graph, PS7+, Global Admin)
    ├── <a href="scripts/Reporting/readme.nl.md">Reporting/</a>
    │   ├── <a href="scripts/Reporting/readme.nl.md">readme.md</a>
    │   ├── <a href="scripts/Reporting/Get-ComputerLastLogon.ps1">Get-ComputerLastLogon.ps1</a>        ← laatste aanmelding per computer in OU('s), export naar CSV
    │   ├── <a href="scripts/Reporting/Get-SharePointStorageReport.ps1">Get-SharePointStorageReport.ps1</a>  ← tenantbreed SharePoint-opslagrapport
    │   ├── <a href="scripts/Reporting/Get-SharePointPermissionsReport.ps1">Get-SharePointPermissionsReport.ps1</a> ← wie waar toegang toe heeft en via welke groep, naar CSV + Excel
    │   ├── <a href="scripts/Reporting/Remove-SharePointFileVersionsByDate.ps1">Remove-SharePointFileVersionsByDate.ps1</a> ← bestandsversies ouder dan een datum verwijderen
    │   └── <a href="scripts/Reporting/Licensing/readme.nl.md">Licensing/</a>
    │       ├── <a href="scripts/Reporting/Licensing/readme.nl.md">readme.md</a>
    │       ├── <a href="scripts/Reporting/Licensing/genereer_licentie_overzicht.py">genereer_licentie_overzicht.py</a>
    │       ├── <a href="scripts/Reporting/Licensing/genereer_rapport.ps1">genereer_rapport.ps1</a>
    │       ├── <a href="scripts/Reporting/Licensing/genereer_rapport.bat">genereer_rapport.bat</a>
    │       └── <a href="scripts/Reporting/Licensing/create_scheduled_task.ps1">create_scheduled_task.ps1</a>
    ├── <a href="scripts/Startup/readme.nl.md">Startup/</a>
    │   ├── <a href="scripts/Startup/readme.nl.md">readme.md</a>
    │   ├── <a href="scripts/Startup/functies.ps1">functies.ps1</a>             ← M365-functiebibliotheek (gedot-sourcet door het menu)
    │   ├── <a href="scripts/Startup/RequiredModules.psd1">RequiredModules.psd1</a>     ← De ene lijst met vereiste modules
    │   ├── <a href="scripts/Startup/Test-RequiredModules.ps1">Test-RequiredModules.ps1</a> ← Meldt modules die scripts laden en die in de lijst ontbreken
    │   ├── <a href="scripts/Startup/Install-Modules.ps1">Install-Modules.ps1</a>      ← Bootstrap: alle modules installeren en importeren
    │   ├── <a href="scripts/Startup/Update-Modules.ps1">Update-Modules.ps1</a>       ← Vereiste modules controleren/bijwerken (load.ps1 draait het bij de start), daarna de rest
    │   ├── <a href="scripts/Startup/Test-PowerShellSyntax.ps1">Test-PowerShellSyntax.ps1</a>
    │   ├── <a href="scripts/Startup/Update-ScriptIndex.ps1">Update-ScriptIndex.ps1</a>   ← Genereert scripts/INDEX.md opnieuw uit de .SYNOPSIS-headers
    │   ├── <a href="scripts/Startup/Test-MarkdownLinks.ps1">Test-MarkdownLinks.ps1</a>   ← Controleert elke readme-link: bestanden en ankers binnen de pagina
    │   └── <a href="scripts/Startup/Convert-MarkdownToHtml.ps1">Convert-MarkdownToHtml.ps1</a> ← Markdown-document → één opgemaakte HTML-pagina zonder externe afhankelijkheden
    ├── <a href="scripts/Custom%20Scripts/readme.nl.md">Custom Scripts/</a>                 ← uitrol van Office-thema's/-kleuren, thema-URL als parameter
    │   ├── <a href="scripts/Custom%20Scripts/readme.nl.md">readme.md</a>
    │   └── <a href="scripts/Custom%20Scripts/Intune/readme.nl.md">Intune/</a>
    │       ├── <a href="scripts/Custom%20Scripts/Intune/readme.nl.md">readme.md</a>
    │       └── <a href="scripts/Custom%20Scripts/Intune/Desktop/readme.nl.md">Desktop/</a>
    │           ├── <a href="scripts/Custom%20Scripts/Intune/Desktop/readme.nl.md">readme.md</a>
    │           ├── <a href="scripts/Custom%20Scripts/Intune/Desktop/Deploy-OfficeTheme.ps1">Deploy-OfficeTheme.ps1</a>        ← installeert een Office-thema (.thmx) van een URL
    │           └── <a href="scripts/Custom%20Scripts/Intune/Desktop/Office%20Themes/readme.nl.md">Office Themes/</a>
    │               ├── <a href="scripts/Custom%20Scripts/Intune/Desktop/Office%20Themes/readme.nl.md">readme.md</a>
    │               └── <a href="scripts/Custom%20Scripts/Intune/Desktop/Office%20Themes/Deploy-Officecolors.ps1">Deploy-Officecolors.ps1</a>   ← installeert alleen een kleurenschema van een URL
    ├── <a href="scripts/TenantOnboarding/readme.nl.md">TenantOnboarding/</a>                ← gemoderniseerd vanuit een uitgefaseerde interne toolkit voor tenantinrichting, niet in het menu
    │   ├── <a href="scripts/TenantOnboarding/readme.nl.md">readme.md</a>
    │   ├── <a href="scripts/TenantOnboarding/Provisioning/readme.nl.md">Provisioning/</a>         (3 scripts)  ← break-glass-beheerder, baselinegroepen, toewijzing van Intune-beleid
    │   ├── <a href="scripts/TenantOnboarding/MultiTenant/readme.nl.md">MultiTenant/</a>          (3 scripts)  ← GDAP-licentierapport, rotatie van break-glass-wachtwoorden, index van het klantportaal
    │   ├── <a href="scripts/TenantOnboarding/AppDeployment/readme.nl.md">AppDeployment/</a>        (7 scripts)  ← Win32-/Chocolatey-installatie, snelkoppelingen, bestandskoppelingen, printerverbindingen
    │   ├── <a href="scripts/TenantOnboarding/DeviceConfig/readme.nl.md">DeviceConfig/</a>         (6 scripts)  ← energiebeheer kiosk, Office verwijderen, indeling Startmenu, firewallregel voor Teams
    │   ├── <a href="scripts/TenantOnboarding/OneDriveManagement/readme.nl.md">OneDriveManagement/</a>   (3 scripts)  ← synchronisatiewaakhond, synchronisatie van bibliotheken stoppen, omleiden van bekende mappen
    │   └── <a href="scripts/TenantOnboarding/UserManagement/readme.nl.md">UserManagement/</a>       (2 scripts)  ← dynamische DG via filter, lidmaatschap van featuregroepen
    ├── <a href="scripts/Office365Toolkit/readme.nl.md">Office365Toolkit/</a>                ← herschrijving van de uitgefaseerde fork van directorcia/Office365 (CIAOPS), niet in het menu
    │   ├── <a href="scripts/Office365Toolkit/readme.nl.md">readme.md</a>
    │   ├── <a href="scripts/Office365Toolkit/Security/readme.nl.md">Security/</a>             (4 scripts)  ← Secure Score, opschonen van app-toestemmingen, blokkade gedeelde mailboxen, EOP-baseline
    │   ├── <a href="scripts/Office365Toolkit/Exchange/readme.nl.md">Exchange/</a>             (4 scripts)  ← baseline mailboxhygiëne, doorstuurrisico, invoegtoepassingen, zoeken in auditlog
    │   └── <a href="scripts/Office365Toolkit/Intune/readme.nl.md">Intune/</a>               (1 script)   ← tenantbrede inventaris van beleid
    ├── <a href="scripts/PatronToolkit/readme.nl.md">PatronToolkit/</a>                    ← herschrijving van de uitgefaseerde fork van directorcia/patron, niet in het menu
    │   ├── <a href="scripts/PatronToolkit/readme.nl.md">readme.md</a>
    │   ├── <a href="scripts/PatronToolkit/Entra/readme.nl.md">Entra/</a>                (2 scripts)  ← rapport MFA-registratie, export van CA-beleid
    │   ├── <a href="scripts/PatronToolkit/Security/readme.nl.md">Security/</a>             (5 scripts)  ← app-toestemmingen, verdachte inboxregels, beveiligingswaarschuwingen, e-mailbeveiligingsstatus, mailboxauditing
    │   ├── <a href="scripts/PatronToolkit/Exchange/readme.nl.md">Exchange/</a>             (1 script)   ← message trace-rapport
    │   ├── <a href="scripts/PatronToolkit/Intune/readme.nl.md">Intune/</a>               (2 scripts)  ← beleidstoewijzingen, Autopilot-apparaten
    │   ├── <a href="scripts/PatronToolkit/SharePoint/readme.nl.md">SharePoint/</a>           (1 script)   ← audit van de deelconfiguratie
    │   └── <a href="scripts/PatronToolkit/Teams/readme.nl.md">Teams/</a>                (1 script)   ← Teams-configuratierapport
    └── <a href="scripts/LegacyUtilities/readme.nl.md">LegacyUtilities/</a>                  ← diverse gemoderniseerde scripts uit de uitgefaseerde interne toolkit, niet in het menu
        ├── <a href="scripts/LegacyUtilities/readme.nl.md">readme.md</a>
        ├── <a href="scripts/LegacyUtilities/Exchange/readme.nl.md">Exchange/</a>             (7 scripts)  ← maprechten, gedelegeerde toegang, mailboxen/contactpersonen in bulk, contactsynchronisatie, ontdubbelen, message trace
        ├── <a href="scripts/LegacyUtilities/Entra/readme.nl.md">Entra/</a>                (2 scripts)  ← groepslidmaatschap, back-up van CA-beleid
        ├── <a href="scripts/LegacyUtilities/Teams/readme.nl.md">Teams/</a>                (3 scripts)  ← klonen van teams/plannen, inrichten van projectteams
        ├── <a href="scripts/LegacyUtilities/Network/readme.nl.md">Network/</a>              (1 script)   ← stationskoppeling voor Azure Files
        ├── <a href="scripts/LegacyUtilities/Device/readme.nl.md">Device/</a>               (2 scripts)  ← standaardinstelling NumLock, snelkoppeling werkstation vergrendelen
        └── <a href="scripts/LegacyUtilities/Workspace365/readme.nl.md">Workspace365/</a>         (2 scripts)  ← omgevingen inrichten/verwijderen
</pre>

[`Deploy-OfficeTheme.ps1`](scripts/Custom%20Scripts/Intune/Desktop/Deploy-OfficeTheme.ps1) en [`Deploy-Officecolors.ps1`](scripts/Custom%20Scripts/Intune/Desktop/Office%20Themes/Deploy-Officecolors.ps1) krijgen de download-URL van het thema als parameter; de themabestanden staan niet in de repo.

---

## Bijdragen

Bij het toevoegen van nieuwe scripts:

1. Volg de bestaande naamgevingsconventie (`Verb-Noun.ps1`)
2. Neem een commentaarblok als header op met Synopsis, Description, Parameters en Example
3. Test tegen een niet-productietenant voordat je commit
4. Zet het script in de juiste workloadmap
5. Voeg het toe aan [`menu.ps1`](menu.ps1) en werk deze readme bij
6. Werk de `Versiegeschiedenis` in dit bestand bij voor elke functionele of structurele wijziging (verplicht), ook voor wijzigingen die via Copilot/een AI-assistent zijn gevraagd of doorgevoerd
7. Schrijf de wijziging in alle drie de readmetalen ([`readme.md`](readme.md), [`readme.nl.md`](readme.nl.md), [`readme.fr.md`](readme.fr.md))

**Wat zichzelf bijwerkt.** [`scripts/INDEX.md`](scripts/INDEX.md), de taalwissel en het kruimelpad bovenaan elke readme, en de linkcontrole blijven automatisch actueel — die draai je niet met de hand:

| Wanneer | Wat er draait |
|---------|---------------|
| Je commit | De git-hook [`.githooks/pre-commit`](.githooks/pre-commit) genereert de index en de readme-headers opnieuw, neemt ze op in de commit, en stopt de commit bij een kapotte link. Hij waarschuwt als een Engelse readme is gewijzigd zonder de Nederlandse/Franse versie — vraag Claude dan om te vertalen |
| Claude Code past een bestand aan | Een hook in [`.claude/settings.json`](.claude/settings.json) doet na elke wijziging hetzelfde op de achtergrond, en voordat Claude klaar is controleert hij of gewijzigde readmes vertaald zijn en gewijzigde scripts gedocumenteerd |
| Je pusht naar `devel`/`main` of opent een PR | [GitHub Actions](.github/workflows/ci.yml) draait dezelfde controles nog eens, voor commits zonder hook of uit de webeditor: PowerShell-syntax (7 en 5.1), PSScriptAnalyzer-fouten, de linkcontrole, of `INDEX.md` en de readme-headers actueel zijn en elke map alle drie de talen heeft, en ShellCheck op de `.sh`-scripts |

Zet de git-hook eenmalig aan per clone:

```powershell
git config core.hooksPath .githooks
```

---

## Disclaimer

Deze scripts worden geleverd zoals ze zijn. Test altijd in een niet-productieomgeving voordat je ze op live tenants uitvoert. De beheerder aanvaardt geen aansprakelijkheid voor onbedoelde wijzigingen als gevolg van verkeerd gebruik of verkeerde configuratie.

---

## Versiegeschiedenis

> Opmerking: oudere vermeldingen kunnen verwijzen naar historische mapnamen zoals [`Custom Scripts/`](scripts/Custom%20Scripts/readme.nl.md) en `Testing Scripts/`. Die padnamen geven de structuur van de repository weer op het moment van die wijziging.

### 2026-12-29
| Wijziging |
|-----------|
| Nieuw: [`RustDesk/`](scripts/Intune/Desktop/RustDesk/readme.nl.md) rolt RustDesk met je eigen server uit via Intune. Elk apparaat krijgt een willekeurig wachtwoord en levert ID en wachtwoord versleuteld af; een workflow test de installer op Windows. Nog niet gecontroleerd: een uitrol via een echte Intune-tenant. |

### 2026-12-10
| Wijziging |
|--------|
| [`Watch-M365Apps.ps1`](scripts/RDS/readme.nl.md#watch-m365appsps1): een gebruiker op een build van Foto's of Knipprogramma **ouder dan de host klaarzet** is nu een bevinding (`OldBuild`), ook bij klanten, en wordt in diens sessie op de klaargezette build gezet (vanaf het eigen manifest, alleen als de app dicht is, met een eigen wachttijd). Voorheen zag niets dat: op LEM-AVD-4 liet één gebruiker op Foto's 2026.11080 (klaargezet: 2608.1401) elke registratie van Foto's tegelijk mislukken voor vier andere gebruikers (`0x80073CF9` / `0x80070490`), en elke run registreerde die vier voor niets opnieuw en meldde `repair-failed` |
| Zelfde script: een mislukte registratie waarna de gebruiker op de huidige build geregistreerd en Ok is, wordt niet meer opnieuw geregistreerd; `OldBuild` start geen herstel van de host; een gebruikersherstel dat door de wachttijd wordt overgeslagen, staat op het scherm; het oude uitvoerbare bestand van Foto's (`Microsoft.Photos.exe`) telt als draaiende Foto's |
| Gecontroleerd: alleen de syntaxcontrole. Nog niet op een sessiehost gedraaid |
| Vervolg dezelfde dag: de eerste run op LEM-AVD-4 brak af in de gebruikerscontrole (`The property 'Version' cannot be found`) - de `OldBuild`-controle las `.Version` rechtstreeks onder `Set-StrictMode`, terwijl niet elk pakketobject dat Windows voor een andere gebruiker teruggeeft die heeft. Nu via `Get-PropertyValue`, zoals `Status` en `InstallLocation` al gingen; een pakket zonder versie wordt niet op zijn build beoordeeld. Gecontroleerd: syntaxcontrole |
### 2026-12-02 (4)
| Wijziging |
|--------|
| [`New-OutlookBaselineGPO.ps1`](scripts/RDS/readme.nl.md#new-outlookbaselinegpops1), conflictcontrole: die zocht in elk GPO-rapport naar de letterlijke tekst van elke waardenaam, en `Enable` komt overeen met `<Enabled>` in elk rapport, waardoor elke GPO in het domein als conflict werd gemeld. Waardenamen worden nu als heel woord gezocht, en `Enable`, `SyncWindowSetting`, `DownloadSharedFolders` en `DownloadPublicFolderFavorites` ook op hun registerpad of ADMX-beleidsnaam |
| Geverifieerd: op het klantdomein meldde de eerste run alle 13 GPO's; de nieuwe patronen getest op voorbeeldtekst uit een rapport (algemene `<Enabled>` geen treffer, extra registerinstelling en ADMX-naam wel). Nog niet opnieuw op het domein gedraaid |
### 2026-12-02 (3)
| Wijziging |
|--------|
| Nieuw [`New-OutlookBaselineGPO.ps1`](scripts/RDS/readme.nl.md#new-outlookbaselinegpops1): maakt of werkt één gebruikers-GPO bij met een baseline voor klassieke Outlook op sessiehosts - cached mode met een synchronisatievenster, gedeelde mailboxen/mappen online (`CacheOthersMail`/`DownloadSharedFolders` = 0), geen migratie naar nieuwe Outlook, `ExcludeExplicitO365Endpoint` verwijderd, `ExcludeScpLookup` en `ExcludeLastKnownGoodUrl` gezet, schakelaar voor nieuwe Outlook verborgen, hardwareversnelling in Office uit. Idempotent, `-WhatIf`, toont andere GPO's die dezelfde waarden zetten. Les uit gedeelde mailboxen die niet meer bijwerkten na de Microsoft-storing van 12-13 nov 2026 |
| Geverifieerd: alleen syntaxcheck. Nog niet tegen een domein gedraaid; de GPP-Delete-actie na de eerste run in GPMC controleren |
### 2026-12-02 (2)
| Wijziging |
|--------|
| Nieuw [`Export-GPOInventory.ps1`](scripts/ActiveDirectory/readme.nl.md#export-gpoinventoryps1): export (alleen lezen) van elke GPO - overzichts-CSV (status, datums, koppelingen, WMI-filter, niet-gekoppeld), instellingen-CSV (Beheersjablonen, GPP-registeritems met actie, andere extensies), HTML per GPO en gebundeld, optioneel RSoP voor één gebruiker op één server, en `-Search` om te vinden welke GPO een waarde bevat. `GroupPolicy` toegevoegd aan `NotManaged` in RequiredModules.psd1 (RSAT) |
| Geverifieerd: alleen syntaxcheck. Nog niet tegen een domein gedraaid |
### 2026-12-02
| Wijziging |
|--------|
| Nieuw [`Test-OutlookSharedMailboxes.ps1`](scripts/RDS/readme.nl.md#test-outlooksharedmailboxesps1): controle (alleen lezen) op een sessiehost voor gedeelde mailboxen die niet meer bijwerken in klassieke Outlook - per aangemelde gebruiker het cached-mode-beleid (`CacheOthersMail`), AutoDiscover-overrides, leeftijd van de OST en vrije ruimte op het volume (FSLogix-container vol), Office-build en Outlook-/FSLogix-events, met hints. In het menu (toets `-`) |
| Geverifieerd: alleen syntaxcheck. Nog niet op een sessiehost gedraaid |
### 2026-12-01
| Wijziging |
|--------|
| [`Remove-PhishingMessage.ps1`](scripts/Exchange/readme.nl.md#remove-phishingmessageps1), Purview-engine: de Security & Compliance-verbinding gaf `-DelegatedOrganization` mee zodra `-TenantId` was opgegeven, ook buiten GDAP. Dat is de partnerroute; zonder GDAP-relatie antwoordt de dienst met een HTML-foutpagina en faalt `Connect-IPPSSession` met `Unexpected character encountered while parsing value: <` - nadat de tijdelijke Graph-app al was aangemaakt en weer verwijderd. Nu alleen onder GDAP, dezelfde regel die `Connect-M365Exchange` volgt |
| Gecontroleerd: alleen de syntaxcheck. Nog niet opnieuw gedraaid tegen de tenant waar het faalde |
### 2026-11-17
| Wijziging |
|--------|
| Nieuw [`Add-OneDriveShortcut.ps1`](scripts/SharePoint/readme.nl.md#add-onedriveshortcutps1): zet bij een lijst gebruikers (UPN's, CSV of Entra-groep) een snelkoppeling naar één SharePoint-map in hun OneDrive - wat "Snelkoppeling toevoegen aan Mijn bestanden" doet, voor veel mensen tegelijk. Aanmelden zoals bij de andere SharePoint-scripts: gedelegeerd als admin, een tijdelijke app-registratie met alleen de Graph-rechten die de run nodig heeft (`Files.Read.All` voor een rapport, `Files.ReadWrite.All` met `-Apply`), aan het eind verwijderd. Rapporteert standaard, maakt aan met `-Apply`, slaat een gebruiker over die al een snelkoppeling naar de map heeft |
| Gecontroleerd: alleen de syntaxcheck. Nog niet tegen een tenant gedraaid - eerst `-Apply` voor één gebruiker en de snelkoppeling in diens OneDrive controleren |
### 2026-11-03 (11)
| Wijziging |
|--------|
| Nieuw [`Save-StoreAppPackage.ps1`](scripts/RDS/Save-StoreAppPackage.ps1): Foto's en Knipprogramma als complete, door Microsoft ondertekende pakketbestanden - de nieuwste bundle en de frameworks die hij nodig heeft - van Microsofts leveringsdienst, anoniem: geen Store-app, winget of aanmelding. Elk bestand wordt gecontroleerd op grootte, de SHA-256 die Microsoft publiceert en een geldige Microsoft-handtekening, in `C:\IT\AppWatchdog\Packages`. [`Repair-M365AppsHost.ps1`](scripts/RDS/Repair-M365AppsHost.ps1) zet vanaf daar klaar als een app niet klaargezet is of de map een nieuwere build heeft; de installer installeert het en haalt op met `-Then Repair -FetchPackages` |
| Niet meer klaarzetten vanuit een geïnstalleerde map en niet meer verwijderen voor alle gebruikers: `Add-AppxProvisionedPackage -FolderPath` weigert een WindowsApps-map ("No applicable main package was found"), dus `-FromHost` zette nooit klaar - Knipprogramma bleef niet klaargezet op LEM-AVD-4 - en `Remove-AppxPackage -AllUsers` van de halve Foto's 11090 haalde Foto's en Knipprogramma uit de klaarzetting van LEM-AVD-6. Oudere builds worden alleen per gebruiker verwijderd; de watchdog zet alleen klaar vanuit pakketbestanden |
| Geverifieerd: in Windows PowerShell 5.1 de download van Knipprogramma 2022.2608.41 (823 MB) en Foto's 2026.11090.22001 (1,1 GB) met hun frameworks, van elk bestand grootte, SHA-256 en handtekening kloppend; de keuze in stap 3 tegen nagebootste mappen; de GitHub-download en hashcontroles van het plakblok. Klaarzetten vanuit de bestanden nog niet gedraaid op een sessiehost |
### 2026-11-03 (10)
| Wijziging |
|--------|
| [`Repair-M365AppsHost.ps1`](scripts/RDS/readme.nl.md#repair-m365appshostps1) en [`Install-M365AppsWatchdog.ps1`](scripts/RDS/readme.nl.md#install-m365appswatchdogps1) krijgen `-StoreLatest`: Foto's en Knipprogramma op de huidige Microsoft Store-build, compleet klaargezet (bundle, frameworks, licentie) en geregistreerd voor iedereen die is aangemeld - één plakblok per host doet het voor iedereen. Oorzaak op LEM-AVD-6: toen itce.test zich aanmeldde, werd elke aangemelde gebruiker naar Store-builds Foto's 2026.11090 en Knipprogramma 11.2608 gezet waarvan de bundle weg was, en elke registratie faalde met `0x80070490`; ze terugzetten naar de klaargezette build hield maar tot de volgende aanmelding. Compleet klaargezet vanuit de Store registreren de builds weer |
| Geverifieerd: op LEM-AVD-6 met de hand (`Repair-AppxPackageStore.ps1 -Name snippingtool,photos -Provision`, daarna `Repair-M365AppsHost.ps1`) - Foto's en Knipprogramma werken weer. Syntaxcontrole; in Windows PowerShell 5.1 de verdeling in stap 3 met en zonder `-StoreLatest`. De schakelaar zelf nog niet gedraaid op een sessiehost |
### 2026-11-03 (9)
| Wijziging |
|--------|
| [`Repair-M365AppsHost.ps1`](scripts/RDS/readme.nl.md#repair-m365appshostps1) zet elke app op één build, de nieuwste: Foto's en Knipprogramma worden klaargezet vanaf de nieuwste build op de host als die nieuwer is dan de klaargezette, aangemelde gebruikers gaan naar de klaargezette build (ook vanaf een oudere), en een nieuwe stap 3c verwijdert elke oudere build van Teams, Outlook, Foto's en Knipprogramma - bij afgemelde gebruikers en als oudere klaargezette kopie - en laat alleen een build staan waar een aangemelde gebruiker nog op zit. Oorzaak gevonden op LEM-AVD-6: elke registratie van de nieuwe Outlook liet Windows twee afgemelde gebruikers op 1.2026.1001.200 bijwerken, dat faalde bij hen met `0x80070490` en trok de registratie mee, dus startte Outlook niet voor itceadmin; met 1001.200 met de hand verwijderd opende hij weer. Hoofdpakket wordt met hoofdpakket vergeleken: `-RemoveOld` van het hersteltool vergelijkt met de klaargezette vermelding - bij Knipprogramma de bundle - en zou elke build weghalen |
| Geverifieerd: op LEM-AVD-6 met de hand, de oudere Outlook-build verwijderd en 1.2026.1013.100 opnieuw geregistreerd voor itceadmin - Outlook opent. Syntaxcontrole; in Windows PowerShell 5.1 het opruimen tegen nagebootste Knipprogramma-builds - de klaargezette 11.2608 blijft hoewel de klaargezette vermelding bundle 2022.2608 is, 11.2607 blijft voor een aangemelde gebruiker, 11.2606 van afgemelde gebruikers verwijderd, de oudere klaargezette bundle 2022.2607 weggehaald. Het script zelf nog niet gedraaid op een sessiehost |
### 2026-11-03 (8)
| Wijziging |
|--------|
| [`Watch-M365Apps.ps1`](scripts/RDS/readme.nl.md#watch-m365appsps1) start of sluit geen apps meer waar niemand om vroeg. De starttest startte elke run elke app van ons eigen account die niet draaide - in een sessie waarin iemand werkt kwam alles wat die had gesloten elke 30 minuten terug - en een update sloot een draaiende app. Nu wordt een app alleen geopend als ze hem in de laatste 30 minuten zelf probeerden te openen en Windows weigerde, zoals bij een klant: hersteld, daarna voor hen geopend en open gelaten. Verder wordt niets gestart, ook niet na een update of herstel, en een open app wordt nooit gesloten voor een update. De update-stap vergeleek ook het hoofdpakket van Knipprogramma (11.2607) met de klaargezette bundle (2022.2607) en "werkte het elke run bij" naar dezelfde build; nu hoofdpakket met hoofdpakket |
| [`Repair-M365AppsHost.ps1`](scripts/RDS/readme.nl.md#repair-m365appshostps1) start niets: een app die in orde is blijft ongemoeid, een herstelde wordt door de watchdog-run geopend voor wie hem probeerde te openen, en een app die openstaat wordt niet aangeraakt, ook niet bij ons eigen account |
| Geverifieerd: syntaxcontrole; in Windows PowerShell 5.1 de startbeslissingen tegen nagebootste pakketten - itceadmin probeerde Outlook te openen: geopend en open gelaten; Teams en Foto's dicht: niet gestart; de volgende ronde start niets |
### 2026-11-03 (7)
| Wijziging |
|--------|
| [`Repair-M365AppsHost.ps1`](scripts/RDS/readme.nl.md#repair-m365appshostps1) herstelt Foto's en Knipprogramma per gebruiker. De diagnose van LEM-AVD-6 toonde de oorzaak: de Microsoft Store had ze per gebruiker bijgewerkt (Foto's 2026.11090, Knipprogramma 11.2608) naar builds waarvan de bundle niet op de host staat, en elke registratie daarvan - op familienaam, zoals de watchdog doet - faalt met `0x80070490` in de toestand "Resolved" van de deployment engine. Nieuw: stap 2b zet de automatische app-updates van de Store uit (`AutoDownload = 2`, met back-up), stap 3b controleert elke aangemelde gebruiker, herstelt in hun eigen sessie (een nieuwere Store-build alleen voor hen verwijderd, het klaargezette hoofdpakket geregistreerd vanaf zijn manifest, daarna elke andere build op de host), controleert na elke poging opnieuw, en test de start voor ons eigen account voordat klanten aangeraakt worden; stap 6 stuurt de run naar n8n, dat per run een regel bijhoudt in een logtabel |
| [`Watch-M365Apps.ps1`](scripts/RDS/readme.nl.md#watch-m365appsps1): de starttest werkt weer. Als System zocht `Get-AppxPackageManifest` elk pakket op voor System, dat geen van de apps heeft, dus kwamen Teams, Outlook en Foto's terug als "its manifest names no executable - not started"; het manifest wordt nu uit de map van het pakket gelezen. De enige app van Foto's is `AppListEntry="none"` en werd ook overgeslagen. Laat registreren op familienaam een gebruiker zonder het pakket, dan wordt het klaargezette hoofdpakket vanaf zijn eigen manifest geregistreerd |
| Geverifieerd: syntaxcontrole; in Windows PowerShell 5.1 en PowerShell 7 de app-ingang van Foto's, Knipprogramma, Teams en Outlook uit hun manifesten op dit werkstation, een opdracht in een sessie via een taak met de uitvoer teruggelezen, de versievergelijking van bundle en hoofdpakket, en het herstel per gebruiker tegen nagebootste builds (nieuwere build verwijderd, de klaargezette geregistreerd, een tweede poging na een mislukte controle, elk opgebouwd script parst). Nog niet gedraaid op een sessiehost |
| Het blok om op een host te plakken (RDS-readme) is vastgepind op installer `4e6db84`, die deze scripts op `ef61127` installeert - van begin tot eind geverifieerd met `-WhatIf`: elke SHA-256 klopt met wat GitHub levert |
### 2026-11-03 (6)
| Wijziging |
|--------|
| [`Install-M365AppsWatchdog.ps1`](scripts/RDS/readme.nl.md#install-m365appswatchdogps1) op zichzelf installeert de scripts op `c331d22` (de `Repair-M365AppsHost.ps1` voor vijf apps); het blok om op een host te plakken is vastgepind op die installer (`4d5c7ee`) en geeft `-App Teams,Outlook,Copilot,SnippingTool,Photos` mee, zodat elke host alle vijf bewaakt - in `config.json` van LEM-AVD-6 ontbrak Knipprogramma |
| Geverifieerd: het plakblok van begin tot eind in Windows PowerShell 5.1 met `-WhatIf` - installer en alle vier de bestanden van GitHub, elke SHA-256 klopt, de app-lijst komt aan als vijf apps. Nog niet gedraaid op een sessiehost |
### 2026-11-03 (5)
| Wijziging |
|--------|
| [`Repair-M365AppsHost.ps1`](scripts/RDS/readme.nl.md#repair-m365appshostps1) controleert en herstelt alle vijf de apps: Copilot staat in het voor/na (de versie van de unified app volgens Edge Update, `copilotapp.exe` op schijf, een Start-menu-item voor alle gebruikers) en wordt geïnstalleerd met `Repair-AppxPackageStore -Name copilot -Provision` als hij niet op de host staat; Foto's of Knipprogramma die niet klaargezet is wordt opnieuw klaargezet met `-Provision -FromHost` in plaats van alleen de store op te schonen. Voorheen werd Copilot aan de watchdog-run overgelaten en bleef een ontbrekend Foto's of Knipprogramma ontbreken |
| Geverifieerd: syntaxcontrole; in Windows PowerShell 5.1 de Copilot-lezer tegen de unified app op dit werkstation (versie, pad, geen Start-menu-item voor alle gebruikers - genoemd), de momentopname tegen nagebootste AppX-gegevens met Foto's niet klaargezet (Foto's naar `-FromHost`, Knipprogramma alleen de store, geen Copilot-installatie). Nog niet gedraaid op een sessiehost |
### 2026-11-03 (4)
| Wijziging |
|--------|
| [`Install-M365AppsWatchdog.ps1`](scripts/RDS/readme.nl.md#install-m365appswatchdogps1) draait op zichzelf op een sessiehost: zonder checkout ernaast haalt het de watchdog, `Repair-AppxPackageStore.ps1`, `Get-M365AppsLog.ps1` en `Repair-M365AppsHost.ps1` van GitHub op een vastgepinde commit (`e500253`) en weigert het elk bestand waarvan de SHA-256 niet klopt. De RDS-readme heeft het blok om op een host te plakken (of vanuit de RMM te draaien) dat de installer zelf op een vastgepinde commit en hash downloadt, en daarna installeert en herstelt. Voorheen had de installer een checkout nodig, en die hebben de hosts niet |
| Geverifieerd: syntaxcontrole; in Windows PowerShell 5.1 en PowerShell 7 downloadt de installer, gekopieerd buiten de checkout, alle vier de bestanden van GitHub en klopt elke hash, een verkeerde vastgepinde hash wordt geweigerd zonder iets te installeren, de downloadmap wordt daarna verwijderd, en vanuit de checkout worden de lokale bestanden gebruikt; het plakblok van begin tot eind met `-WhatIf`. Nog niet gedraaid op een sessiehost |
### 2026-11-03 (3)
| Wijziging |
|--------|
| Nieuw [`Install-M365AppsWatchdog.ps1`](scripts/RDS/readme.nl.md#install-m365appswatchdogps1): installeert of werkt de watchdog, `Repair-AppxPackageStore.ps1`, `Get-M365AppsLog.ps1` en `Repair-M365AppsHost.ps1` bij vanuit deze checkout op één host of de pool via remoting. `Watch-M365Apps.ps1 -Install` leest de bestaande `config.json` niet, dus opnieuw installeren zonder `-WebhookUrl` was de webhook kwijt; de installer leest de config en het taakinterval van elke host op de host zelf (het token verlaat hem nooit) en geeft ze door, een gegeven parameter wint. De map wordt afgeschermd voordat er iets gekopieerd wordt, elk bestand op de host gecontroleerd op SHA-256, de taak daarna gecontroleerd, en `-Then Check` / `-Then Repair` (`-Restart`) draait `Repair-M365AppsHost.ps1` host na host. Menutoets `=` |
| Geverifieerd: syntaxcontrole; in PowerShell 7 en Windows PowerShell 5.1 de installatiestap tegen een nagebootste `Watch-M365Apps.ps1` en taak - elke instelling uit `config.json` en het interval van 45 minuten van de taak doorgegeven, `-Account` vervangt alleen de accounts, een bestand met een andere hash geweigerd; `-WhatIf` voor de hele run. Nog niet gedraaid tegen een sessiehost: remoting, het kopiëren en de echte `-Install` zijn niet getest |
### 2026-11-03 (2)
| Wijziging |
|--------|
| Nieuw [`Repair-M365AppsHost.ps1`](scripts/RDS/readme.nl.md#repair-m365appshostps1): alles wat de watchdog op een sessiehost blijft melden, in één keer hersteld en getest. Een voor/na per app (klaargezette build, aangemelde gebruikers die hem hebben, mislukte registraties in 24 uur), FSLogix `InstallAppxPackages = 0` na een `.reg`-back-up (het afspelen achter de dagelijkse Outlook-`0x80073CF9` / `0x80070490` bij aanmelden), `Repair-AppxPackageStore.ps1` voor Teams / Outlook (`-Latest -Provision`) en Foto's / Knipprogramma (alleen de store) terwijl de watchdog-taak stilstaat, daarna de watchdog-taak zelf als test, en of een herstart nodig is - met `-Restart` alleen als er niemand is aangemeld. Menutoets `+` |
| Geverifieerd: syntaxcontrole; in Windows PowerShell 5.1 de leesfuncties op dit werkstation (aangemelde gebruikers, FSLogix-waarde, herstartsignalen, aantal events), en de momentopname per app tegen nagebootste AppX-gegevens (nieuwste klaargezette build gekozen, een gebruiker zonder de app genoemd, een `401`/`404`-paar één keer geteld, apps buiten `config.json` van de watchdog weggelaten). Nog niet gedraaid op een sessiehost: het herstel, het stilzetten van de taak en de testrun van de watchdog zijn niet getest |
### 2026-11-03
| Wijziging |
|--------|
| [`Watch-M365Apps.ps1`](scripts/RDS/readme.nl.md#watch-m365appsps1): een mislukte pakketregistratie wordt één keer gemeld in plaats van twee keer. Windows schrijft voor dezelfde mislukking AppXDeploymentServer `401` met de algemene `0x80073CF9` en `404` met de oorzaak (`0x80070490`); de events werden per code geteld, dus elke gebruiker kreeg twee `[FAIL]`-regels en elk rapport noemde elke mislukking dubbel. Nu één per gebruiker, pakket en seconde, onder de oorzaak als een van de twee die noemt |
| [`Watch-M365Apps.ps1`](scripts/RDS/readme.nl.md#watch-m365appsps1): `DismInitialize failed 0xc0040009` van `Get-AppxProvisionedPackage` breekt de run niet meer meteen af - het wordt tot twee keer opnieuw gevraagd, 15 seconden uit elkaar. Eén keer gezien in twee weken logs van een sessiehost; de volgende run ging goed |
| Geverifieerd: syntaxcontrole; het groeperen van events in PowerShell 7 en 5.1 tegen gesimuleerde 401/404-paren (in beide volgordes) en een losse 401 - telkens één bevinding, met `0x80070490` waar het paar die had. Nog niet gedraaid op een sessiehost; de DISM-herhaling is niet nagebootst |
### 2026-10-30
| Wijziging |
|--------|
| [`Install-Printer.ps1`](scripts/Device/Printer/Install-Printer.ps1): printers worden op hun exacte naam gevonden, aangepast en verwijderd. `Get-Printer -Name` leest een naam als wildcardpatroon, waardoor een wachtrij als `Kantoor [A3]` nooit gevonden werd en bij elke run opnieuw toegevoegd werd (en faalde) |
| [`Install-Printer.ps1`](scripts/Device/Printer/Install-Printer.ps1): `"permissions": []` betekent nu alleen beheerders, zoals gedocumenteerd. Eerder werd de lege lijst tot niets uitgerold en gelezen als een ontbrekend veld, waardoor de ACL ongemoeid bleef en Iedereen nog kon printen |
| [`Install-Printer.ps1`](scripts/Device/Printer/Install-Printer.ps1): duplex, kleur, papierformaat en lade worden na het instellen teruggelezen. Wat de driver niet overnam wordt één keer gemeld en vastgelegd onder `HKLM:\SOFTWARE\M365-Scripts\InstallPrinter\RefusedSettings` in plaats van bij elke run als werk te tellen, waardoor `-CheckOnly` eeuwig op exitcode 2 bleef. Een nieuwe waarde, een andere driver of `-Force` probeert het opnieuw. Een onbekende `paperSize` is nu een fout in de JSON-controle, met de namen die erop lijken |
| [`Install-Printer.ps1`](scripts/Device/Printer/Install-Printer.ps1): de vergrendeling voor één run tegelijk wordt aangemaakt met toegang voor SYSTEM en Administrators, zodat een run die met de hand gestart wordt terwijl een RMM-run bezig is wacht in plaats van te falen met "access denied"; een vergrendeling die niet geopend kan worden wordt uitgewacht |
| [`Install-Printer.ps1`](scripts/Device/Printer/Install-Printer.ps1): kleinere verstevigingen. Uitvoer van pnputil/expand.exe op stderr breekt de aanroep in Windows PowerShell 5.1 niet meer af voordat de exitcode gelezen is; een lege of onleesbare INF in een leverancierspakket wordt overgeslagen in plaats van de driver te laten falen; INF-sectiekoppen met commentaar en `CatalogFile.NTamd64.10.0` / catalogusnamen tussen aanhalingstekens worden begrepen; drivernamen met `[ ]` worden exact vergeleken; `portName` mag geen `[ ] * ?` bevatten; een relatieve `-WorkingDir`/`-LogPath` wordt absoluut gemaakt; `-NonInteractive` vraagt nooit iets; onder `-WhatIf` wordt een vastgelopen job gestopt en verschijnen er geen "What if"-regels voor werkbestanden |
| Geverifieerd: syntaxcontrole; in PowerShell 7 en 5.1 de JSON-controle (`[]` als gezet gezien, onbekende `paperSize`, `portName` met haken), opzoeken op exacte naam tegen de printers op deze machine (een patroon met haken matcht niet meer), `-Full` geeft nog de SDDL, de INF-parser op een testpakket met een lege INF, commentaar achter een sectiekop en een catalogus met versie en aanhalingstekens, een native commando dat naar stderr schrijft (exitcode gelezen), en de vergrendeling met ACL (5.1) en zonder (7). **Niet** geverifieerd: een echte (verhoogde) installatie, het teruglezen van geweigerde instellingen tegen een echte driver, en twee overlappende runs onder verschillende accounts |
### 2026-10-29 (7)
| Wijziging |
|--------|
| [`Install-Printer.ps1`](scripts/Device/Printer/Install-Printer.ps1): fixes na een review van de wijzigingen van vandaag. Een Azure SAS-handtekening komt niet meer in de log, op het scherm of in de registerwaarde `ConfigPath` (getoond als `sig=***`). Drivers, tickets en zips naast een JSON uit de GitHub contents API (`api.github.com/.../contents/...`) worden nu als bestand gedownload in plaats van hun JSON-beschrijving. `-WhatIf` en `-CheckOnly` pakken een zip-config uit in een eigen tijdelijke map, zodat ze `<WorkingDir>\config` niet meer vervangen terwijl een echte run die leest, en een zip-config faalt niet meer onder `-WhatIf`. `-WhatIf -ApplySettings` toont nu de ticketstap voor een nieuwe printer. Een ticket dat de driver weigert wordt als gedaan gemarkeerd, zodat `-CheckOnly` het niet elke run als werk meldt. Een `manage`/`manageDocuments`-regel die niet resolvet wordt meteen weggelaten in plaats van na tot 2 minuten wachten per printer |
| [`New-PrinterGroup.ps1`](scripts/Device/Printer/New-PrinterGroup.ps1): `-TenantId` als domein herkent nu een bestaande Graph-sessie van die tenant, en een sessie zonder `Group.ReadWrite.All`/`User.Read.All` wordt niet hergebruikt maar opnieuw aangemeld met die scopes |
| Geverifieerd: syntax en PSScriptAnalyzer; in PowerShell 7 en 5.1 `-WhatIf`-runs (map- en zip-config, met `-ApplyPermissions -ApplySettings`) en `-CheckOnly` tegen een echte GitHub-URL met gemaskeerde handtekening; de eerdere URL-/tickettests; het aanmelden van New-PrinterGroup met gemockte Graph (sessie hergebruikt, zelfde tenant via domein, andere tenant, ontbrekende scopes, GDAP). **Niet** geverifieerd: een echte (verhoogde) installatie, het toepassen van een ticket, de GitHub contents API met een token |
### 2026-10-29 (6)
| Wijziging |
|--------|
| [`Install-Printer.ps1`](scripts/Device/Printer/Install-Printer.ps1): nieuwe `-ApplySettings` (NinjaOne `applySettings`) past het volledige printticket van elke printer toe - elke fabrikantinstelling, ook die de JSON-velden niet dekken. Het ticket is het nieuwe veld `printTicket` van de printer, of `settings/<printer>.xml` naast de JSON voor exports van vóór dat veld, opgehaald zoals de drivers (schijf, share, https met SAS-token). Het gaat eerst, dubbelzijdig/kleur/papier/lade uit de JSON eroverheen. Het wordt één keer per ticket toegepast: de SHA256 staat onder `HKLM:\SOFTWARE\M365-Scripts\InstallPrinter\PrintTickets`, zodat latere wijzigingen niet elke run worden overschreven. Voorheen schreef Export-Printer de tickets, maar paste niets ze toe |
| [`Export-Printer.ps1`](scripts/Device/Printer/Export-Printer.ps1): elke printer in printers.json krijgt `"printTicket": "settings/<printer>.xml"` |
| Geverifieerd: syntaxcontrole; in PowerShell 7 en 5.1 het laden van het ticket uit het veld, uit de `settings/`-terugval (met een naam waar `/` in staat), een ontbrekende terugval (stil niets), een ontbrekend opgegeven bestand (waarschuwing) en een HTML-pagina in plaats van een ticket (geweigerd); de URL van een ticket naast een blob-JSON houdt het SAS-token. **Niet** geverifieerd: het toepassen van een ticket (`Set-PrintConfiguration -PrintTicketXml` vraagt verhoogde rechten, deze sessie had die niet) en een volledige run |
### 2026-10-29 (5)
| Wijziging |
|--------|
| [`Install-Printer.ps1`](scripts/Device/Printer/Install-Printer.ps1): `-ConfigPath` haalt de printers overal vandaan - `printers.json`, een map waarin die staat, of een Export-Printer-zip, op schijf, op een share of via https (GitHub raw, een Azure Storage-blob met SAS-token, elke webserver; een URL zonder bestandsnaam is een map). Relatieve driverpaden gelden ten opzichte van waar de JSON staat: zijn map, of zijn URL met het SAS-token of een andere query erbij. Voorheen werkte een relatief `path` alleen bij een JSON op schijf, en moest een exportzip eerst met de hand worden uitgepakt |
| [`Export-Printer.ps1`](scripts/Device/Printer/Export-Printer.ps1): elke driver gaat als `drivers/<naam>.zip` in de export in plaats van als map, omdat een map niet via https te downloaden is. De uitgepakte export kan nu in een GitHub-repository of storage-container worden gezet en vanaf zijn URL worden geïnstalleerd. Drivermappen uit oudere exports werken nog steeds vanaf schijf |
| [`Install-Printer.ps1`](scripts/Device/Printer/Install-Printer.ps1): rechten zijn opt-in. `-ApplyPermissions` (NinjaOne `applyPermissions`) past de `permissions` uit de JSON toe; zonder worden ze genegeerd en blijft de ACL van elke wachtrij zoals hij is, zodat één JSON dient voor klanten met en zonder printgroepen. Vervangt `-SkipPermissions` uit item (2), dat het andersom deed. **Gedragswijziging**: een uitrol die op `permissions` rekent moet `-ApplyPermissions` toevoegen |
| Geverifieerd: syntaxcontrole van beide scripts; in PowerShell 7 en 5.1 de URL-resolutie (blob met SAS - token behouden, spaties en `\` afgehandeld -, GitHub raw, een pad met eigen query, een map-URL) en `-ConfigPath` als JSON-bestand, map en exportzip (uitgepakt naar `<WorkingDir>\config`). **Niet** geverifieerd: een echte download van een blob of GitHub, een volledige installatie, en een nieuwe export met gezipte drivers |
### 2026-10-29 (4)
| Wijziging |
|--------|
| [`Install-Printer.ps1`](scripts/Device/Printer/Install-Printer.ps1): een `manage`- of `manageDocuments`-principal die niet te vinden is wordt met een waarschuwing weggelaten in plaats van de wachtrij tegen te houden. Een printers.json die vóór item (3) is geëxporteerd kan het account bevatten waarmee de wachtrij is aangemaakt (`BVLBVBA\itceadmin` als manage); waar dat account niet bestaat werd de wachtrij helemaal niet geïnstalleerd. Alleen een `print`-principal faalt nog gesloten, omdat dan onduidelijk is wie mag afdrukken |
| Geverifieerd: syntaxcontrole; in PowerShell 7 en 5.1 geeft `BVLBVBA\itceadmin` (manage) + Everyone (print) een waarschuwing en de toekenning Everyone=print, en een onvindbare printgroep houdt de wachtrij nog steeds tegen. **Niet** geverifieerd op de BVL-machine |
### 2026-10-29 (3)
| Wijziging |
|--------|
| [`Export-Printer.ps1`](scripts/Device/Printer/Export-Printer.ps1): het account waarmee een wachtrij is aangemaakt komt niet meer in printers.json. Windows geeft de maker "manage" op de wachtrij, dus een export van een machine die met een beheerdersaccount (zoals `BVLBVBA\itceadmin`) is ingericht schreef `permissions` met dat account en Everyone - de wachtrij leek dan niet meer de standaard, en op een doel waar het account niet bestaat weigerde Install-Printer de wachtrij. "manage" blijft nu weg voor een account in de lokale groep Administrators (rechtstreeks of via een domeingroep; Administrators houdt sowieso volledig beheer) en voor een lokaal account dat niet meer bestaat (het installatieaccount van een image, alleen nog een kale SID). Een wachtrij met verder alleen Everyone die mag afdrukken krijgt helemaal geen `permissions` |
| Geverifieerd: syntaxcontrole; op deze machine in PowerShell 7 en 5.1 - de maker `AzureAD\SjoerdKanon` (beheerder via een Entra-groep) op AnyDesk Printer en OneNote, en het verwijderde installatieaccount `S-1-5-21-...-1000` op Microsoft Print to PDF en Fax, blijven weg en alle vier komen uit als standaard. **Niet** geverifieerd op de BVL-machine met `BVLBVBA\itceadmin` |
### 2026-10-29 (2)
| Wijziging |
|--------|
| [`Install-Printer.ps1`](scripts/Device/Printer/Install-Printer.ps1): nieuwe `-SkipPermissions` (NinjaOne-selectievakje `skipPermissions`). Negeert elk `permissions`-veld in de JSON, zodat de printers zonder groepen worden geïnstalleerd en de ACL van elke wachtrij met rust wordt gelaten (Iedereen mag printen) - één JSON voor klanten die met printgroepen werken en klanten die dat niet doen. Voorheen paste een JSON met `permissions` die altijd toe, en een groep die niet te vinden was hield de wachtrij tegen. Een wachtrij die al een groeps-ACL heeft houdt die: de schakelaar zet hem niet terug naar Iedereen |
| Geverifieerd: syntaxcontrole; onder `Set-StrictMode` wordt het veld verwijderd bij de printers die het hebben en blijven de andere ongemoeid. **Niet** geverifieerd op een machine |
### 2026-10-29
| Wijziging |
|--------|
| [`New-PrinterGroup.ps1`](scripts/Device/Printer/New-PrinterGroup.ps1): `-Directory Entra` laadt `Startup/Connect-M365.ps1` niet meer; aanmelden (GDAP of een gewoon beheerdersaccount zoals `admin@tenant.onmicrosoft.com`) gebeurt buiten deze map. Een bestaande Graph-sessie voor de doeltenant wordt hergebruikt, anders meldt het script aan met `Connect-MgGraph` en aan het eind af. `-TenantId` is standaard `$global:cid` / `$env:M365_CUSTOMER_TENANTID`. `-AppOnly`, `-ClientId` en `-CertificateThumbprint` zijn verwijderd: alleen delegated aanmelden, geen app-registratie of certificaat |
| Geverifieerd: syntaxcontrole; een volledige run tegen gemockte Graph-cmdlets - met een bestaande sessie (preview: hergebruikt, geen aan- of afmelden) en zonder (`-Apply`: interactief aanmelden bij de `$global:cid`-tenant met `Group.ReadWrite.All`/`User.Read.All`, groep aangemaakt, lid toegevoegd en verwijderd, printers.json geschreven met de SID's en de bestaande `manage`-regel behouden, aan het eind afgemeld). **Niet** geverifieerd op een live tenant |
### 2026-10-27 (9)
| Wijziging |
|--------|
| [`Update-TeamsClient.ps1`](scripts/Device/Update-TeamsClient.ps1): nieuwe `-ClearOrphanedWebRtcRegistration` (standaard uit, NinjaOne-variabele `clearOrphanedWebRtcRegistration`). Op de sessiehost uit item (8) vond de nieuwe poging ook geen gecachte kopie van WebRTC Redirector 1.33.2302.07001, dus niets ondersteunds kon hem verwijderen en 1.56.2603.20001 kon er niet in. De schakelaar stopt en verwijdert de dienst `RDWebRTCSvc` en wist de Windows Installer-registratie van het product, waarna de nieuwe MSI schoon installeert. Het opruimen van de registratie dat de vergaderinvoegtoepassing al had, is nu de gedeelde `Remove-MsiProductRegistration` |
| Geverifieerd: syntaxcontrole; dienstnaam, installatiemap en custom actions gelezen uit de MSI van 1.56.2603.20001 (één dienst, één exe, niets dat het oude product nodig heeft); `ShouldProcess` vanuit de hulpfunctie respecteert `-WhatIf`. **Niet** geverifieerd op de getroffen sessiehost: het opruimen en de installatie daarna |

### 2026-10-27 (8)
| Wijziging |
|--------|
| [`Update-TeamsClient.ps1`](scripts/Device/Update-TeamsClient.ps1): het vervangen van de WebRTC Redirector breekt niet langer de hele run af als de oude versie niet weg kan. Een host die 1.33.2302.07001 naar 1.56.2603.20001 bracht kreeg `1612` (installatiebron niet beschikbaar) van `msiexec /x`, en de `throw` nam de Teams-update mee. De verwijdering probeert `1612` nu opnieuw vanuit de gecachte kopie van Windows Installer onder `C:\Windows\Installer`, zoals de vergaderinvoegtoepassing al deed (gedeeld in `Invoke-MsiUninstall`, ook gebruikt door `-RemoveWebRtcRedirector`); lukt dat ook niet, dan blijft de oude redirector staan, wordt de nieuwe overgeslagen, loopt de run door en meldt de verificatie het met exitcode 1 |
| Commentaar rechtgezet dat zei dat de redirector-MSI zijn ProductCode houdt: 1.56.2603.20001 heeft een nieuwe ProductCode en een Upgrade-tabel van 0.1 tot zichzelf (gelezen uit de gedownloade MSI), maar zijn `RemoveExistingProducts` heeft de oude gecachte MSI net zo goed nodig, dus eerst verwijderen blijft de controle |
| Geverifieerd: syntaxcontrole; ProductCode, UpgradeCode en Upgrade-tabel van de huidige MSI gelezen op deze machine. **Niet** geverifieerd op de getroffen sessiehost: of de gecachte kopie van 1.33 er nog is en de nieuwe poging slaagt |

### 2026-10-27 (7)
| Wijziging |
|--------|
| [`New-PrinterGroup.ps1`](scripts/Device/Printer/New-PrinterGroup.ps1) `-AdWriteback`: voor een hybride omgeving waarin de groepen in Entra ID beheerd worden. De cloudgroepen komen via Entra Cloud Sync in AD, en de AD-kopie - niet de cloud-SID - is wat een AD-aanmelding bevat, dus die kopie gaat in `printers.json`. Cloud Sync geeft haar een CN met achtervoegsel en, zonder mapping, een willekeurige `sAMAccountName`, dus ze wordt gevonden op `displayName` en `msDS-ExternalDirectoryObjectId` (een groep met dezelfde naam van een ander object wordt nooit genomen), geschreven als `DOMEIN\<sAMAccountName>`, en gecontroleerd op leden: Cloud Sync schrijft on-premises leden alleen met `Provision membership to on-premises users` aan, en dat staat standaard uit. Een groep die nog niet teruggeschreven is wordt gemeld en blijft uit de JSON tot een volgende run. De readme somt de Cloud Sync-instellingen op die dit nodig heeft. Het menu vraagt ernaar |
| Geverifieerd: syntaxcontrole; een losse kopie op PowerShell 7 met Graph en AD nagebootst tegen de echte matrix en export - één kopie gevonden met een leesbare naam, één met een willekeurige naam en zonder leden (gewaarschuwd), een bedrieger met dezelfde naam genegeerd, 17 niet-teruggeschreven groepen gemeld en uit de JSON gelaten, de JSON geschreven voor de twee en door de validatie van Install-Printer; `-AdWriteback` met `-Directory AD` geweigerd; gewone AD-modus opnieuw gedraaid. **Niet** geverifieerd tegen een echte tenant, een echt domein of een echte Cloud Sync-configuratie |

### 2026-10-27 (6)
| Wijziging |
|--------|
| [`New-PrinterGroup.ps1`](scripts/Device/Printer/New-PrinterGroup.ps1) werkt ook los gekopieerd, naast een printerexport: `-Directory Entra` dot-sourcete `Connect-M365.ps1` volgens de mappenstructuur van de repository en stopte daarbuiten. Zonder dat hulpbestand meldt het nu rechtstreeks aan met `Connect-MgGraph` (`-TenantId`, of app-only met `-ClientId`/`-CertificateThumbprint`) |
| Geverifieerd: syntaxcontrole; een losse kopie in een lege map met Graph nagebootst op PowerShell 7 - meldt aan, noemt de tenant, meldt af. **Niet** geverifieerd tegen een echte tenant |

### 2026-10-27 (5)
| Wijziging |
|--------|
| [`New-PrinterGroup.ps1`](scripts/Device/Printer/New-PrinterGroup.ps1) maakt de groepen ook in **Active Directory** aan (`-Directory AD`, met `-OU`), zodat afdrukken in een hybride omgeving via groepen kan lopen. Daar melden gebruikers aan met hun AD-account en bevat het token alleen AD-groepen, dus de Entra ID-groepen die het tot nu toe maakte zouden iedereen van de wachtrijen hebben buitengesloten. In AD-modus komen de groepen in `printers.json` als `DOMEIN\SG-U-PRINTM-...`, aangemaakt in een OU die Entra Connect synchroniseert zodat ze ook in Entra ID bestaan; het draait in Windows PowerShell 5.1 op een domain-joined machine met RSAT, gebruikt overal de PDC-emulator zodat een nieuwe groep er is wanneer de leden worden toegevoegd, weigert groepsnamen boven de 64 tekens van AD, en schrijft een groep pas in de JSON als hij bestaat - anders weigert Install-Printer de wachtrij aan te maken. Gebruikers mogen ook als `DOMEIN\account` opgegeven worden. Het menu vraagt AD of Entra |
| Geverifieerd: syntaxcontrole; Windows PowerShell 5.1 met de AD-cmdlets nagebootst tegen de echte matrix van 19 x 12 en de echte export - voorbeeld, `-Apply` zonder `-OU` dat stopt voor er iets verandert, `-Apply` met een OU dat 19 groepen aanmaakt en de leden toevoegt, een bestaande groep met een niet-aangevinkt lid met rust gelaten, en de JSON geschreven met `BVLBVBA\SG-U-PRINTM-...` per wachtrij en met behoud van `manage`-vermeldingen; die JSON komt door de validatie van Install-Printer. Entra-modus opnieuw gedraaid met Graph nagebootst op PowerShell 7, en met een duidelijke melding geweigerd op 5.1. **Niet** geverifieerd tegen een echt domein |
### 2026-10-27 (4)
| Wijziging |
|--------|
| [`New-PrinterGroup.ps1`](scripts/Device/Printer/New-PrinterGroup.ps1) noemt de tenant voor het iets doet, en `-Apply` vraagt bevestiging voor het daar groepen aanmaakt. Zonder `-TenantId` nam het zonder iets te zeggen de Graph-sessie die het venster al had - vaak de eigen partnertenant - zodat twintig groepen in de verkeerde directory konden belanden. Het waarschuwt ook als de gebruikers uit de matrix vanuit Active Directory gesynchroniseerd worden: hun aanmelding op een domain-joined of hybrid-joined machine bevat alleen AD-groepen, dus een cloudgroep als printerrecht zou hen buitensluiten. Het menu vraagt de tenant |
| Geverifieerd: syntaxcontrole; met Graph nagebootst, de tenantregel, de vraag beantwoord met "n" die de run stopt voor er een groep is, en de hybride-waarschuwing met en zonder `-ConfigPath`. **Niet** geverifieerd tegen een echte tenant |
### 2026-10-27 (3)
| Wijziging |
|--------|
| [`Export-Printer.ps1`](scripts/Device/Printer/Export-Printer.ps1) neemt printers op een poortmonitor van de fabrikant mee. Een echte export van 15 wachtrijen liet een Epson SC-T3100M achter - en daarmee zijn driver - omdat die aan een `EpsonNet Print Port (IPP)` met de naam `10.1.50.235:` hangt, die geen adresveld heeft dat Windows' TCP/IP-poortlezer kent en alleen bestaat waar de software van Epson geïnstalleerd is. Als de naam van zo'n poort een IPv4-adres of een http(s)-URL bevat, wordt de printer nu geëxporteerd als Standard TCP/IP-poort (RAW 9100) naar dat adres, met zijn driver, afdrukstandaarden, lade en rechten, een waarschuwing in de uitvoer en een notitie in zijn `description`; `inventory.json` legt `convertedFrom` vast. Lokale, fax- en andere poorten zonder adres in de naam blijven buiten de export |
| Geverifieerd: syntaxcontrole; de adresherkenning op elf poortnamen (IPv4 met dubbele punt erachter, `IP_<adres>_1`, http- en https-URL's, en `nul:`, `PORTPROMPT:`, `LPT1:`, WSD, `999.1.1.1:`, vijf octetten terecht geweigerd); een export onder Windows PowerShell 5.1 met de AnyDesk-printer van deze machine op een nagebootste `EpsonNet Print Port (IPP)` `10.1.50.235:` - geëxporteerd met driver, standaarden en ACL, en de resulterende `printers.json` komt door de validatie en drivercontroles van Install-Printer. **Niet** geverifieerd: de echte Epson-wachtrij, en afdrukken naar een SC-T3100M via RAW 9100 |
### 2026-10-27 (2)
| Wijziging |
|--------|
| **Nieuw [`New-PrinterGroup.ps1`](scripts/Device/Printer/New-PrinterGroup.ps1)**: één Entra ID-beveiligingsgroep per printer (`SG-U-PRINTM-<printer>`, zonder spaties) vanuit een printer x gebruiker-matrix zoals gekopieerd uit Excel, met de aangevinkte gebruikers toegevoegd (op weergavenaam of UPN; dubbelzinnige of onbekende namen gemeld, niet geraden). Met `-ConfigPath` schrijft het de SID van de groep (`S-1-12-1-...`, berekend uit de object-id) in de `permissions` van die printer in `printers.json`, met behoud van `manage`-vermeldingen en vervanging van `Everyone`. Standaard een voorbeeld, `-Apply` om te wijzigen. De readme zegt wanneer een Entra ID-groep in een printer-ACL werkt (Entra ID-aanmelding op een Entra-joined apparaat) en wanneer hij iedereen buitensluit (AD-aanmelding). Menu `N` → `3` |
| Geverifieerd: syntaxcontrole; op PowerShell 7 met de Graph-cmdlets nagebootst, een matrix van 19 printers x 12 gebruikers: kopregel zonder de cel linksboven, terugval voor `Naam (AFDELING)`, een dubbelzinnige naam gemeld, een bestaande groep met een niet-aangevinkt lid met rust gelaten, voorbeeld en apply, de JSON geschreven met back-up en met behoud van de manage-vermelding; de SID-omrekening met de hand nagerekend tegen de GUID-bytes; de geschreven JSON komt door Install-Printers `Test-Configuration`. **Niet** geverifieerd: een run tegen een echte tenant, en een printer-ACL met een Entra ID-groep op een Entra-joined host |
### 2026-10-27
| Wijziging |
|--------|
| **Nieuw [`Export-Printer.ps1`](scripts/Device/Printer/Export-Printer.ps1)**, het omgekeerde van `Install-Printer.ps1`: leest de printers van een machine en schrijft één zip naar `C:\Temp` met `printers.json` (de printers en hun instellingen in het eigen formaat van Install-Printer - driver, adres, poort, LPR/SNMP, locatie, opmerking, delen, dubbelzijdig, kleur, papierformaat, standaardlade, rechten - elke driver als `"type": "path"`-bron die naar de zip wijst), de driverpakketten gekopieerd uit de driver store, het volledige standaard printticket per printer, en een `inventory.json` met de printers die de JSON niet kan beschrijven (WSD, USB, PDF, fax, printserververbindingen) en waarom. Inbox-drivers worden niet gekopieerd; rechten alleen als ze afwijken van de Windows-standaard, een Entra ID-principal als SID. `-PrintBrm` voegt de eigen `.printerExport` van Windows toe. Gedocumenteerd in de [Printer-readme](scripts/Device/Printer/readme.nl.md#export-printerps1) |
| [`menu.ps1`](menu.ps1): toets `N` is nu een printer-submenu - `1` Install-Printer, `2` Export-Printer - omdat elke letter in het hoofdmenu bezet was |
| Geverifieerd: syntaxcontrole; op Windows PowerShell 5.1 en PowerShell 7 een run op deze laptop (geen TCP/IP-printers: alle vijf komen in `inventory.json` met de reden) en een run met de poort van de AnyDesk-printer nagebootst als TCP/IP-poort - echt driverpakket gekopieerd uit de driver store, echte lade, afdrukstandaarden en ACL; de resulterende `printers.json` komt zonder problemen door Install-Printers eigen `Test-Configuration`, en `Find-DriverInf` en `Test-DriverCatalog` vinden de INF in de geëxporteerde map en accepteren de catalogushandtekening. **Niet** geverifieerd: een export van echte TCP/IP-printers, `-PrintBrm`, en een Install-Printer-run vanuit een geëxporteerde zip op een tweede machine |
### 2026-10-21
| Wijziging |
|-----------|
| [`Update-TeamsClient.ps1`](scripts/Device/Update-TeamsClient.ps1): op een FSLogix-host noemt de controle van de pakketstore niet langer elke afgemelde gebruiker een wees. "Geen sleutel onder `ProfileList`" gold als "deze gebruiker is weg", maar FSLogix verwijdert die sleutel bij elke afmelding — op twee gepoolde sessiehosts waren de "wezen" grotendeels actieve gebruikers, en `-RepairAppxStore` zou hun registraties hebben verwijderd. Met FSLogix is een vermelding nu alleen een wees als het account niet meer bestaat: de SID wordt niet herleid terwijl de groep Domain Users van dat domein dat wel wordt. Is het domein niet bereikbaar, dan wordt niets beslist en blijft de vermelding staan. Wachtende verwijderingen in de preflight volgen dezelfde regel |
| [`Update-TeamsClient.ps1`](scripts/Device/Update-TeamsClient.ps1): korter storerapport — één regel per echte wees met het registerpad eronder, en één samenvattende regel met de afgemelde gebruikers wier vermeldingen Windows bij hun volgende aanmelding afrondt, in plaats van drie regels per vermelding |
| Geverifieerd: syntaxcontrole; de indeling (lokaal / afgemeld / account weg / domein onbereikbaar / SID buiten een domein, met en zonder FSLogix) en het nieuwe rapport tegen een nagebootst register en nagebootste SID-herleiding, op PowerShell 5.1 en 7. **Niet** geverifieerd op een sessiehost: de run tegen een echte `AppxAllUserStore` en een echte domeincontroller |

### 2026-10-20 (8)
| Wijziging |
|-----------|
| [`Repair-AppxPackageStore.ps1`](scripts/Device/readme.nl.md#repair-appxpackagestoreps1): Knipprogramma 2608.41 kon op LEM-AVD-6 voor niemand geregistreerd worden, terwijl de bestanden compleet waren en elk framework boven zijn MinVersion zat. Het deployment-log (`Get-AppPackageLog`) liet zien waarom: een nieuwere build registreren laat Windows elke gebruiker op de host met een oudere bijwerken, drie daarvan waren niet aangemeld (*User was online: false*, één een verwijderd account), hun FSLogix-containers waren niet gekoppeld, en de engine stopte met `0x80070490` in de *Resolved state handler* — ook voor itceadmin. Vóór het provisionen en vóór het registreren wordt nu elke oudere build van de Store-apps in scope verwijderd voor gebruikers die niet aangemeld zijn — `Remove-AppxPackage -User`, en waar ze daarna nog vermeld staan hun AppxAllUserStore-vermeldingen, met .reg-back-up — waarna verweesde store-vermeldingen worden opgeruimd. Aangemelde gebruikers worden aan de engine overgelaten; FSLogix registreert de eigen lijst van elke gebruiker opnieuw bij de volgende aanmelding |
| Gecontroleerd: syntaxcontrole. **Niet** gecontroleerd: het verwijderen voor afgemelde gebruikers en de registratie daarna op een sessiehost — deze machine is geen multi-sessiehost en heeft hier geen beheersessie |

### 2026-10-20 (7)
| Wijziging |
|-----------|
| [`Repair-AppxPackageStore.ps1`](scripts/Device/readme.nl.md#repair-appxpackagestoreps1) `-FromHost` op een host met aangemelde gebruikers stopte vóór het deel dat ertoe doet: `Add-AppxProvisionedPackage -FolderPath` antwoordde *This operation is not supported while other users are logged on to the computer*, waardoor stap 6a — Knipprogramma registreren voor de aangemelde gebruikers — werd overgeslagen. Die weigering is niet te forceren behalve door iedereen af te melden; als het pakket al geprovisioned is, en dat is wat elke volgende aanmelding nodig heeft, meldt de run dat nu en registreert hij het toch voor de aangemelde gebruikers. Registreren valt terug van de familienaam op `-Register` vanuit het manifest van het nieuwste hoofdpakket op de host, en als beide geweigerd worden komt de eigen foutmelding van Windows per gebruiker terug (door de taak van de gebruiker geschreven in `%PUBLIC%`, gelezen en verwijderd) — eerder was nooit te zien waarom een gebruiker *niet geregistreerd* bleef |
| Gecontroleerd: syntaxcontrole; de gegenereerde opdracht per gebruiker gedraaid in een sessie op deze machine: Knipprogramma registreert, een pakket dat niet bestaat schrijft één regel met beide fouten (`0x80073CF9`). **Niet** gecontroleerd op een sessiehost: de run via een taak in de sessie van een andere gebruiker |

### 2026-10-20 (6)
| Wijziging |
|-----------|
| [`Repair-AppxPackageStore.ps1`](scripts/Device/readme.nl.md#repair-appxpackagestoreps1) `-FromHost`: Knipprogramma (en Foto's) hersteld op de pool **zonder de Store-download**, die een Entra-beheerder en een werkende winget in dat venster vraagt. De nieuwste ondertekende build die al op elke host staat wordt opnieuw voor alle gebruikers geprovisioned met `Add-AppxProvisionedPackage -FolderPath`, nadat een Deprovisioned-markering is geback-upt en verwijderd, en geregistreerd voor iedereen die aangemeld is; stap 1b toont nu de builds op de host naast de geprovisionde |
| Opgelost: de terugcontrole per gebruiker vergeleek het hoofdpakket van de gebruiker (Knipprogramma `11.2608.41.0`) met de geprovisionde versie, en dat is die van de bundel (`2022.2608.41.0`), dus elke gebruiker zou als achter gemeld zijn. Nu leest hij bundel en hoofdpakket. Door dezelfde nummering is `2022.2607.23.0` op de host een build van juli 2026, geen oude — het eerdere item van vandaag dat dat zei was fout |
| Gecontroleerd: syntaxcontrole; de buildkeuze op deze machine (bundel `2022.2608.41.0` vóór hoofdpakket `11.2608.41.0`); bundel plus hoofdpakket teruggelezen als `2022.2608.41.0`; een fan-out met `-Provision -FromHost` downloadt niets. **Niet** gecontroleerd: `Add-AppxProvisionedPackage -FolderPath` en de registratie op een sessiehost |

### 2026-10-20 (5)
| Wijziging |
|-----------|
| [`Repair-AppxPackageStore.ps1`](scripts/Device/readme.nl.md#repair-appxpackagestoreps1): de Store-download stopte meteen met *Program 'winget.exe' failed to run: The file cannot be accessed by the system* in een venster dat draait als beheeraccount waarvoor App Installer niet geregistreerd is — de winget-alias bestaat daar wel maar start niet. Elke winget-kandidaat (de alias, daarna de map van App Installer zelf, nieuwste eerst) moet nu op `--version` antwoorden voordat hij gebruikt wordt, en als geen enkele dat doet zegt de run hoe het op te lossen is (App Installer registreren in dat venster, of starten vanuit een gewoon venster met `-Credential` voor de hosts). Gecontroleerd: syntaxcontrole; de terugvallus slaat een kandidaat over die niet start en neemt de volgende. **Niet** gecontroleerd: de map van App Installer als terugval vanuit zo'n beheervenster |

### 2026-10-20 (4)
| Wijziging |
|-----------|
| [`Repair-AppxPackageStore.ps1`](scripts/Device/readme.nl.md#repair-appxpackagestoreps1) `-Name snippingtool,photos -Provision` registreert de nieuwe build voor **iedereen die op de host aangemeld is**, niet alleen voor de eigen accounts van de watchdog: op een FSLogix-pool bereikt provisionen een profiel pas bij de aanmelding die de container laadt, dus klanten die nu aangemeld zijn hielden de hele dag de kapotte build. Elke aangemelde gebruiker krijgt `Add-AppxPackage -RegisterByFamilyName` in de eigen sessie, via een eenmalige taak als die gebruiker onder `conhost --headless` (zoals de watchdog een gebruiker herstelt), en de build wordt per gebruiker teruggelezen; er wordt niets geopend of gesloten. De stap hangt niet meer af van een geïnstalleerde watchdog |
| Gecontroleerd: syntaxcontrole. **Niet** gecontroleerd: de registratie via een taak op een sessiehost — van hieruit was er geen bereikbaar |

### 2026-10-20 (3)
| Wijziging |
|-----------|
| [`Repair-AppxPackageStore.ps1`](scripts/Device/readme.nl.md#repair-appxpackagestoreps1) brengt **Knipprogramma en Foto's** in één aanroep naar de actuele Microsoft Store-build op de hele pool: `-ComputerName ... -Name snippingtool,photos -Provision`. Op LEM-AVD-6 bleef Knipprogramma *niet geregistreerd* voor `itceadmin` na elke herregistratie, terwijl de host build `2022.2607.23.0` provisionde — het klaarzetten door de watchdog vanuit de build op de host kon alleen die terugzetten. Beide apps hebben geen installer en winget heeft ze alleen uit de bron `msstore`, en die download vraagt een Entra-beheerder: daarom gebeurt de download één keer, op de machine die het script draait, waar die aanmelding beantwoord kan worden; de bundel, zijn frameworks en de offline licentie worden op handtekening gecontroleerd, naar elke host gekopieerd en geprovisioned met `Add-AppxProvisionedPackage -DependencyPackagePath -LicensePath`, nadat een Deprovisioned-markering is geback-upt en verwijderd. Daarna registreert de geïnstalleerde watchdog de apps opnieuw voor zijn eigen accounts die op die host aangemeld zijn (`Watch-M365Apps.ps1 -User`); andere profielen krijgen ze bij hun volgende aanmelding. Nieuw: afkortingen `snippingtool` / `snip` / `photos`, parameter `-StoreFolder`, en kolommen Knipprogramma / Foto's in de pooltabel |
| Gecontroleerd: syntaxcontrole; een fan-out `-ComputerName ... -Name snippingtool,photos,teams -CheckOnly` tegen een onbereikbare host (geen download zonder `-Provision`, de nieuwe kolommen in de pooltabel); de afkortingen worden `Microsoft.ScreenSketch` / `Microsoft.Windows.Photos`; op een nagebootste downloadmap wordt de bundel gekozen boven een groter los pakket, en worden de frameworks en de licentie gevonden. **Niet** gecontroleerd: de msstore-download zelf (die vraagt een aanmelding als Entra-beheerder, die deze sessie niet heeft), `Add-AppxProvisionedPackage` met de licentie op een sessiehost, en de `-User`-run van de watchdog gestart vanuit een remoting-sessie |

### 2026-10-20 (2)
| Wijziging |
|-----------|
| [`Watch-M365Apps.ps1`](scripts/RDS/readme.nl.md#watch-m365appsps1) stuurde **elke run** een *repair-failed*-kaart — op LEM-AVD-6 elke minuut — terwijl hij niets deed: de regel die een run schrijft voor een herstel dat door de cooldown wordt tegengehouden (`itceadmin SnippingTool: already repaired at 08:42 - not again within 4 h`, sinds vanochtend) telde als herstel, en een herstel wordt gemeld ongeacht `-RenotifyHours`. Alleen een overgeslagen hostherstel was daarvan uitgezonderd. Overgeslagen herstel van één app voor één gebruiker, van ons of van een klant, nu ook: hetzelfde probleem wordt opnieuw gemeld na `-RenotifyHours`, of meteen als het verandert of er echt iets hersteld wordt |
| Gecontroleerd: syntaxcontrole; het filter tegen de acties van de kaart van LEM-AVD-6 (alleen overgeslagen: niets gedaan; met een reset: wel iets gedaan). **Niet** gecontroleerd op de host: waarom de run elke minuut gestart wordt, en waarom Knipprogramma voor `itceadmin` *niet geregistreerd* blijft na registratie op familienaam — daarvoor is het log van de host nodig |

### 2026-10-20
| Wijziging |
|-----------|
| [`Watch-M365Apps.ps1`](scripts/RDS/readme.nl.md#watch-m365appsps1) bewaakt nu ook **Foto's** (Photos, `Microsoft.Windows.Photos`, `Photos.exe`), als vijfde app. Foto's is de standaard-app voor `.jpg`: foto's als mailbijlage gingen op de sessiehosts niet open, buiten de cloud wel, en niets meldde het. Het krijgt dezelfde behandeling als Knipprogramma — klaargezet op de host, geregistreerd en `Ok` voor elke aangemelde gebruiker, gestart voor ons eigen account, een geweigerde opening of mislukte registratie opnieuw geregistreerd in de sessie van de gebruiker — en wordt, net als Knipprogramma, opnieuw klaargezet vanuit de ondertekende build die al op de host staat: winget heeft beide alleen uit de bron `msstore` (`9WZDNCRFJBH4`, `9MZ95KL8MR0L`), en die download vraagt een Entra-beheerder, dus er is geen installer om ze vandaan te halen. Knipprogramma zelf is ongewijzigd. Een geïnstalleerde watchdog houdt zijn app-lijst uit `config.json`: installeer hem opnieuw om Foto's te laten bewaken |
| Een app die **in ons eigen account** niet startte, werd elke run gereset, zonder de cooldown die klanten hebben — en de mislukte start van elke run (TWinUI 5961, een crash) startte 30 seconden later de volgende run. Ons eigen account heeft nu dezelfde `-RepairCooldownHours` per app, en zijn herstel wordt vastgelegd zoals dat van een klant, zodat wat het herstel zelf de 3 minuten erna logt niet meer als nieuwe storing telt. Nog steeds stuk wordt nog steeds gemeld (`-RenotifyHours`) |
| [`Get-M365AppsLog.ps1`](scripts/RDS/readme.nl.md#get-m365appslogps1) kent `Photos` als `-App`; de pin van de watchdog ervoor gaat naar `1c892a0` (SHA-256 gecontroleerd tegen wat GitHub serveert). Het installatiecommando in de RDS-readme gaat naar de nieuwe watchdog-commit — de oude pin wees naar een commit die niet meer in de geschiedenis staat |
| Gecontroleerd: syntaxcontrole van beide scripts en het menu; het manifest van Foto's (applicatie `App`, `Photos.exe`, familie `Microsoft.Windows.Photos_8wekyb3d8bbwe`) gelezen op een Windows 11-machine; winget kent Foto's en Knipprogramma alleen uit `msstore`, en `winget download` weigerde zonder Entra-beheerder; `Get-M365AppsLog.ps1 -App Photos,SnippingTool` komt door de parametercontrole (de run zelf vraagt verhoogde rechten, hier niet beschikbaar). **Niet** gecontroleerd: een watchdog-run op een sessiehost — de pool was van hieruit niet bereikbaar — noch `Add-AppxProvisionedPackage -FolderPath` voor Foto's, noch hoe de n8n-workflow de extra kolom `Photos` toont |

### 2026-10-19 (10)
| Wijziging |
|-----------|
| [`Set-SharePointFolderAccess.ps1`](scripts/SharePoint/readme.nl.md#set-sharepointfolderaccessps1) accepteert de maplink rechtstreeks uit de browser (`…/Forms/AllItems.aspx?id=…`) en leest de map uit de `id`. De live proefdraai stopte bij `Folder 'Shared Documents/General/Teamleads' not found`: op die site is de URL van de bibliotheek `Gedeelde documenten`, omdat die URL de taal volgt waarin de site is aangemaakt - de eigen hint van het script dat het "meestal Shared Documents" is, wees de verkeerde kant op. Een map die niet gevonden wordt, toont nu de documentbibliotheken van de site met hun echte URL |
| Geverifieerd: syntaxcheck; linkcheck; het uitlezen van de echte browserlink van de klant. Live op de tenant: `-GrantSiteAdmin` kende sitecollectiebeheerder toe en haalde het weer weg toen de run stopte. **Niet** geverifieerd: een run voorbij het opzoeken van de map |

### 2026-10-19 (9)
| Wijziging |
|-----------|
| [`Set-SharePointFolderAccess.ps1`](scripts/SharePoint/readme.nl.md#set-sharepointfolderaccessps1) kreeg `ownersGroup` / `-OwnersGroup`, de volledige naam van de owners-groep. Met het prefix dat de klant wilde (`LBM`) was dat altijd `LBM - Owners`, wat leest als de eigenaren van het hele team; het kan nu `LBM - Teamleads Owners` zijn terwijl de andere groepen `LBM - Team Clara` enzovoort blijven. De help van `-GroupPrefix` beschreef ook nog de oude standaard; die noemt nu beide |
| Geverifieerd: syntaxcheck; linkcheck. **Niet** geverifieerd: een run op de tenant |

### 2026-10-19 (8)
| Wijziging |
|-----------|
| [`Set-SharePointFolderAccess.ps1`](scripts/SharePoint/readme.nl.md#set-sharepointfolderaccessps1): de eerste live run met `-GrantSiteAdmin` stopte bij `Could not determine the signed-in account ... You are not signed in. Please use Connect-PnPOnline`. De aangemelde beheerder werd gelezen met `Get-PnPProperty` zonder `-Connection`; die cmdlet wil een "huidige" PnP-verbinding voordat hij naar het object kijkt, en dit script heeft alleen teruggegeven verbindingen. Het account wordt nu met de web meegeladen (`Get-PnPWeb -Includes CurrentUser`). `Find-SiteContent.ps1` en `Restore-RecycleBinItems.ps1` lezen het op dezelfde manier en zijn hier niet aangepast |
| Geverifieerd: syntaxcheck; `Get-PnPWeb -Includes` en `Get-PnPProperty -Connection` bestaan in de geïnstalleerde PnP.PowerShell. **Niet** geverifieerd: de nieuwe run op de tenant |

### 2026-10-19 (7)
| Wijziging |
|-----------|
| [`Set-SharePointFolderAccess.ps1`](scripts/SharePoint/readme.nl.md#set-sharepointfolderaccessps1) maakt nu standaard **Entra ID-beveiligingsgroepen** in plaats van SharePoint-groepen. SharePoint-groepen bestaan alleen binnen één site, dus de klant kon ze niet zien of beheren in Entra naast zijn andere groepen. De groepen worden via Microsoft Graph aangemaakt (delegated beheerdersaanmelding, `Group.ReadWrite.All`; `Group.Read.All` bij een proefdraai), de mensen in `owners` worden bij het aanmaken eigenaar van elke groep - zodat de aangemelde beheerder niet als bijwerking eigenaar wordt - en de groepen krijgen rechten op de mappen via hun claim. De owners beheren het lidmaatschap in Mijn groepen. Mensen worden in Entra opgezocht op UPN of primair adres voordat er iets verandert. Een bestaande groep met dezelfde naam wordt hergebruikt, maar meerdere ervan, of een on-premises gesynchroniseerde, niet-beveiligings- of dynamische groep stopt de run. Het standaardprefix wordt `<site> - <map>`, omdat Entra-namen tenantbreed zijn. `-GroupType SharePoint` houdt de groepen binnen de site |
| Geverifieerd: syntaxcheck; linkcheck; de Graph-URL's die het script opbouwt. **Niet** geverifieerd: alle Graph-aanroepen, de toekenning via claim van een net aangemaakte groep, en de instelling voor Mijn groepen in deze tenant |

### 2026-10-19 (6)
| Wijziging |
|-----------|
| [`Set-SharePointFolderAccess.ps1`](scripts/SharePoint/readme.nl.md#set-sharepointfolderaccessps1) kreeg `-GrantSiteAdmin`, `-KeepSiteAdmin` en `-AdminUpn`, zoals in `Find-SiteContent.ps1` en `Restore-RecycleBinItems.ps1`. De eerste live run registreerde de app en meldde aan, en stopte daarna bij `Get-PnPWeb: Attempted to perform an unauthorized operation`: de Global Administrator waarmee werd aangemeld was geen lid van het team van de klant, en die rol alleen geeft geen toegang tot de inhoud van een site. Met `-GrantSiteAdmin` wordt de beheerder via de tenant-adminsite sitecollectiebeheerder voor de duur van de run; de hele run na het toekennen staat in een `try`/`finally`, dus de rechten worden ook weer weggehaald als een adres niet gevonden wordt of een wijziging faalt. Zonder de switch zegt dezelfde fout nu dat je hem moet gebruiken |
| Geverifieerd: syntaxcheck; linkcheck; de app-registratie op de live tenant (app aangemaakt, scopes toegestaan, client-ID bewaard) en de delegated aanmelding, die tot de unauthorized-fout kwam. **Niet** geverifieerd: het toekennen en weghalen van de rechten, en alles daarna |

### 2026-10-19 (6)
| Wijziging |
|--------|
| Een map voor batchmonitoring verwijderd die voor één klantomgeving geschreven was; klantspecifiek materiaal hoort niet in deze publieke repo. De vermeldingen in de maptabellen, de repositoryboom, de scriptcategorieën en de versiegeschiedenis zijn ook weg |
| [`Test-FileIODiagnostics.ps1`](scripts/Network/readme.nl.md#test-fileiodiagnosticsps1) en [`Test-AuthNetworkDiagnostics.ps1`](scripts/Network/readme.nl.md#test-authnetworkdiagnosticsps1) gebruikten in hun voorbeelden de paden en servernaam van die omgeving; nu neutrale (`D:\Data\Work`, `fileserver`, `D:\Logs`) |
| Geverifieerd: syntaxcheck; linkcheck; geen verwijzingen meer in de tree |

### 2026-10-19 (5)
| Wijziging |
|-----------|
| [`Set-SharePointFolderAccess.ps1`](scripts/SharePoint/readme.nl.md#set-sharepointfolderaccessps1) meldt nu aan zoals de andere SharePoint-scripts. De eerste live run tegen een tenant stopte met `PnP needs -ClientId ... or an entry for that tenant in pnp.appid.json`: het las alleen een client-ID die eerst door een ander script geregistreerd moest zijn. Het registreert de app nu zelf bij de eerste run (Graph-aanmelding als beheerder, public-client app `-AppName`, delegated `AllSites.FullControl` met beheerderstoestemming), bewaart de client-ID per tenant in `pnp.appid.json`, wacht tot de nieuwe app overal bekend is en probeert de aanmelding opnieuw. Een client-ID die een ander script al bewaarde, wordt hergebruikt |
| Geverifieerd: syntaxcheck; linkcheck; de proefdraai kwam op de live tenant tot de aanmeldstap en toonde de config correct voordat hij faalde op de ontbrekende app-registratie. **Niet** geverifieerd: de app-registratie en alles na de aanmelding |

### 2026-10-19 (4)
| Wijziging |
|-----------|
| [`Set-SharePointFolderAccess.ps1`](scripts/SharePoint/readme.nl.md#set-sharepointfolderaccessps1): `personalFolders` accepteert ook `"all"`, waarmee ook de owners een persoonlijke map krijgen. Owners kregen er nooit een, omdat ze toch overal bij kunnen - maar in een map van de teamleads zelf zijn de teamleads de owners en willen ze toch een eigen map. Met `true` zou alleen de ene teamlead die geen owner is er een hebben gekregen. Een andere waarde dan `true`, `false` of `"all"` stopt de run nu in plaats van als `true` gelezen te worden |
| Opgemerkt tijdens het schrijven: `$true -eq 'all'` is `$true` in PowerShell, dus een eerste versie liet elke `"personalFolders": true` werken als `"all"`. De waarde wordt nu als tekst vergeleken |
| Geverifieerd: syntaxcheck; linkcheck; de config-parsing apart gedraaid (`true`, `"all"`, een gewone lijst, geen waarde, en een ongeldige waarde die geweigerd wordt) en de tekstvergelijking. **Niet** geverifieerd: een run tegen een tenant |

### 2026-10-19 (3)
| Wijziging |
|-----------|
| [`Set-SharePointFolderAccess.ps1`](scripts/SharePoint/readme.nl.md#set-sharepointfolderaccessps1) werkt nu **via SharePoint-groepen** in plaats van elke persoon op elke map rechten te geven. Met directe rechten betekende elke nieuwe of vertrekkende medewerker de config aanpassen en het script opnieuw draaien; nu is er één groep per submap (`<prefix> - <submap>`) en een Owners-groep uit de nieuwe lijst `owners`, die Volledig beheer krijgt op alles wat het script beheert en eigenaar is van elke groep, zodat de teamleads zelf leden toevoegen en weghalen. `-DirectAccess` houdt de rechten per persoon |
| Nieuw: **persoonlijke mappen**. Met `personalFolders` op een submap (of `-PersonalFolders`) krijgt elke genoemde niet-owner daarin een map met zijn weergavenaam, alleen bereikbaar voor die persoon en de owners. Gevraagd zodat elke medewerker een eigen map heeft naast de gedeelde teammap |
| Groepslidmaatschap wordt standaard alleen aangevuld; mensen die de owners zelf hebben toegevoegd worden gemeld en blijven erin, zodat een nieuwe run hun werk niet terugdraait. `-SyncMembers` maakt de groepen gelijk aan de config. Owners die ook als lid genoemd zijn, krijgen Volledig beheer, nooit de lagere rol. Na `-Apply` worden de groepspagina's getoond |
| Geverifieerd: syntaxcheck; linkcheck. **Niet** geverifieerd: een run tegen een tenant - het aanmaken en het eigenaarschap van de groepen, het bijwerken van het lidmaatschap, de persoonlijke mappen, en of owners met alleen Volledig beheer op de mappen de groepspagina kunnen openen om leden te beheren |

### 2026-10-19 (2)
| Wijziging |
|-----------|
| [`Set-SharePointFolderAccess.ps1`](scripts/SharePoint/readme.nl.md#set-sharepointfolderaccessps1) beperkt mensen nu echt tot **hun eigen submap**. Het Lezen op de bovenliggende map, bedoeld om naar de eigen submap te kunnen bladeren, liet iedereen in de config ook elk bestand direct in die map openen en elke submap die de config niet noemde - het script waarschuwde alleen voor dat laatste. Alles direct in de bovenliggende map dat geen geconfigureerde submap is, wordt nu afgesloten voor de eigenaren (overname verbroken, iedereen anders verwijderd); `-KeepOtherItems` geeft het oude gedrag terug: ongemoeid laten en melden |
| Geverifieerd: syntaxcheck; linkcheck. **Niet** geverifieerd: een run tegen een tenant |

### 2026-10-19
| Wijziging |
|-----------|
| [`Set-SharePointFolderAccess.ps1`](scripts/SharePoint/readme.nl.md#set-sharepointfolderaccessps1) toegevoegd voor de terugkerende vraag "mensen mogen alleen bij hun eigen submap, lezen en schrijven, verder niets". Tot nu toe gebeurde dat per map met de hand in de browser: overname verbreken, Leden weghalen, elke persoon toevoegen - makkelijk om één map fout te doen en achteraf niet te controleren. Eén JSON-config (of `-Access`) noemt nu de submappen en hun mensen; het script maakt ontbrekende submappen aan, geeft de bovenliggende map Lezen voor iedereen die genoemd is (of alleen eigenaren met `-ParentAccess None`) en elke submap `Contribute` voor precies zijn mensen, en verwijdert iedereen anders, deellinks inbegrepen. Bewust behouden: de Eigenaren-groep van de site, de eigenaren van de M365-groep en systeemvermeldingen Beperkte toegang |
| Elk adres wordt opgezocht voordat er iets verandert, dus een typfout stopt de run met de mappen onaangeroerd in plaats van halverwege. Rollen worden op type gekozen, niet op naam, dus Nederlandse en Franse sites werken hetzelfde. Standaard een proefdraai; `-Apply` leest de rechten per map terug; elke run schrijft een CSV, ook als een wijziging halverwege faalt. Niet toegevoegd aan `menu.ps1`: elke toets daar is bezet, en de andere SharePoint-inhoudsscripts staan er ook niet in |
| Geverifieerd: syntaxcheck; linkcheck. **Niet** geverifieerd: een run tegen een tenant - het verbreken van de overname, de verwijderingen, het teruglezen en het aanmaken van ontbrekende submappen zijn nog niet uitgevoerd |

### 2026-10-16 (2)
| Wijziging |
|-----------|
| [`Watch-M365Apps.ps1`](scripts/RDS/readme.nl.md#watch-m365appsps1) **zet Knipprogramma nu zelf klaar** als de host dat niet doet. De eerste run op LEM-AVD-4 meldde `SnippingTool NotProvisioned` — nieuwe profielen krijgen het niet — en het hostherstel kon niet helpen: `Repair-AppxPackageStore.ps1` heeft er geen installer voor. De nieuwe `Add-ProvisionFromDisk` zet het opnieuw klaar vanuit de door Microsoft ondertekende build die al in `WindowsApps` staat (een gebruiker heeft het nog geregistreerd) met `Add-AppxProvisionedPackage -Online -FolderPath`, eerst de bundel, na een back-up en verwijdering van een `Deprovisioned`-markering, en leest de lijst met klaargezette apps terug. Een veld `FromDisk` per app zegt welke apps zo gaan |
| Een blijvend probleem werd **elke run** opnieuw gemeld zolang het hostherstel zijn cooldown afwachtte: de regel "Host repair skipped" telde als actie, en elke actie stuurde de melding opnieuw. Een overgeslagen herstel doet dat niet meer; hetzelfde probleem komt terug na `-RenotifyHours`, of als er echt iets gedaan is |
| Gecontroleerd: syntaxcontrole; op een Windows 11-machine hebben zowel de bundelmap als de map van het hoofdpakket van Knipprogramma in `WindowsApps` een `AppxSignature.p7x` (de bundel ook `AppxMetadata\AppxBundleManifest.xml`) — dat is wat `-FolderPath` krijgt. **Niet** gecontroleerd: `Add-AppxProvisionedPackage -FolderPath` vanuit een geïnstalleerde `WindowsApps`-map op een sessiehost — het teruglezen in de run en de melding zeggen of het gelukt is |

### 2026-10-16
| Wijziging |
|-----------|
| [`Watch-M365Apps.ps1`](scripts/RDS/readme.nl.md#watch-m365appsps1) bewaakt nu ook **Knipprogramma** (Snipping Tool, `Microsoft.ScreenSketch`, `SnippingTool.exe`), als vierde app naast Teams, de nieuwe Outlook en Copilot. Knipprogramma werkte niet meer op de AVD-pool en niets meldde het: de watchdog kende maar drie apps. Het krijgt nu dezelfde behandeling als Teams en Outlook — klaargezet op de host, geregistreerd en `Ok` voor elke aangemelde gebruiker, gestart en nog draaiend voor ons eigen account, een geweigerde opening (TWinUI 5961) of mislukte registratie opnieuw geregistreerd in de eigen sessie van de gebruiker, crashes en hangs gemeld. Het gaat **niet** mee in de update om de zes uur (`-Latest -Provision`): de Store houdt het actueel en er is geen feed of installer voor — een nieuw veld `Latest` per app zegt welke wel. Een hostherstel ervoor draait `Repair-AppxPackageStore.ps1 -Name Microsoft.ScreenSketch -Provision`, dat een kapotte store-vermelding of Deprovisioned-markering opruimt maar de app niet kan downloaden. Een geïnstalleerde watchdog houdt de applijst uit zijn `config.json`: installeer hem opnieuw om Knipprogramma te laten bewaken |
| [`Get-M365AppsLog.ps1`](scripts/RDS/readme.nl.md#get-m365appslogps1) kent `SnippingTool` ook als `-App` — de watchdog geeft hem de apps van een bevinding mee, en de oude `ValidateSet` had die aanroep geweigerd, zodat er geen bewijs verzameld werd. De downloadpin van de watchdog ervoor gaat naar `3afc2e0` (SHA-256 gecontroleerd tegen wat GitHub serveert). Menu-items `Y` en `Q` noemen de nieuwe app |
| Gecontroleerd: syntaxcontrole van beide scripts en het menu; het manifest van Knipprogramma (één applicatie `App`, `SnippingTool\SnippingTool.exe`, zichtbaar in Start) gelezen op een Windows 11-machine — dat is wat de starttest opent. **Niet** gecontroleerd: een watchdog-run op een sessiehost — de pool was van hieruit niet bereikbaar — en hoe de n8n-workflow de extra kolom `SnippingTool` in `users` toont |

### 2026-10-14
| Wijziging |
|-----------|
| Nieuw [`scripts/Exchange/Send-MailboxForward.ps1`](scripts/Exchange/readme.nl.md#send-mailboxforwardps1): alle mail van een mailbox doorsturen naar een ander adres — een doorstuurregel voor nieuwe mail (Exchange Online, intern doel als `ForwardingAddress`, extern als `ForwardingSmtpAddress` met een waarschuwing als het uitgaande spambeleid het blokkeert) en de mail van de afgelopen `-Days` dagen (of sinds `-After`) één voor één doorgestuurd via Graph, oudste eerst. Het vervangt een eenmalig script voor één klant, met bron- en doeladres hard in de code en voor het Graph-deel alleen een zelf gemaakte app registration of Full Access + Send As; het was nooit gecommit en stond in `scripts/Teams/`. Graph gaat nu zoals bij de andere mailboxscripts: een tijdelijke app registration (`Mail.Read` + `Mail.Send` applicatie) die aan het eind wordt verwijderd, je eigen app (`-ClientId` met secret of certificaat, `-AppOnly`), of `-Delegated`. Alles via gewone REST — ook het certificaat, als ondertekende client assertion — dus het kan niet botsen met de MSAL van de Exchange-module. Standaard een voorbeeld, `-Apply` om uit te voeren; het venster eindigt bij de start van de run, zodat regel en inhalen een bericht nooit twee keer sturen; `-DelaySeconds` (2.1) blijft onder de 30 berichten per minuut van Exchange. Menu: Exchange-submenu `M` |
| Geverifieerd: syntaxcontrole; de parametercontroles (niets te doen, een ongeldige `-ForwardTo`, `-ClientId` zonder secret); de client assertion voor het certificaat gebouwd met een wegwerp-zelfondertekend certificaat — RS256, `x5t` klopt met de thumbprint, handtekening geldig tegen de publieke sleutel. **Niet** geverifieerd: een run tegen een tenant (doorstuurregel, tijdelijke app, het doorsturen zelf) |

### 2026-10-13 (4)
| Wijziging |
|--------|
| [`Watch-M365Apps.ps1`](scripts/RDS/Watch-M365Apps.ps1) `-User` vond een aangemelde gebruiker niet: op LEM-AVD-6 heet het account van Kris in zijn sessie `AIRPORTS\kris.vand (81E1E8C7)` — `quser` toont `kris.vand` — en de naam werd exact vergeleken, dus zowel `kris.vand` als zijn UPN gaven *not signed in on this host*. Een naam wordt nu eerst vergeleken op de SID waar Windows hem naar opzoekt (een UPN, `DOMEIN\gebruiker`), daarna op de gebruikersnaam met of zonder dat achtervoegsel. Alleen een voornaam past nog steeds bij niemand, zodat hij niet de verkeerde gebruiker kan raken |
| Geverifieerd: syntaxcontrole; de vergelijking lokaal gedraaid op een sessie met de naam `AIRPORTS\kris.vand (81E1E8C7)` (`kris.vand`, `AIRPORTS\kris.vand`, de volledige naam en `kris.vand@...` passen, `kris` niet) en op SID met het eigen account van dit werkstation. **Niet** geverifieerd: het opzoeken van zijn UPN in het AIRPORTS-domein op de host |

### 2026-10-13 (3)
| Wijziging |
|--------|
| [`Watch-M365Apps.ps1`](scripts/RDS/Watch-M365Apps.ps1) was veel trager sinds de `users`-tabel van 2026-10-13: die vroeg `Get-AppxPackage -User` opnieuw voor elke gebruiker en app, bovenop de controle die net hetzelfde had gevraagd — en zo'n aanroep duurt 3–4 seconden (gemeten op een werkstation), dus op een host met 15 gebruikers duurde een run minuten langer, twee keer in een run met herstel. De controle en de tabel delen nu één antwoord per gebruiker en pakket; voor het teruglezen na een herstel wordt het opnieuw gelezen, en de controle direct na een herstel of voor het openen van een app komt er nooit uit. De tabel kost alleen extra voor gebruikers in hun eerste 10 minuten |
| Geverifieerd: syntaxcontrole, de `-User`-flow opnieuw met nagebootst registreren en openen (zelfde resultaat als voorheen), en de kosten van één `Get-AppxPackage`-aanroep gemeten (3–4 s op naam, 16 s voor alle pakketten, dus bundelen helpt niet). **Niet** geverifieerd: de looptijd op een sessiehost |

### 2026-10-13 (2)
| Wijziging |
|--------|
| [`Watch-M365Apps.ps1`](scripts/RDS/Watch-M365Apps.ps1) `-User <naam> [-App ...]`: voor één gebruiker, op ons verzoek en nu — per app die bij hem niet draait opnieuw geregistreerd in zijn sessie op familienaam, **voor hem geopend**, en hij moet 15 seconden later nog draaien; zo niet, dan wordt de crash, hang of mislukte opening van dat moment genoemd. Geen wachttijd en geen afkoeltijd; niets gereset of gesloten; een app die al draait blijft ongemoeid. Al zijn apps ervoor en erna, een melding aan n8n (`repaired` / `repair-failed`, probleem `OnRequest`), een eigen log `Watch-M365Apps_User_<datum>.log`, en het herstel vastgelegd in `state.json` zodat de volgende run de events ervan niet meetelt. Tot nu toe kon een klant wiens app geregistreerd en `Ok` was maar niet opende — Kris en Copilot, waarvan `copilotapp.exe` geen TWinUI-event achterlaat — niet geholpen of getest worden: de watchdog start uit zichzelf niets bij klanten, en de starttest draaide alleen voor ons eigen account. De IT Glue-procedure heeft het commando onder *Stap 2* |
| Geverifieerd: syntaxcontrole; de hele `-User`-flow lokaal gedraaid in Windows PowerShell 5.1 op de eigen sessie van dit werkstation, met registreren, de pakketcontrole en het openen nagebootst (een geslaagd pad voor Teams en Outlook en een mislukt pad voor Copilot): de tabellen ervoor en erna, de melding, exitcode 1 en de regels in `state.json` klopten. **Niet** geverifieerd: een echte registratie en opening in de sessie van een klant op een sessiehost |

### 2026-10-13
| Wijziging |
|--------|
| [`Watch-M365Apps.ps1`](scripts/RDS/Watch-M365Apps.ps1): een run viel in zijn geheel om met *The property 'Sid' cannot be found on this object* (LEM-AVD-6, 13-10 07:52) als een `explorer.exe` sloot terwijl de sessies gelezen werden — een gebruiker die zich afmeldt, of Explorer die herstart. De SID wordt nu veilig gelezen en dat proces overgeslagen. Een foutmelding noemt nu ook de regel waar het misging, en de log bevat de stack |
| Elke melding bevat `users`: elke aangemelde gebruiker met per app diens build (of *not registered*, een status die niet `Ok` is, *files gone*) en of de app in diens sessie draait — vóór het herstel en erna — en dezelfde tabel staat elke run in de log. Tot nu toe noemde een melding alleen de gebruikers met een bevinding, zodat een klacht van iemand die de watchdog gezond vond nergens tegen te controleren was |
| Eén gebeurtenis gaf vier Teams-kaarten in drie minuten voor één gebruiker (LEM-AVD-6, 13-10 07:31–07:35): een event dat binnenkwam tussen de start van een run en het lezen, werd door de volgende run opnieuw gelezen, die de al herstelde gebruiker vanwege de afkoeltijd als *repair-failed* meldde, en daarna *recovered*. Elke run leest nu events tot een vast moment en de volgende begint daar, en events van een gebruiker en app tot 3 minuten na ons eigen herstel ervan vallen weg, niet alleen die eromheen. Een eventgebruiker die niet aangemeld was heet nu `DOMEIN\gebruiker`, zoals een sessie hem noemt, niet naar de profielmap — dezelfde gebruiker was twee bevindingen (`bjorn.tjaeckx` en `AIRPORTS\bjorn.tjaeckx`) |
| Geverifieerd: syntaxcontrole; `Get-UserStatus` en het veilig lezen van de SID lokaal gedraaid op de eigen sessie van dit werkstation in Windows PowerShell 5.1 (één regel, builds en *running* juist); de StrictMode-fout nagebootst op een ontbrekende `Sid`. **Niet** geverifieerd: een run op een sessiehost, het eventvenster over twee echte runs |

### 2026-10-12 (2)
| Wijziging |
|--------|
| [`Watch-M365Apps.ps1`](scripts/RDS/Watch-M365Apps.ps1) `-Install` geeft de taak meer triggers dan het interval: 12 minuten na elke aanmelding, 30 seconden nadat Teams / Outlook / Copilot niet wilde openen (TWinUI `5961`), crashte of vastliep (Application Error `1000` / Application Hang `1002`, gefilterd op de drie exe's), en 2 minuten na een mislukte pakketregistratie (AppXDeploymentServer `401`/`404`). Tot nu toe wachtte een gebruiker die zich aanmeldde met een kapotte app, of wiens app niet opende, tot een heel interval (standaard 30 minuten) plus de 10 minuten wachttijd voordat er iets werd gecontroleerd of hersteld. De afkoeltijden, de wachttijd en wat er bij een klant hersteld wordt zijn ongewijzigd; een trigger tijdens een lopende run vervalt (`IgnoreNew`) en de gebeurtenissen ervan leest de volgende run. Hosts krijgen de triggers door `-Install` opnieuw te draaien |
| Geverifieerd: syntaxcontrole; de triggers zoals `-Install` ze bouwt geregistreerd op een testtaak op een Windows 11-werkstation (zonder verhoogde rechten, dus zonder de aanmeldtrigger, die beheerdersrechten vraagt) en teruggelezen met hun vertraging en query, en elke query gedraaid met `Get-WinEvent -FilterXml`. **Niet** geverifieerd: `-Install` op een sessiehost, een run die echt door een aanmelding of gebeurtenis start, en hoe vaak AppX `401`/`404` op een drukke host voorkomen |

### 2026-10-12
| Wijziging |
|--------|
| [`Repair-AppxPackageStore.ps1`](scripts/Device/Repair-AppxPackageStore.ps1) `-RemoveOld`: een live run op een FSLogix-host (Outlook, `-Latest -Provision -RemoveOld`) eindigde met 4 *Store orphans* in stap 7 die stap 5 niet had gevonden: build 922.300 per gebruiker verwijderen voor twee gebruikers zonder profiel op de host liet de deployment engine een end-of-life-vermelding voor de oude build en een gebruikersregistratie voor 929.200 klaarzetten — en de end-of-life-vermeldingen schreef hij opnieuw nadat 6b ze had verwijderd. Stap 6b ruimt na een korte wachttijd opnieuw verweesde storevermeldingen op (dezelfde functie, dezelfde `.reg`-back-up als stap 5), zodat de run niet meer faalt op vermeldingen die hij zelf heeft veroorzaakt |
| 6b waarschuwt alleen nog over draaiende `olk` / `ms-teams` voor de pakketten die het opruimt (een run voor alleen Outlook waarschuwde over `ms-teams`), en de meerregelige *Catastrophic failure* van `Remove-AppxPackage -AllUsers` staat op één regel |
| Geverifieerd: syntaxcontrole, en de nieuwe opruimfunctie offline met gemockte storevermeldingen in PowerShell 7 en 5.1 (verwijdert, telt, weigert zonder back-up). **Niet** geverifieerd: een live run — of de engine de vermeldingen na 5 seconden wachten opnieuw schrijft, blijkt bij de volgende run |

### 2026-10-10 (10)
| Wijziging |
|--------|
| De n8n-flow *ITCE – M365 App Watchdog → Teams* kent de nieuwe meldingen van [`Watch-M365Apps.ps1`](scripts/RDS/Watch-M365Apps.ps1): `updated` wordt 🆕 **NIEUWE VERSIE** met per app een regel *oud → nieuw* en de versies op de host; *BuildMissing* heet *versie ontbreekt op de host* en *NoShortcut* *geen snelkoppeling in het Startmenu*; een herstelde hostbevinding zegt *hersteld op de host* in plaats van *bij deze gebruiker*. Tot nu toe stonden die er met hun ruwe naam, en viel `updated` terug op een *PROBLEEM*-kaart |
| Geverifieerd: de kaartcode lokaal (Deno) gedraaid op een `updated`, een `repaired` met *BuildMissing* / *NoShortcut* en een oude payload zonder de nieuwe velden gaf de verwachte titel, labels en regels; de flow is opgeslagen en gepubliceerd. **Niet** geverifieerd: een echte kaart in het CIPP-kanaal |

### 2026-10-10 (9)
| Wijziging |
|--------|
| **De nieuwe Outlook viel steeds weg op LEM-AVD-5** (n8n, 10-10): bij elke nieuwe aanmelding mislukte de registratie 10-16 keer met `0x80073CF9` / `0x80070490`, de watchdog herregistreerde elke gebruiker tot 30 minuten later, en het ene hostherstel (13:02) veranderde niets. [`Repair-AppxPackageStore.ps1`](scripts/Device/readme.nl.md#repair-appxpackagestoreps1) zocht de build die gebruikers vragen alleen in het FSLogix-log, dat er op die host geen noemde, dus had het niets om klaar te zetten en eindigde het met 0. Nu telt ook een AppX-registratie die met `0x80070490` mislukte voor een build waarvan de bestanden niet op de host staan, en `-Provision` zet die build klaar vanaf Microsofts CDN |
| [`Watch-M365Apps.ps1`](scripts/RDS/Watch-M365Apps.ps1) noemt bij elke mislukte registratie de gevraagde build, en maakt van `0x80070490` voor een Teams-/Outlook-build die nieuwer is dan wat de host klaarzet een hostbevinding *BuildMissing*: het hostherstel draait meteen (één keer per build, niet tegengehouden door de pauze) in plaats van elke gebruiker bij elke aanmelding opnieuw te registreren, en het geldt als hersteld zodra de host die build klaarzet. De mislukking die zijn eigen herregistratie onderweg logt (in de volgende run gezien als "1x ... last at" het hersteltijdstip, elke run) telt niet meer. De watchdog en [`Update-SessionHostImage.ps1`](scripts/RDS/Update-SessionHostImage.ps1) pinnen het hulpscript op `abe8202` |
| Geverifieerd: syntax; `Get-OpenFailure` met nagebootste events - twee gebruikers die Outlook 1.2026.1001.300 vragen op een host met 929.200 geven *BuildMissing* plus hun eigen bevindingen met de build, en het event van ons eigen herstel valt weg; het AppX-berichtformaat past op de pakket-regex; de gepinde hashes kloppen met wat GitHub serveert. **Niet** geverifieerd: welke build gebruikers op LEM-AVD-5 echt vragen en of Microsofts CDN die serveert; een run op een sessiehost; de n8n-kaart toont *BuildMissing* / *NoShortcut* onder hun ruwe naam |

### 2026-10-10 (8)
| Wijziging |
|--------|
| [`Watch-M365Apps.ps1`](scripts/RDS/Watch-M365Apps.ps1) bewaakt de **nieuwe, unified Microsoft Copilot-app** in plaats van de oude. Tot nu toe telde de oude Microsoft 365 Copilot-app (`MicrosoftOfficeHub`) of consumenten-Copilot als Copilot, en met de unified app op de host gold elke gebruiker als in orde zonder test - de app werd nooit gestart. Nu telt alleen de unified app: op de host moet Edge Update hem geïnstalleerd hebben, moet zijn `copilotapp.exe` op schijf staan (gevonden via de uninstall-registratie, App Paths of de Edge-achtige map - Microsoft documenteert geen van alle) en moet een Start-menu-snelkoppeling voor alle gebruikers ernaar wijzen (gemaakt als hij ontbreekt). Per gebruiker moet zijn identiteitspakket, als de host er een heeft, geregistreerd en `Ok` zijn - hersteld door die familie opnieuw te registreren in de sessie, zoals bij Teams en Outlook - en voor ons eigen account wordt hij gestart (via AUMID, anders `copilotapp.exe`) en moet hij blijven draaien. Een `copilotapp.exe` van een oudere build wordt na een Edge Update één keer in onze sessie gesloten, zodat de nieuwe build getest wordt |
| [`Get-M365AppsLog.ps1`](scripts/RDS/Get-M365AppsLog.ps1) herkent zo'n watchdog en meldt de oude Copilot-blinde vlekken daarvoor niet meer; de watchdog pint die versie (`c2255d0`) |
| Geverifieerd: syntax; `Test-UserCopilot` met nagebootste cmdlets - geen identiteitspakket en ons account (gestart via `copilotapp.exe`, `WontStart` als hij niet blijft draaien), identiteitspakket ontbreekt bij een klant (`NotRegistered` met zijn eigen familie), aanwezig en `Ok` (niets), geen app op de host (aan de hostcontrole gelaten). **Niet** geverifieerd op een sessiehost: waar `copilotapp.exe` echt staat, of de unified app per gebruiker een identiteitspakket registreert, en welke Start-menu-snelkoppeling hij maakt |

### 2026-10-10 (7)
| Wijziging |
|--------|
| [`Watch-M365Apps.ps1`](scripts/RDS/Watch-M365Apps.ps1) houdt de apps bij en test elke nieuwe build zelf (nieuwe stap 1a, `-UpdateHours`, standaard 6). Tot nu toe controleerde en herstelde hij alleen de build die er stond: een nieuwe Teams-, Outlook- of Copilot-build kwam alleen via de wekelijkse image-update of de app zelf op de host, en vaak startte een klant hem als eerste. Nu krijgt de host elke `-UpdateHours` de nieuwste Teams en Outlook ([`Repair-AppxPackageStore.ps1`](scripts/Device/readme.nl.md#repair-appxpackagestoreps1) `-Latest -Provision`, alleen nieuwer, handtekening gecontroleerd) en wordt Edge Update gevraagd op Copilot te controleren; elke run wordt ons eigen account (`itceadmin`) naar de klaargezette build gebracht als het achterloopt - app in onze sessie gesloten en opnieuw geregistreerd - zodat de starttest de nieuwe build als eerste start. Klanten worden niet aangeraakt; Windows geeft hun de build bij de volgende aanmelding. Een nieuwe build op de host wordt één keer gemeld als `updated` (oud -> nieuw), met `updates` en `versions` in de payload |
| Geverifieerd: syntax; de detectie van versiewijzigingen los (eerste run legt alleen vast, een gewijzigde Teams-build geeft één regel, toestand als JSON opgeslagen). **Niet** geverifieerd: een run op een sessiehost (de nieuwste build klaarzetten, de herregistratie in de sessie van `itceadmin`, de Edge Update-controle); de n8n-flow heeft nog geen kaart voor `updated`; de download in de [RDS-readme](scripts/RDS/readme.nl.md#watch-m365appsps1) staat op `82807f8` (SHA-256 gecontroleerd tegen GitHub); geïnstalleerde hosts houden de oude versie tot `-Install` opnieuw draait |

### 2026-10-10 (6)
| Wijziging |
|--------|
| [`Watch-M365Apps.ps1`](scripts/RDS/Watch-M365Apps.ps1) herstelt een probleem van één klant alleen in de sessie van die klant, en de host alleen als het meer is dan één gebruiker: de host zelf, ons eigen account (`itceadmin`, de test voor de hele host), of dezelfde app bij twee of meer klanten. Sinds de controles per gebruiker stuurde elke bevinding van een klant ook de hele host naar `Repair-AppxPackageStore.ps1 -Provision`, voor iets wat misschien één profiel betrof. Een herstel bij een klant dat niet lukt wordt gemeld als *NIET HERSTELD*; level 2 beslist over de host. [`Watch-M365Apps-ITGlue.md`](scripts/RDS/Watch-M365Apps-ITGlue.md) en de [HTML](scripts/RDS/Watch-M365Apps-ITGlue.html) zeggen hetzelfde. De download in de [RDS-readme](scripts/RDS/readme.nl.md#watch-m365appsps1) gaat naar deze versie |
| Gecontroleerd op testkopieën met de hulpscripts vervangen door een stub: één klant met een kapotte Outlook - geen hostherstel; alleen `itceadmin` - `Repair-AppxPackageStore -Name outlook`; twee klanten met Outlook - hetzelfde. **Niet** gecontroleerd: op een sessiehost |

### 2026-10-10 (5)
| Wijziging |
|--------|
| [`Watch-M365Apps.ps1`](scripts/RDS/Watch-M365Apps.ps1) herstelt de host als een app bij ons eigen account faalt. Voorheen werd bij *niet geregistreerd* of *start niet* van `itceadmin` alleen de app in de sessie van `itceadmin` opnieuw geregistreerd of gereset, terwijl dat account er juist is om voor iedereen op de host te staan - de host bleef zoals hij was tot een klant ertegenaan liep. Nu stuurt elke bevinding, ook die van `itceadmin`, de host naar `Repair-AppxPackageStore.ps1 -Provision` voor die app (binnen de afkoelperiode). Het hostherstel start in niemands sessie iets; klanten krijgen nog steeds alleen een app geopend na hun eigen recente poging. De download in de [RDS-readme](scripts/RDS/readme.nl.md#watch-m365appsps1) gaat naar deze versie |
| Gecontroleerd op een testkopie met de hulpscripts vervangen door een stub: een falende Outlook bij alleen `itceadmin` draait nu `Repair-AppxPackageStore -Name outlook -Provision`, en er draait niets in een sessie. **Niet** gecontroleerd: een echt hostherstel op een sessiehost |

### 2026-10-10 (4)
| Wijziging |
|--------|
| [`Watch-M365Apps.ps1`](scripts/RDS/Watch-M365Apps.ps1) opent een app na een herstel alleen voor een gebruiker die het **zelf en kort geleden** probeerde: zijn laatste geweigerde opening is hooguit 30 minuten oud, en niet binnen 2 minuten na het aanmelden. Voorheen telde elke geweigerde opening sinds de vorige run - ook een van de autostart van Teams of de nieuwe Outlook bij het aanmelden, die Windows op dezelfde manier logt, en een van een gebruiker die het allang had opgegeven - zodat er bij een klant een app op het scherm kon verschijnen waar hij niet om had gevraagd. Anders zegt de actie waarom hij niet geopend is. Verder wordt er bij een klant nooit iets gestart. De download in de [RDS-readme](scripts/RDS/readme.nl.md#watch-m365appsps1) gaat naar deze versie |
| Gecontroleerd: syntaxis; de nieuwe controle los voor een recente poging (geopend), een poging van 50 minuten oud, een 30 seconden na het aanmelden (beide niet geopend, met de reden) en een 2,5 minuut na het aanmelden (geopend). **Niet** gecontroleerd: of de autostart echt TWinUI `5961` schrijft, en een run op een sessiehost |

### 2026-10-10 (3)
| Wijziging |
|--------|
| De n8n-flow *ITCE – M365 App Watchdog → Teams* heeft een kaart voor de nieuwe melding `repairing`: 🔧 **WORDT HERSTELD**, met de gevonden gebruikers en apps en een regel *Bewijs* met het pad van de bewijs-zip (op elke kaart die er een meekrijgt). Tot nu toe viel die terug op een *PROBLEEM*-kaart. [`Watch-M365Apps-ITGlue.md`](scripts/RDS/Watch-M365Apps-ITGlue.md) legt de kaart uit en wat level 2 ermee doet, dat een app die een gebruiker niet kon openen na het herstel vanzelf opengaat, waar het bewijs staat en hoe je het met `Get-M365AppsLog.ps1` verzamelt, de unified Copilot-app als iets wat de watchdog niet per gebruiker test, en dat `-Install` de oude `config.json` niet overneemt. [HTML](scripts/RDS/Watch-M365Apps-ITGlue.html) opnieuw gemaakt |
| Gecontroleerd: de flow is opgeslagen en gepubliceerd; de kaartcode lokaal gedraaid op een voorbeeld `repairing` en `repaired` gaf de verwachte titel, het label, de gebruikers en de regel *Bewijs*; de HTML is actueel (`-Check`) en de linkcontrole van de repo slaagt. **Niet** gecontroleerd: een echte kaart in het CIPP Teams-kanaal (er is daar geen testkaart verstuurd), plakken in IT Glue |

### 2026-10-10 (2)
| Wijziging |
|--------|
| **[`Watch-M365Apps.ps1`](scripts/RDS/Watch-M365Apps.ps1) kondigt aan voordat hij herstelt, bewaart het bewijs, en opent de app voor de gebruiker die het probeerde.** Tot nu toe hoorde n8n pas na het herstel van een probleem, bewaarde niets de toestand van de host, en moest een gebruiker bij wie Windows het openen weigerde het opnieuw proberen. Als er iets nieuws mis is - bij elke aangemelde gebruiker, niet alleen `itceadmin` - draait hij nu [`Get-M365AppsLog.ps1`](scripts/RDS/Get-M365AppsLog.ps1) voor die gebruikers en apps (een zip in `C:\IT\AppWatchdog\Diag`, 14 dagen bewaard, pad in `diagnostics`), POST dan `repairing` met elke bevinding en gebruiker, herstelt daarna en meldt `repaired` / `repair-failed` zoals voorheen. Hetzelfde probleem wordt binnen `-RenotifyHours` niet opnieuw aangekondigd of verzameld. Na het opnieuw registreren van een app die een gebruiker niet kon openen (TWinUI `5961`) opent hij hem in diens sessie; start hij niet of blijft hij niet open, dan blijft het probleem open. `-NoUserLaunch` en `-NoDiagnostics` zetten die twee uit. `copilotapp.exe`, de unified Copilot-app, telt nu mee voor crashes en voor "draait". `-Install` kopieert ook de verzamelaar, uit de repo of van GitHub op `6a94769` met zijn SHA-256 |
| De download in de [RDS-readme](scripts/RDS/readme.nl.md#watch-m365appsps1) gaat naar `7c9d2f3` en de SHA-256 van dat bestand (gecontroleerd tegen wat GitHub serveert), zodat een host die vanaf GitHub wordt geïnstalleerd deze versie krijgt |
| Gecontroleerd op deze Windows 11-machine, niet verhoogd, op een testkopie (admincontrole en mapafscherming uit, een nep geweigerde Copilot-opening, het herstel vervangen door een stub, een lokale listener als webhook): eerst bewijs verzameld (zip bewaard, map verwijderd), dan `repairing` met de gebruiker en het zip-pad, dan `repaired` met `Fixed` en hetzelfde pad; de pin van de verzamelaar klopt met wat GitHub serveert. **Niet** gecontroleerd: een run als System op een sessiehost, een app openen in de sessie van een echte klant, en de n8n-kaart - de flow kent `repairing` nog niet en toont hem als *PROBLEEM*-kaart |

### 2026-10-10
| Wijziging |
|--------|
| **Nieuw [`scripts/RDS/Get-M365AppsLog.ps1`](scripts/RDS/Get-M365AppsLog.ps1): na een klacht verzamelen wat er met de nieuwe Teams, de nieuwe Outlook en Copilot op een sessiehost gebeurde, en waarom de watchdog het wel of niet herstelde.** Copilot werkte op een server niet bij gebruikers terwijl we dachten dat de watchdog elke gebruiker controleerde, meldde en herstelde; achteraf was niet te zien wat hij gezien had. Alleen lezend, in één map en zip: de instellingen van de watchdog (webhook en token gemaskeerd), taak, status en logs; klaargezette builds, de unified Copilot-app en WebView2; de pakketstatus van elke gebruiker (`Get-AppxPackage -AllUsers`); per aangemelde gebruiker en app wat er geregistreerd is en draait, met het oordeel waar de watchdog op zou uitkomen en **BLIND SPOT** waar hij het ongetest goed zou vinden; de AppX-, AppReadiness-, AppModel-Runtime-, TWinUI- en crash-events met gebruiker, code en of de watchdog ze leest; `PackageStatus`, `Deprovisioned`, register en logs van FSLogix en Edge Update; met `-IncludeAppLogs` de logs van Teams en Outlook per gebruiker. Elk deel draait op zichzelf, `Get-AppxPackage` in een job met een time-out van 120 s, ontbrekende eventkanalen worden overgeslagen, open logs worden gedeeld gelezen. De kanalen en bestanden volgen Microsofts MSRD-Collect en de FSLogix-documentatie over AppX. Menu-item `Q` |
| Blinde vlekken van de watchdog die het laat zien, en die het Copilot-geval waarschijnlijk verklaren: met de unified Copilot-app (Edge Update) op de host accepteert de watchdog Copilot voor elke gebruiker zonder het te testen; die app draait als `copilotapp.exe`, dat de crashcontrole van de watchdog niet kent; consumenten-Copilot telt als Copilot; en de app van een klant die geregistreerd is maar niet werkt wordt alleen gezien als Windows het openen weigerde (TWinUI `5961`) |
| Gecontroleerd op deze Windows 11-machine, niet verhoogd: syntaxis; een volledige run en een run gefilterd op één gebruiker en Copilot; het oordeel per gebruiker en de events (Teams `401`/`404`/`419` met `0x80073D02` als onschuldig gemarkeerd, een Outlook-crash als gelezen gemarkeerd); een ontbrekend FSLogix-kanaal en registersleutel overgeslagen in plaats van dat het deel stopte; een deel dat verhoging nodig heeft aan het eind genoemd terwijl de rest verzameld werd; app-logs gekopieerd en de zip geschreven. **Niet** gecontroleerd: een verhoogde run op een sessiehost met de watchdog geïnstalleerd, FSLogix aanwezig en de unified Copilot-app |

### 2026-10-09 (10)
| Wijziging |
|-----------|
| [`Watch-M365Apps-ITGlue.md`](scripts/RDS/Watch-M365Apps-ITGlue.md) liet level 1 de kaarten van de watchdog in het CIPP Teams-kanaal lezen, maar alleen level 2 en 3 hebben toegang tot dat kanaal. Level 1 vraagt nu uit, geeft eerste hulp zonder de kaarten (app helemaal afsluiten en opnieuw openen, een kwartier wachten na aanmelden, afmelden en opnieuw aanmelden) en zet door met wat er geprobeerd is; level 2 krijgt een eerste stap om de kaart van de gebruiker te zoeken en ernaar te handelen, daarna de opdrachten op de host zoals voorheen. De kaartentabel zegt wat level 2 doet, en de zinnen voor de gebruiker zijn per niveau gesplitst. Koppen waarnaar gelinkt wordt gebruiken een dubbele punt in plaats van een streep, zodat de ankers voor GitHub en de HTML-converter gelijk zijn. [HTML](scripts/RDS/Watch-M365Apps-ITGlue.html) opnieuw gemaakt |
| Geverifieerd: elke interne link in de HTML wijst naar een bestaand id, en de linkcontrole van de repo slaagt voor de markdown. **Niet** geverifieerd: het plakken in IT Glue |

### 2026-10-09 (9)
| Wijziging |
|-----------|
| Nieuw [`scripts/RDS/Watch-M365Apps-ITGlue.md`](scripts/RDS/Watch-M365Apps-ITGlue.md) - de servicedeskprocedure voor de watchdog, in het Nederlands, om in IT Glue te plakken, met een opgemaakte [HTML-versie](scripts/RDS/Watch-M365Apps-ITGlue.html) uit `Convert-MarkdownToHtml.ps1`. Ze legt uit welke scripts meedoen (de watchdog, Repair-AppxPackageStore, Update-SessionHostImage, Update-TeamsClient, de n8n-flow) en hoe ze samenhangen; wat elke Teams-kaart betekent en wat je ermee doet; voor level 1 wat je een gebruiker die belt vraagt, waar je kijkt, wat je per klacht doet, wat je zegt en wanneer je escaleert; voor level 2 de opdrachten op de host (de watchdog nu draaien, het log volgen, kijken zonder herstellen, laatste herstel, de host onderzoeken) en wat je niet doet (geen reset bij een gebruiker); wat de watchdog niet ziet; de veelvoorkomende foutcodes; en voor level 3 installeren, instellingen, de n8n-flow en het wekelijkse onderhoud. Ze volgt de vorm van de bestaande Teams-procedure. De webhook-URL en het token staan er niet in - de repo is openbaar |
| Geverifieerd: de HTML is gemaakt door de converter van de repo en is geldige XML; de interne link naar *Als een gebruiker belt* klopt; geen webhook-URL of token in beide bestanden; linkcontrole van de repo. **Niet** geverifieerd: het plakken in IT Glue, en de procedure tegen een echt gesprek |

### 2026-10-09 (8)
| Wijziging |
|-----------|
| **[`Watch-M365Apps.ps1`](scripts/RDS/Watch-M365Apps.ps1) vindt en herstelt nu waar klanten tegenaan lopen, en zegt bij wie.** Hij testte alleen ons eigen account, dus een klant die op Teams klikte en niets kreeg bleef onopgemerkt. Elke run controleert nu elke andere aangemelde gebruiker zodra die 10 minuten is aangemeld (registratie, bestanden, status - er wordt niets voor hen gestart), en leest sinds de vorige run elke keer dat Windows het openen weigerde (TWinUI `5961`) en elke mislukte registratie van de pakketten van de apps (AppXDeploymentServer `401`/`404`, op veld in plaats van de vertaalde tekst, met "sluit eerst de app" en "al geïnstalleerd" weggelaten, de twee events van één fout één keer geteld), elk met de gebruiker uit het event. Hij herstelt de host via `Repair-AppxPackageStore.ps1 -Provision` en registreert daarna het pakket opnieuw op familienaam in de sessie van die gebruiker, via een eenmalige taak met `conhost --headless` zodat er geen venster verschijnt - alleen als de app niet bij hem draait, één keer per afkoelperiode per gebruiker en app, nooit een reset. `-NoUserRepair` blijft uit de sessies van klanten. Elke bevinding draagt de gebruiker (`Account`, `Customer`) en of het bij hem hersteld is (`Fixed`); de n8n-kaart toont de gebruikers, *hersteld bij deze gebruiker* per regel en een sectie *Wel hersteld* na een gedeeltelijk herstel |
| `Get-AppxPackage -User` krijgt nu `DOMEIN\gebruiker` in plaats van een SID: met een Entra ID-SID (`S-1-12-1-...`) antwoordt het *No valid SID could be determined*, ook in Windows PowerShell 5.1 - dus de bestaande controle van itceadmin kon op een Entra-joined host niet werken. De download in de [RDS-readme](scripts/RDS/readme.nl.md#watch-m365appsps1) gaat naar `abfad94` |
| Geverifieerd op deze Windows 11-machine, zonder verhoging: de sessielijst (een Entra-gebruiker, met aanmeldtijd); tegen de echte logboeken vond de lezer niets met het meegeleverde filter, vijf mislukte Teams-registraties (`0x80073D02`, 401 en 404 één keer geteld) als die code niet gefilterd werd, en TWinUI `5961`-weigeringen met gebruiker en code voor een Windows-onderdeel als stand-in voor een app; HRESULTs met en zonder teken; de registratiecontrole van een "klant" (stil voor Teams, Outlook en Copilot, een bevinding met naam en SID voor een ontbrekend pakket); `Get-AppxPackage -User` op SID mislukt en op naam werkt; `conhost --headless` wacht op zijn opdracht maar geeft `0` terug voor `exit 7`; in n8n bouwde een payload met gedeeltelijk herstel de verwachte kaart. **Niet** geverifieerd: een run als System op een sessiehost, een herregistratie in een echte klantsessie, en of er iets op hun scherm flitst |

### 2026-10-09 (7)
| Wijziging |
|-----------|
| [`Watch-M365Apps.ps1`](scripts/RDS/Watch-M365Apps.ps1) `-TestNotification` stopte op de eerste sessiehost waar het werd gedraaid met *The variable '$script:logFile' cannot be retrieved because it has not been set*: de melding bevat het logpad, en die variabele werd pas gezet zodra een run zijn log opende - nadat `-TestNotification` al zijn eigen weg was gegaan. Onder StrictMode is een niet-gezette variabele een fout, geen `$null`. Hij wordt nu bovenaan gezet bij de andere constanten. Geplande runs hadden er geen last van. De download in de [RDS-readme](scripts/RDS/readme.nl.md#watch-m365appsps1) gaat naar `960576b` en de SHA-256 van dat bestand |
| Geverifieerd: syntaxcontrole; `Send-Notification` uit het script gehaald en onder StrictMode tegen een onbereikbaar adres gedraaid gaf zonder de regel de gemelde fout en ging er met de regel door naar drie verbindingspogingen en gaf `$false` terug; de raw-URL op `960576b` levert het bestand met de gedocumenteerde SHA-256. **Niet** geverifieerd: een testbericht van de sessiehost naar n8n |

### 2026-10-09 (6)
| Wijziging |
|-----------|
| [`Watch-M365Apps.ps1`](scripts/RDS/Watch-M365Apps.ps1) bewaakt standaard alleen `itceadmin` in plaats van `itceadmin` en `itce.user`: één account om op elke host aangemeld te houden, en één sessie minder waarin de starttest een venster kan openen. `-Account itceadmin,itce.user` test nog steeds beide. De download in de [RDS-readme](scripts/RDS/readme.nl.md#watch-m365appsps1) is vastgepind op `1182c3a` met de SHA-256 van dat bestand, en de vraag in het menu toont de nieuwe standaard |
| Geverifieerd: syntaxcontrole van het script en `menu.ps1`; de raw-URL op `1182c3a` levert het bestand met `$Account = @('itceadmin')` en de gedocumenteerde SHA-256. **Niet** geverifieerd op een sessiehost |

### 2026-10-09 (5)
| Wijziging |
|-----------|
| **[`Install-Printer.ps1`](scripts/Device/Printer/Install-Printer.ps1) kan een wachtrij beperken tot beveiligingsgroepen.** Nieuw printerveld `permissions`: een lijst van `{ "principal", "access" }` met access `print`, `manageDocuments` of `manage`, en de principal als `DOMEIN\Groep`, een lokale naam of een SID (de enige manier om een Entra ID-groep op te geven). Wie in de lijst staat krijgt die toegang en elke andere gebruiker of groep verliest de zijne - maar Administrators, SYSTEM, CREATOR OWNER, app-pakketten en service-identiteiten houden altijd hun toegang: een standaard printer-ACL geeft ook ALL APPLICATION PACKAGES en een print-capability-SID toegang, en de ACL in zijn geheel vervangen zou afdrukken vanuit de nieuwe Outlook en andere app-pakketten stilletjes breken. Huidig en gewenst worden vergeleken op wat de toegangsmaskers betekenen in plaats van op SDDL-tekst, zodat Windows die een vermelding anders opslaat niet bij elke run als wijziging telt. Het faalt veilig: een groep die niet gevonden wordt houdt die wachtrij tegen (`-CheckOnly` meldt dat vooraf), en een nieuwe wachtrij waarvan de rechten niet ingesteld kunnen worden wordt weer verwijderd in plaats van open te blijven staan voor iedereen. Een wachtrij die alleen in rechten, lade of afdrukstandaarden verschilt krijgt geen overbodige `Set-Printer` meer. Gedocumenteerd in de [Printer-readme](scripts/Device/Printer/readme.nl.md#install-printerps1); de lade per wachtrij kwam eerder dezelfde dag (`inputBin`) |
| Geverifieerd onder Windows PowerShell 5.1 en PowerShell 7: naamresolutie (`Everyone`, `BUILTIN\Users`, een Entra-gebruiker, een SID, een onbekende groep met en zonder opnieuw proberen); het ACL-plan tegen de echte `AnyDesk Printer` van deze machine (Everyone en de installerende gebruiker verwijderd, Users toegevoegd, vermeldingen voor app-pakketten, capability, services, Administrators en CREATOR OWNER behouden); een tweede plan op de geplande ACL meldt geen wijziging, ook nadat generieke rechten herschreven zijn zoals Windows ze kan opslaan; de validatie van foute vermeldingen; `-CheckOnly` en `-WhatIf` van begin tot eind, inclusief een wachtrij waarvan de groep niet gevonden wordt. Onderweg gevonden en opgelost: `-band` op de byte-grote `AceFlags` gooit in Windows PowerShell 5.1 "Specified cast is not valid". Bij die runs was de controle op verhoogde rechten omzeild, omdat deze sessie niet verhoogd was. **Niet** geverifieerd: het daadwerkelijk instellen van de rechten met `Set-Printer -PermissionSDDL`, en wat een gebruiker zonder toegang ziet |

### 2026-10-09 (5)
| Wijziging |
|--------|
| [`Watch-M365Apps.ps1`](scripts/RDS/Watch-M365Apps.ps1) is rechtstreeks vanaf GitHub te installeren: de [RDS-readme](scripts/RDS/readme.nl.md#watch-m365appsps1) heeft nu een download voor één host en voor meerdere via PowerShell remoting, vastgepind op een commit en de SHA-256 van het bestand, omdat wat hij installeert als System draait. `-Install` neemt het hulpscript zelf mee (vastgepinde commit, hash gecontroleerd). Gedraaid vanuit zo'n download zocht het script `Repair-AppxPackageStore.ps1` naast zichzelf en in `..\Device` - dan `C:\IT\Device` - mappen waar elke gebruiker mogelijk in kan schrijven, en `-Install` had wat het daar vond gekopieerd naar de map waaruit System draait. Het neemt het hulpscript nu alleen uit zijn eigen afgeschermde map (geïnstalleerde kopie), uit `..\Device` in een checkout van de repo (herkend aan `menu.ps1`), en anders van GitHub; en elke run, niet alleen `-Install`, schermt `C:\IT\AppWatchdog` eerst af. De webhook-URL en het token zijn placeholders in de readme: de repo is openbaar |
| Geverifieerd: syntaxcontrole; de raw-URL op `6c088f4` levert het bestand met deze fix en de gedocumenteerde SHA-256; het zoeken naar het hulpscript in Windows PowerShell 5.1 in drie gevallen met neergezette bestanden naast het script en in `..\Device` - vanuit de repo gebruikte het `scripts\Device`, vanuit een losse download negeerde het beide neergezette bestanden en haalde het het hulpscript van GitHub met geverifieerde hash, als geïnstalleerde kopie gebruikte het alleen zijn eigen map. **Niet** geverifieerd: de download en `-Install` op een sessiehost, en de remoting-lus |

### 2026-10-09 (4)
| Wijziging |
|--------|
| **[`Watch-M365Apps.ps1`](scripts/RDS/Watch-M365Apps.ps1) meldt ook wanneer Teams, de nieuwe Outlook of Copilot crasht of vastloopt.** De watchdog zag alleen een app die niet kon starten; een app die startte en daarna crashte - bij een klant, of in ons account tussen twee runs - bleef onopgemerkt. Elke run leest nu Application Error `1000` en Application Hang `1002` uit het Application-logboek sinds de vorige run (eerste run: het laatste uur, nooit meer dan een dag terug), houdt de events van de drie apps over - op procesnaam, of op de pakketnaam in het event, zodat ook een Copilot-programma dat niet in de lijst staat telt - en groepeert ze per app, module en foutcode. Ze gaan mee met elke melding van de run, of vormen een eigen melding (`crashed`); `-CrashThreshold` (standaard `1`, `0` = uit) bepaalt hoeveel per app voordat er een wordt verstuurd. Crashes worden gemeld, niet hersteld: de app van een klant wordt nooit voor hem herstart, en de app in ons eigen account wordt door de bestaande starttest opnieuw gestart. De n8n-flow *ITCE – M365 App Watchdog → Teams* toont ze in een sectie *Crashes en hangs* en als oranje `CRASH`-kaart |
| Geverifieerd: syntaxcontrole; tegen het Application-logboek van deze machine vond de lezer de echte hang van de nieuwe Outlook van 1 oktober (`olk.exe` 1.2026.915.300, hangtype `Quiesce`), ook met de procesnaam uit de lijst gehaald (match op pakketnaam), gaf niets voor het laatste uur, en groepeerde drie PowerToys-crashes tot één rij met module `Microsoft.UI.Xaml.dll` en code `0xc000027b` toen PowerToys voor de test in de lijst stond; in n8n bouwde een testrun met een `crashed`-payload (Teams-post vastgezet) de verwachte kaart. **Niet** geverifieerd: een crash van Teams of Copilot zelf, en een run als System op een sessiehost |

### 2026-10-09 (3)
| Wijziging |
|--------|
| **Nieuw [`Watch-M365Apps.ps1`](scripts/RDS/Watch-M365Apps.ps1): een watchdog die de nieuwe Teams, de nieuwe Outlook en Copilot test met onze eigen accounts (`itceadmin`, `itce.user`) op een sessiehost, ze herstelt voordat een klant het merkt, en meldt aan n8n.** Tot nu toe werd een kapotte app ontdekt als een klant belde; Update-SessionHostImage en Repair-AppxPackageStore herstellen hem, maar alleen als iemand ze draait. Geïnstalleerd met `-Install` als de taak *M365 App Watchdog* (System, elke 30 minuten) controleert hij of de host de drie apps klaarzet, en voor elk bewaakt account dat op de host is aangemeld of het pakket geregistreerd en intact is en in die sessie start (een eenmalige taak met de SID van de gebruiker en een interactief token, dus zonder wachtwoord). Hostproblemen gaan naar `Repair-AppxPackageStore.ps1 -Provision` - hooguit één keer per 4 uur, zonder `-RemoveOld` / `-Latest`, zodat niets wat een klant open heeft wordt verwijderd - en ons eigen account wordt opnieuw geregistreerd of gereset. Hij leest alles opnieuw uit en POST `repaired`, `repair-failed`, `recovered` of `error` als JSON naar een n8n-webhook (header `X-Watchdog-Token`), alleen bij een verandering en opnieuw na 12 uur voor een probleem dat blijft. Zijn map is beperkt tot System en Administrators en bevat de webhook-URL en het token; het hulpscript komt uit `..\Device` of van GitHub op dezelfde pin en hash als Update-SessionHostImage. Menu-item `Y` |
| Geverifieerd: syntaxcontrole in PowerShell 7 en de parser van Windows PowerShell 5.1; de SHA-256 van het vastgepinde hulpscript tegen commit `048cf96`; zonder verhoging op een Windows 11-machine de sessie van een Entra-account (`AzureAD\...`) gevonden via de eigenaar van explorer.exe, en het startitem en proces van Teams, de nieuwe Outlook en Microsoft 365 Copilot uit hun manifests - waaruit bleek dat Teams `MSTeamsRemoteModuleContainer` als eerste noemt, dus wordt het eerste item gebruikt dat in Start verschijnt. **Niet** geverifieerd: een run als System of verhoogd, `-Install`, een app starten of opnieuw registreren via een taak in de sessie van een andere gebruiker, de herstellingen, en een POST naar een echte n8n-webhook - er was geen sessiehost of webhook bij de hand |

### 2026-10-09 (2)
| Wijziging |
|--------|
| [`Install-Printer.ps1`](scripts/Device/Printer/Install-Printer.ps1) stelt per wachtrij een **standaardlade** in: het nieuwe printerveld `inputBin`. Lades zijn geen parameter van Set-PrintConfiguration; ze staan in het Print Schema als opties van `psk:JobInputBin` / `DocumentInputBin` / `PageInputBin`, met namen van de fabrikant zoals `ns0000:Tray2`. Het script leest de PrintCapabilities van de driver, vergelijkt de naam uit de JSON met de weergavenaam of de Print Schema-naam (spaties en hoofdletters tellen niet, dus `Tray 2`, `tray2` en `ns0000:Tray2` zijn één lade), en schrijft die in het standaard printticket van de wachtrij voor elke ladefunctie die hem aanbiedt - in een job met time-out, net als de andere afdrukstandaarden. Een naam die de driver niet kent geeft een waarschuwing met wat hij wel aanbiedt, geen wijziging bij elke run |
| Eén apparaat met meerdere wachtrijen - `Office` op lade 1, `Office - letterhead` op lade 2 - staat beschreven in de [printer-readme](scripts/Device/Printer/readme.nl.md#install-printerps1) en in `printers.example.json`: hetzelfde adres, gedeelde poort `IP_<address>`, eigen lade en standaarden |
| Geverifieerd: syntaxcontrole; linkcontrole; in Windows PowerShell 5.1 het uitlezen van de lades bij de drivers op deze machine (AnyDesk: `Automatically Select`, `Upper Paper Tray`; Fax: één lade; PDF en OneNote: geen, zo gemeld), het matchen van namen inclusief een mislukte, en het herschrijven van het ticket met een nagebootste Set-PrintConfiguration (namespace van de fabrikant gedeclareerd, sub-eigenschappen van de oude optie weg, PageInputBin toegevoegd); de voorbeeld-JSON doorstaat de eigen controle van het script en een foute geeft beide fouten. **Niet** geverifieerd: een lade instellen bij een echte printerdriver (vereist verhoging en een apparaat met meerdere lades) |

### 2026-10-09
| Wijziging |
|--------|
| [`Install-Printer.ps1`](scripts/Device/Printer/Install-Printer.ps1) start bij de deployment zoals beschreven. De opdrachtregel die de readme en de help gaven voor de Custom Script Extension en een opstarttaak, `powershell.exe -File Install-Printer.ps1 ... -Confirm:$false`, stopte voordat het script begon: `-File` geeft elk argument als tekst door, dus `-Confirm:$false` kwam aan als de string `'$false'` (*Cannot convert 'System.String' to the type SwitchParameter*) en er werd geen printer geïnstalleerd. Die runs hebben geen console en krijgen nooit een vraag, dus de switch is uit de voorbeelden gehaald. De eigen herstart van het script - naar 64-bits als Intune of een RMM het 32-bits start, en voor verhoging - gaf `-Switch:$false` op dezelfde manier door; die geeft zijn parameters nu door via `-Command` (verhoging: `-EncodedCommand`, omdat Start-Process de aanhalingstekens verliest) |
| Nieuw in de [printer-readme](scripts/Device/Printer/readme.nl.md#install-printerps1): installeren bij de deployment in plaats van in de image - een Bicep-voorbeeld met Custom Script Extension en een `az vm run-command`-voorbeeld, `fileUris` vastpinnen op een commit, één Custom Script Extension per VM (anders een managed Run Command), het GitHub-token in `protectedSettings`, en exitcode `1` die de extensie laat falen |
| Geverifieerd: syntaxcontrole; linkcontrole; vanuit 32-bits Windows PowerShell 5.1 kwam de herstart in 64-bits aan met een UNC-pad met `$`, twee printernamen, `-Quiet`, `-WaitSeconds` en `-Confirm:$false` intact en de exitcode teruggegeven; de oude regel `-File ... -Confirm:$false` gaf dezelfde fout. **Niet** geverifieerd: de herstart voor verhoging (die opent een UAC-vraag), en een echte deployment met Custom Script Extension of Run Command |

### 2026-10-08 (21)
| Wijziging |
|--------|
| [`Update-SessionHostImage.ps1`](scripts/RDS/Update-SessionHostImage.ps1) haalt zijn hulpscripts van `main` op `048cf96` (2026-10-08) in plaats van `746541e`. Daartussen veranderde Update-TeamsClient.ps1 in één commit (`8f74ebc`): het installeert nu precies de Teams-build die de Teams-configuratieservice actueel noemt, via de `buildLink` met controle van grootte en Microsoft-handtekening, in plaats van wat de gefaseerde uitrol van teamsbootstrapper uitdeelt - die twee verschilden weken van elkaar, waardoor een host 'verouderd' bleef. Die diff is gelezen voor het vastpinnen. Repair-AppxPackageStore.ps1 is niet veranderd; de hash blijft |
| Geverifieerd: beide SHA-256-waarden berekend met `git show` op `048cf96` en vergeleken met wat raw.githubusercontent.com voor die commit levert; syntaxcontrole. **Niet** geverifieerd: een run op een sessiehost |

### 2026-10-08 (20)
| Wijziging |
|--------|
| **De 23 scripts die niet parsten in Windows PowerShell 5.1 doen dat nu wel, en de 5.1-job in CI blokkeert weer.** 22 waren UTF-8 zonder BOM met een teken als `—` of `é`: 5.1 leest zo'n bestand als ANSI, een byte van dat teken wordt een losse quote, en het script stopt met fouten als "string is missing the terminator" - precies op de machines die 5.1 draaien: Intune, GPO, geplande taken. Elk kreeg een UTF-8-BOM en verder niets; de inhoud is byte voor byte gelijk. Daaronder [`load.ps1`](load.ps1), [`Remove-OemBloatware.ps1`](scripts/Device/Remove-OemBloatware.ps1), beide audioscripts, [`New-CloudDriveMapping.ps1`](scripts/Device/DriveMapping/New-CloudDriveMapping.ps1), de CoworkPrerequisites-Intunescripts, de SMTP-scripts en [`Invoke-TeamsArchive.ps1`](scripts/Teams/Invoke-TeamsArchive.ps1). [`create_scheduled_task.ps1`](scripts/Reporting/Licensing/create_scheduled_task.ps1) zegt `#Requires -Version 5.1` maar gebruikte `?.Source`, PowerShell 7-syntax; dat is nu `Select-Object -ExpandProperty Source` |
| [`ci.yml`](.github/workflows/ci.yml): de Windows PowerShell 5.1-job is niet langer `continue-on-error`, dus een nieuw script dat als UTF-8 zonder BOM is opgeslagen met een niet-ASCII-teken laat de run falen |
| Geverifieerd: elk `.ps1`/`.psm1` zonder `#Requires -Version 7` parset met `powershell.exe` 5.1 op deze machine (0 fouten, het waren er 23), en [`Test-PowerShellSyntax.ps1`](scripts/Startup/Test-PowerShellSyntax.ps1) onder PowerShell 7 is nog steeds schoon. **Niet** geverifieerd: de scripts zelf zijn niet gedraaid - het parsen veranderde, hun logica niet |

### 2026-10-08 (19)
| Wijziging |
|--------|
| [`Update-SessionHostImage.ps1`](scripts/RDS/Update-SessionHostImage.ps1) kon zijn hulpscripts niet draaien: het startte Repair-AppxPackageStore.ps1 en Update-TeamsClient.ps1 met `powershell.exe -File ... -Confirm:$false`, en `-File` geeft elk argument als tekst door, dus `-Confirm:$false` kwam aan als de string `'$false'` en beide stopten meteen met *Cannot convert 'System.String' to the type SwitchParameter* - er werd nooit een app bijgewerkt. De eigen herstart van PowerShell 7 naar Windows PowerShell had dezelfde fout. Beide gaan nu via `-Command` met de parameters uitgeschreven (strings tussen enkele aanhalingstekens, arrays als lijst, switches als `-Naam:$true/$false`) en geven de exitcode door |
| Geverifieerd: syntaxcontrole; de opbouw van de opdracht is gedraaid tegen een testscript in Windows PowerShell 5.1 met een array (inclusief een aanhalingsteken), switches aan en uit en `-Confirm:$false` op een script met `ConfirmImpact = 'High'` - elke waarde kwam goed aan, geen vraag, exitcode doorgegeven. **Niet** geverifieerd: een run op een sessiehost |

### 2026-10-08 (18)
| Wijziging |
|--------|
| **[`TenantOnboarding/`](scripts/TenantOnboarding/readme.nl.md), [`Intune/`](scripts/Intune/readme.nl.md) en [`Azure/`](scripts/Azure/readme.nl.md) op [`Connect-M365.ps1`](scripts/Startup/readme.nl.md#connect-m365ps1), en de laatste AzureAD-code verdwenen.** [`Get-WindowsAutoPilotInfo.ps1`](scripts/Intune/Get-Autopilot/readme.nl.md) (v3.5.1) gebruikte nog de uitgefaseerde modules AzureAD en Microsoft.Graph.Intune, waardoor `-Online`, `-AddToGroup` en `-Assign` niet meer werkten; dat deel praat nu rechtstreeks met Graph (het blijft los en compatibel met Windows PowerShell 5.1 voor de USB-toolkit), standaard delegated met een nieuw `-DeviceCode`, dat [`start.bat`](scripts/Deployment/readme.nl.md) nu gebruikt omdat een browseraanmelding tijdens OOBE mogelijk niet opent. De galerieversie (3.9) gebruikt nog de oude modules. Niets laadt `WindowsAutopilotIntune` nog, dus het verdwijnt uit [`RequiredModules.psd1`](scripts/Startup/RequiredModules.psd1). [`Get-MultiTenantLicenseReport.ps1`](scripts/TenantOnboarding/MultiTenant/readme.nl.md) en `New-CustomerPortalIndex.ps1` hadden een app met toestemming in elke klant nodig, terwijl hun docs zeiden dat GDAP volstond; ze draaien nu ook delegated via GDAP, klant per klant. `Search-AADDSUserActivity` blijft op Az (Log Analytics zit niet in Graph) en krijgt `-TenantId`, `-SubscriptionId` en device code |
| **Bugs.** [`New-BreakGlassAdminAccount.ps1`](scripts/TenantOnboarding/Provisioning/readme.nl.md) gebruikte `New-MgDirectoryRoleTemplate`, dat geen rol kan activeren; Global Admin is nu een roltoewijzing. [`Set-IntuneBaselinePolicyAssignment.ps1`](scripts/TenantOnboarding/Provisioning/readme.nl.md) riep `/assign` aan, dat de hele lijst vervangt, waardoor elk beleid dat het aanraakte zijn andere toewijzingen kwijtraakte; het voegt nu samen, met paging. [`Compare-IntuneConfig.ps1`](scripts/Intune/readme.nl.md) vroeg twee leesscopes, terwijl `Start-IntuneBackup` zelf zonder tenant opnieuw verbindt als er vijf schrijfscopes ontbreken, zodat het onder GDAP je eigen tenant back-upte. [`Update-iOSCompliancePolicy.ps1`](scripts/Intune/iOS-Compliance-Updater/readme.nl.md) declareerde `-WhatIf` dubbel en startte nooit, en las een RSS-pad dat altijd leeg was; het draait nu op de Graph SDK met een certificaat (Setup maakt er een; een secret wordt nog geaccepteerd) en de geplande taak draait `pwsh.exe`. `New-CustomerPortalIndex` toonde elke link als letterlijke HTML. De Intune-deployscripts kunnen een vaste certificaat-app gebruiken in plaats van een tijdelijke; de eerste run daarna uploadt elk pakket eenmalig opnieuw |
| Geverifieerd: syntaxcheck op de drie mappen; `Get-WindowsAutoPilotInfo.ps1` parseert in Windows PowerShell 5.1; linkcheck; de modulecheck; elke gebruikte cmdlet bestaat (Graph 2.41.1, IntuneWin32App 1.5.0, Az); gemockte runs van de portaalindex, het licentierapport (delegated en app-only), de break-glass-rotatie, het samenvoegen en pagineren van baselinetoewijzingen, `Compare-IntuneConfig` met bestaande back-ups, en de iOS-updater tegen de live Apple-feed. Tijdens het testen liet één run de echte `Start-IntuneBackup` een interactieve aanmelding proberen, die mislukte voordat er werd aangemeld. **Niet** geverifieerd: een tenantaanroep - de GDAP-flow per klant en de toestemmingsvragen, het maken van het certificaat in Setup, of de SYSTEM-taak een `LocalMachine`-certificaat vindt, IntuneWin32App met een certificaat, en de online Autopilot-import |

### 2026-10-08 (17)
| Wijziging |
|--------|
| [`Update-SessionHostImage.ps1`](scripts/RDS/Update-SessionHostImage.ps1) draait los: staan Update-TeamsClient.ps1 en Repair-AppxPackageStore.ps1 er niet naast (de repo, of de map waar `-ComputerName` ze neerzet), dan haalt het ze uit deze repo op GitHub op een vastgepinde commit van `main` (`746541e`, 2026-10-05) en weigert het ze als de SHA-256 niet klopt. Eerst sloeg een losse kopie van alleen dit bestand op de image-VM elke app-reparatie over. Vastgepind in plaats van de nieuwste `main`, zodat een gewijzigd script nooit ongezien als System draait; bijwerken betekent een nieuwe commit en twee hashes, na het lezen van de diff |
| **[`Update-SessionHostImage.ps1`](scripts/RDS/Update-SessionHostImage.ps1) houdt de apps op hun nieuwste build in plaats van ze tegen te houden.** Het zette Microsoft Store `AutoDownload = 2` om te voorkomen dat Outlook wegloopt, maar de nieuwe Outlook werkt zichzelf wekelijks bij via het Office CDN, niet via de Store, en Microsoft documenteert geen schakelaar om dat te stoppen ([Manage updates in new Outlook](https://learn.microsoft.com/microsoft-365-apps/outlook/manage/manage-updates-new-outlook-windows)) — de instelling blokkeerde alleen Store-updates van frameworks en Copilot. Ze wordt nu getoond, niet gezet. De zelfupdate van Teams gaat alleen uit waar FSLogix ouder is dan 2210 HF4 en exacte versies terugzet. Elke run zonder `-CheckOnly` werkt Teams, Outlook, Copilot, de vergaderinvoegtoepassing en WebView2 nu bij naar hun nieuwste build, met of zonder bevinding, en WebView2 loopt achter bij elke versie onder Edge Stable in plaats van alleen bij een lagere hoofdversie. De readmes raden een wekelijkse run op elke host aan |
| Geverifieerd: syntaxcontrole; beide hashes zijn berekend met `git show` op die commit en komen overeen met wat raw.githubusercontent.com ervoor levert. **Niet** geverifieerd: een run op een sessiehost die ze echt downloadt |
| Geverifieerd: syntaxcontrole; linkcontrole; het updatekanaal van Outlook komt uit Microsoft Learn (Manage updates in new Outlook for Windows). **Niet** geverifieerd: een run op een sessiehost - het wekelijkse ritme, Teams alleen uit onder 2210 HF4, en dat de nieuwste Outlook-build van gebruikers wordt overgenomen |

### 2026-10-08 (16)
| Wijziging |
|--------|
| **[`functies.ps1`](scripts/Startup/readme.nl.md#functiesps1), [`SharePoint/`](scripts/SharePoint/readme.nl.md), [`Teams/`](scripts/Teams/readme.nl.md) en [`Reporting/`](scripts/Reporting/readme.nl.md) melden aan via [`Connect-M365.ps1`](scripts/Startup/readme.nl.md#connect-m365ps1).** In `functies.ps1` negeerden de herverbindingen per functie de device code-instelling en gaven ze `$cid` ook in Direct-modus mee; `Connect-Tenant` en `Test-GdapConnection` braken zodra een functie de sessie naar een klant had verplaatst (ze vinden het contract nu in de partnertenant via het nieuwe `Connect-PartnerGraph` / `Get-CustomerContract`), en `Add-TenantDomain`, `Get-TenantLicenses`, `Add-TenantAdmin` en `Get-EntraApplication` maakten helemaal geen verbinding en draaiden in de sessie die toevallig open stond. [`Search-SharePointContent.ps1`](scripts/SharePoint/readme.nl.md#search-sharepointcontentps1) kon alleen app-only en is nu standaard delegated (het ziet dan wat jouw account kan bereiken; `-AppOnly` houdt het volledige beeld). `Find-SiteContent`, `Restore-RecycleBinItems` en de provisioningset gebruiken device login als `load.config.ps1` dat zegt en lezen de PnP-ClientId uit `pnp.appid.json`. [`Trace-SharePointFile.ps1`](scripts/SharePoint/readme.nl.md#trace-sharepointfileps1) gaf `-Organization` mee bij een interactieve aanmelding en las onder GDAP de auditlog van de partner. Revoke en het rechtenrapport houden hun certificaat-app voor SharePoint REST (dat delegated Graph- en secret-tokens weigert), met de opstartaanmelding via de helper en een nieuw `-AppOnly`. Menu: de PnP-ClientId-vraag mag leeg blijven |
| **[`Invoke-TeamsArchive.ps1`](scripts/Teams/readme.nl.md#invoke-teamsarchiveps1) v9.0 heeft de MicrosoftTeams-module en een tijdelijke app niet meer nodig.** Teams, leden en kanalen komen uit Graph, en bestanden worden via Graph gedownload in plaats van PnP: de oude padverwerking kende alleen "Shared Documents" en faalde op een Nederlandse "Gedeelde documenten", en submappen werden platgeslagen zodat twee bestanden met dezelfde naam elkaar overschreven. Alleen de terugval naar sitebeheerder (`Set-PnPSite -Owners`) blijft PnP. De herstart in een schone sessie neemt nu ook de aanmeldinstellingen mee, en een tweede run in hetzelfde venster slaat het opruimen van modules niet meer over. [`Get-SharePointStorageReport.ps1`](scripts/Reporting/readme.nl.md#get-sharepointstoragereportps1) liep bestanden af via SharePoint REST met een client-secret-token dat SharePoint weigert; het gebruikt nu Graph en vindt verborgen bibliotheken via `/lists`. De grootte van de prullenbak gebruikt dat token nog en blijft waarschijnlijk leeg - gedocumenteerd als open punt |
| Geverifieerd: syntaxcheck op alle vier; linkcheck; `Test-SharePointAccessScripts.ps1` (het gedeelde blok van Revoke en het rechtenrapport is nog identiek); `Trace-SharePointFile.ps1` parseert in Windows PowerShell 5.1; elke gebruikte cmdlet en parameter van PnP 3.4.1 en Graph 2.41.1 bestaat; gemockte runs van de flow in `functies.ps1` (partner, klant, terug naar partner, Exchange met `-DelegatedOrganization`), van `Connect-Structure` onder strict mode (device, browser, `pnp.appid.json`, app-only) en van het teamfilter, de kanaalpaging, de recursieve doorloop en de 403-detectie van de archiver. Tijdens het testen bereikte één mock de echte `Connect-ExchangeOnline` met een verzonnen tenant en werd geweigerd (HTTP 400); er is niet aangemeld. **Niet** geverifieerd: een live run - de Graph-download, hoe vaak PnP device login vraagt over veel sites, de dekking van delegated zoeken, verborgen bibliotheken via `/lists`, de `Set-PnPSite`-terugval |

### 2026-10-08 (15)
| Wijziging |
|--------|
| **[`Connect-M365.ps1`](scripts/Startup/readme.nl.md#connect-m365ps1): app-opzoeking onder GDAP, geen partnerscopes bij een klant, en delegated aanmelden via je eigen app.** `graph.appid.json` en `pnp.appid.json` gebruiken het onmicrosoft-domein als sleutel, terwijl de tenant onder GDAP de GUID van de klant is, dus `-AppOnly` en het opzoeken van de PnP-ClientId misten; ze proberen nu ook het klantdomein uit `Connect-Tenant` en de tenant in de SharePoint-URL. Een delegated herverbinding hield de scopes van de vorige sessie, ook als die van tenant wisselde, waardoor partnerscopes zoals `Domain.ReadWrite.All` bij de klant werden aangevraagd; scopes gaan nu alleen binnen dezelfde tenant mee. Nieuw `-DelegatedClient`: `-ClientId` wijst dan een eigen public client aan voor een delegated aanmelding in plaats van app-only te betekenen (nodig voor SharePoint-provisioning) |
| Geverifieerd: syntaxcheck; onder `Set-StrictMode`: de GDAP-GUID wordt de domeinsleutel van de klant, een SharePoint-admin-URL de sleutel van zijn tenant, een onbekende tenant niets, en `graph.appid.json` wordt gevonden vanuit een site-URL; met gemockte Graph-cmdlets vraagt een wissel van partner- naar klanttenant alleen de nieuwe scopes, en `-DelegatedClient` geeft de ClientId mee aan een delegated aanmelding. **Niet** geverifieerd: tegen een tenant |

### 2026-10-08 (14)
| Wijziging |
|--------|
| **[`Exchange/`](scripts/Exchange/readme.nl.md) meldt aan via [`Connect-M365.ps1`](scripts/Startup/readme.nl.md#connect-m365ps1), met per script een aanmeldtabel in de readme.** Alle 17 scripts vereisen nu PowerShell 7 (de helper doet dat). De Exchange-scripts zijn standaard delegated en bereiken een GDAP-klant met `-DelegatedOrganization`; ze gaven `-Organization` mee bij een interactieve aanmelding en lazen dus de eigen tenant van de partner. Ze blijven op Exchange omdat Graph geen API heeft voor wat ze doen (doorsturen, mailboxstatistieken, Full Access/SendAs, DKIM, distributiegroepen, maprollen zoals `PublishingEditor`); elke sectie zegt waarom. De scripts die mailboxen en agenda's van andere gebruikers lezen of schrijven (`Get-CalendarMappings`, `Convert-SharedCalendarToResource`, `Move-SharedCalendar`, `Remove-PhishingMessage`, `Restore-MailboxMessages`, `Move-InboxToArchive`) houden app-only als standaard, omdat een delegated beheerderstoken zonder Full Access niet bij een andere mailbox kan; `-AppOnly` leest `graph.appid.json`, en `Remove-PhishingMessage` en `Restore-MailboxMessages` krijgen een nieuw `-Delegated` voor een beheerder met Full Access (geweigerd onder GDAP). `Move-InboxToArchive -Delegated` vroeg `Mail.ReadWrite`, waarmee je niet bij de mailbox van een ander kunt; het vraagt nu `Mail.ReadWrite.Shared` |
| **Reparaties.** [`Migrate-Calendar.ps1`](scripts/Exchange/readme.nl.md#migrate-calendarps1) maakte een blijvende app-registratie en toonde het client secret op het scherm; het leest nu delegated en schrijft met een tijdelijke app waarvan het secret van 2 uur nooit getoond wordt en die daarna verwijderd wordt (of je eigen app met `-ClientId`/`-AppOnly`), en `-TenantId`/`-AdminUPN` zijn optioneel. [`Get-MessageTraceReport.ps1`](scripts/Exchange/readme.nl.md#get-messagetracereportps1) viel terug op de uitgefaseerde `Get-MessageTrace`/`Get-MessageTraceDetail` en gebruikt nu alleen V2, met de paging-cursor in UTC (een tijd zonder aanduiding werd met de lokale afwijking verschoven). [`Test-DkimConfig.ps1`](scripts/Exchange/readme.nl.md#test-dkimconfigps1) schreef naar de alleen-lezen `$IsWindows` en faalde op PowerShell 7. `Restore-MailboxMessages` en `Remove-PhishingMessage` verbraken de app-only Graph-sessie van de aanroeper. [`Set-Calendar-rights.ps1`](scripts/Exchange/readme.nl.md#set-calendar-rightsps1) maakt zelf verbinding, is in het Engels, vindt de agenda op maptype in plaats van drie geraden namen, en past een bestaande entry aan in plaats van erop te falen; `Set-Distributionlist-dynamic-static` maakt zelf verbinding; `Get-DistributionGroupMembers` installeert ImportExcel niet meer op eigen houtje. Menu: `E` biedt onder GDAP geen `-Delegated` meer aan, `F2` laat TenantId en AdminUPN optioneel, `F3` accepteert een UPN |
| Geverifieerd: syntaxcheck; linkcheck; elk parameterblok bindt; elke gebruikte Graph SDK-cmdlet en de gebruikte Exchange-parameters (`-DelegatedOrganization`, `-EnableSearchOnlySession`) bestaan in Microsoft.Graph 2.41.1 en ExchangeOnlineManagement 3.10.1; de nieuwe validatiefouten (`-Delegated` met `-AppOnly`, `-Delegated` onder GDAP, `-ClientId` zonder secret of certificaat) treden offline op. Tijdens het testen meldde één script per ongeluk app-only aan bij de tenant van de eigenaar en deed één leesaanroep (`GET /users`, beantwoord met 403); er is niets geschreven. **Niet** geverifieerd: een Exchange- of delegated aanmelding, GDAP `-DelegatedOrganization`, V2-tracepaging, de nieuwe `Migrate-Calendar`-flow, en of de cmdlets uit de sessie (`Get-MessageTraceV2`, `*-MailboxFolderPermission`) zich gedragen zoals verwacht |

### 2026-10-08 (13)
| Wijziging |
|--------|
| **[`Entra/`](scripts/Entra/readme.nl.md), [`Graph/`](scripts/Graph/readme.nl.md) en [`LegacyUtilities/`](scripts/LegacyUtilities/readme.nl.md) melden aan via [`Connect-M365.ps1`](scripts/Startup/readme.nl.md#connect-m365ps1).** Standaard delegated met device code en de GDAP-klant uit `load.config.ps1`, `-ClientId`/`-CertificateThumbprint`/`-AppOnly` voor app-only, en geen onvoorwaardelijke `Disconnect-MgGraph` meer die de sessie van de aanroeper sloot (`Set-UserManager`, `Set-EntraPasskeyMigrationOptOut`, `Copy-GroupMember`). [`Remove-M365Users.ps1`](scripts/Entra/readme.nl.md#remove-m365usersps1) maakte nooit verbinding als er nog geen sessie was (`Get-MgContext` gooit geen fout). [`Phising-rollout.ps1`](scripts/Entra/readme.nl.md#phising-rolloutps1) meldt nu delegated aan als je het met de hand draait en gebruikt binnen Azure Automation nog steeds automatisch zijn managed identity; nieuw `-UseManagedIdentity` en `-AppOnly`, en zonder switch draait het niet langer stilletjes op de sessie die toevallig open stond (dat is `-UseExistingSession`). [`logic-permissies.ps1`](scripts/Graph/readme.nl.md#logic-permissiesps1) draait standaard geen `Update-Module -Force` meer (`load.ps1` houdt de modules actueel) en `-TenantId` is optioneel |
| **Graph waar Exchange of Teams niet nodig was, en bugs die onderweg opdoken.** [`New-ProjectTeam.ps1`](scripts/LegacyUtilities/Teams/readme.nl.md#new-projectteamps1) opende een Graph-sessie en deed daarna alles via de MicrosoftTeams-module; het maakt nu groep, team en kanalen via Graph en wacht op de provisioning. [`Copy-PlannerPlan.ps1`](scripts/LegacyUtilities/Teams/readme.nl.md#copy-plannerplanps1) kopieerde nooit checklists en pagineerde taken niet; [`Copy-Team.ps1`](scripts/LegacyUtilities/Teams/readme.nl.md#copy-teamps1) wachtte op "een groep met de nieuwe naam", waar een bestaande groep ook aan voldeed, en volgt nu de clone-operatie. [`New-M365User.ps1`](scripts/Entra/readme.nl.md#new-m365userps1) en `Import-M365Users.ps1` stuurden de `mailNickname` niet mee die Graph vereist, en de dry-run-samenvatting van de import zei altijd 0. [`Sync-UserContacts.ps1`](scripts/LegacyUtilities/Exchange/readme.nl.md#sync-usercontactsps1) vroeg delegated `Contacts.ReadWrite`, waarmee je geen contacten van andere gebruikers kunt schrijven: app-only is nu de standaard, `-Delegated` alleen voor je eigen mailbox. [`Remove-DuplicateMailItems.ps1`](scripts/LegacyUtilities/Exchange/readme.nl.md#remove-duplicatemailitemsps1) vraagt `Mail.ReadWrite.Shared` (Full Access nodig) en stopt niet meer bij de eerste map zonder submappen. OData-filters escapen `'` (`Set-UserManager`, `Test-M365GroupMembership`, `Add-M365GroupMember`, `Copy-Team`), en leden worden in één gepagineerde aanroep opgehaald in plaats van één per gebruiker. De vijf Exchange-scripts in LegacyUtilities blijven op Exchange (Full Access/SendAs, gedeelde mailboxen, e-mailcontacten, mapmachtigingen en historical search hebben geen Graph-API) en bereiken nu een GDAP-klant |
| Geverifieerd: syntaxcheck op de drie mappen; linkcheck; alle 37 gebruikte Mg-cmdlets bestaan in Microsoft.Graph 2.41.1; offline runs met gestubde Graph-cmdlets van de paging en de nieuwe kolom in `Test-M365GroupMembership`, de submappenloop in `Remove-DuplicateMailItems`, het escapen van `O'Brien` in `Set-UserManager`, en `Phising-rollout` dat lokaal delegated kiest en managed identity met `AUTOMATION_ASSET_ACCOUNTID` gezet. **Niet** geverifieerd: tegen een tenant - teamprovisioning en het wachten op de clone, het kopiëren van Planner-checklists, delegated `Mail.ReadWrite.Shared`, de `mailNickname`-vereiste en het runbookpad in een echte Azure Automation |

### 2026-10-08 (12)
| Wijziging |
|--------|
| **[`Connect-M365.ps1`](scripts/Startup/readme.nl.md#connect-m365ps1) werkt onder `Set-StrictMode` en kan een nieuwe aanmelding afdwingen.** Het las `$global:authMode`, `cid`, `connectmsoldomain`, `useDeviceCodeAuth` en `upn` rechtstreeks; een script met `Set-StrictMode -Version Latest` dat zonder `load.ps1` draaide (een geplande taak, een runbook, een nieuw venster) stopte met "variable has not been set". De instellingen worden nu via `Get-Variable` gelezen, en `Invoke-M365GraphPaged` leest geen `value` of `@odata.nextLink` meer die er niet is. Nieuw `Connect-M365Graph -Force` meldt opnieuw aan als een sessie goed lijkt maar het token niet meer geldig is |
| Geverifieerd: syntaxcheck; onder `Set-StrictMode -Version Latest` zonder enige instelling geven de tenant-, device code- en Exchange-domeinkeuze leeg terug, en met GDAP de klant; `Invoke-M365GraphPaged` onder strict mode met een gemockt antwoord van twee pagina's, een leeg antwoord en een los object. **Niet** geverifieerd: tegen een tenant |

### 2026-10-08 (11)
| Wijziging |
|--------|
| **[`PatronToolkit/`](scripts/PatronToolkit/readme.nl.md) meldt aan via [`Connect-M365.ps1`](scripts/Startup/readme.nl.md#connect-m365ps1), en de laatste code van de SharePoint Online Management Shell verdwijnt.** Alle 13 scripts: standaard delegated (device code en GDAP-klant uit `load.config.ps1`), nieuw `-ClientId`, `-CertificateThumbprint` en `-AppOnly`, en ze sluiten alleen wat ze zelf openden. [`Test-SharePointSharingConfig.ps1`](scripts/PatronToolkit/SharePoint/readme.nl.md#test-sharepointsharingconfigps1) gebruikte `Connect-SPOService` en negeerde de gedocumenteerde `-TenantId`; de tenantinstellingen voor delen komen nu uit Graph `/admin/sharepoint/settings`, en alleen wat Graph niet kan (standaardlinks met het nieuwe `-IncludeLinkSettings`, site-afwijkingen, externe gebruikers) gaat via PnP, overgeslagen met een waarschuwing als PnP niet kan aanmelden. [`Test-EmailSecurityPosture.ps1`](scripts/PatronToolkit/Security/readme.nl.md#test-emailsecuritypostureps1) riep `Connect-IPPSSession` zonder parameters aan en las onder GDAP je eigen tenant |
| **Resultaten die fout of leeg waren.** [`Get-IntunePolicyAssignments.ps1`](scripts/PatronToolkit/Intune/readme.nl.md#get-intunepolicyassignmentsps1) en [`Get-AutopilotDevices.ps1`](scripts/PatronToolkit/Intune/readme.nl.md#get-autopilotdevicesps1) riepen cmdlets aan die in Microsoft.Graph v2 niet bestaan, verborgen door `SilentlyContinue`: Settings Catalog-toewijzingen en deploymentprofielen ontbraken altijd. Beide gebruiken nu Graph met paging, en Autopilot telt niet langer elk apparaat als niet-toegewezen (Graph zegt `assignedInSync`, niet `assigned`). [`Get-MessageTraceReport.ps1`](scripts/PatronToolkit/Exchange/readme.nl.md#get-messagetracereportps1) stopte bij 5000 rijen en gebruikte het uitgefaseerde `Get-MessageTraceDetail`; het pagineert V2 nu in stukken van 10 dagen tot 90 dagen terug (nieuw `-MaxResults`). De DMARC-parsing in `Test-EmailAuthenticationRecords` kon `sp=` als beleid lezen; `Get-SuspiciousInboxRules` noemde interne `EX:`-ontvangers extern; de alert- en consentrapporten sorteerden ernst alfabetisch; `Get-TeamsConfigReport` las een eigenschap voor anoniem deelnemen die de cmdlet niet heeft, en haalt de teaminventaris nu uit Graph. `Get-SuspiciousInboxRules` blijft bewust op Exchange: Graph `messageRules` geeft nooit verborgen regels terug, en die zoekt het script juist |
| Geverifieerd: syntaxcheck; linkcheck; elke gebruikte cmdlet en parameter van Graph 2.41.1 en PnP 3.4.1 bestaat, en de drie verdwenen Graph-cmdlets niet; unittests van de DMARC-regex, de controle intern/extern en de sortering op ernst; helpblokken afgestemd op de parameters. **Niet** geverifieerd: een run tegen een tenant - `$expand=assignments` op alle Intune-collecties, de waarden uit `/admin/sharepoint/settings`, V2-paging boven 5000 rijen, PnP-aanmelding en de eigenschapsnamen van de Teams-configuratie |

### 2026-10-08 (10)
| Wijziging |
|--------|
| **[`Connect-M365.ps1`](scripts/Startup/readme.nl.md#connect-m365ps1): Exchange-sessies gesloten op connection id, en wat de eerste scripts erop nodig hadden.** `Disconnect-M365Exchange` draaide `Disconnect-ExchangeOnline` zonder `-ConnectionId`, waardoor een script dat alleen een Security & Compliance-sessie toevoegde - of een script dat door een ander werd aangeroepen - ook de Exchange-sessie van de aanroeper sloot. `Connect-M365Exchange` geeft nu de ids terug van de sessies die het opende, en alleen die worden gesloten. Een delegated Exchange-aanmelding geeft `-DelegatedOrganization` alleen nog onder GDAP mee; daarbuiten meldde het een beheerder in zijn eigen tenant aan als "partner" van die tenant. Nieuw: `-EnableSearchOnlySession` (Content Search-purges), `Disconnect-M365Teams`, `Connect-M365PnP -AppOnly` (de certificaat-app uit `graph.appid.json`) en `Invoke-M365GraphPaged` (volgt `@odata.nextLink`), dat twee scripts elk voor zichzelf hadden geschreven |
| Geverifieerd: syntaxcheck; met gemockte Exchange-cmdlets: Direct met `-TenantId` meldt aan zonder `-DelegatedOrganization`, een tweede aanroep hergebruikt de sessie, een kind dat alleen IPPS toevoegt sluit alleen die sessie en die van de ouder blijft open, GDAP gebruikt het klantdomein en een andere klant opent een nieuwe sessie; `Invoke-M365GraphPaged` met een gemockte collectie van twee pagina's en een lege. **Niet** geverifieerd: tegen een tenant |

### 2026-10-08 (9)
| Wijziging |
|--------|
| **[`Office365Toolkit/`](scripts/Office365Toolkit/readme.nl.md) meldt aan via [`Connect-M365.ps1`](scripts/Startup/readme.nl.md#connect-m365ps1).** Alle negen scripts: standaard delegated (device code en GDAP-klant uit `load.config.ps1`), nieuw `-ClientId`, `-CertificateThumbprint` en `-AppOnly` voor app-only, en ze verbreken alleen wat ze zelf openden. De vier Exchange-scripts en `Test-SharedMailboxSignIn` gaven `-Organization` mee bij een interactieve aanmelding, waardoor ze onder GDAP in de eigen tenant van de partner uitkwamen; ze bereiken de klant nu met `-DelegatedOrganization` |
| **Scripts die stilletjes te weinig teruggaven.** [`Get-IntunePolicyInventory.ps1`](scripts/Office365Toolkit/Intune/readme.nl.md#get-intunepolicyinventoryps1) riep `Get-MgDeviceManagementConfigurationPolicy` en `Get-MgDeviceManagementIntent` aan, die in Microsoft.Graph v2 niet bestaan: Settings Catalog en Endpoint Security ontbraken altijd. Het leest nu alle vijf beleidstypen via Graph, met paging. [`Get-SecureScoreReport.ps1`](scripts/Office365Toolkit/Security/readme.nl.md#get-securescorereportps1) toonde altijd een lege controltabel (het las getypeerde eigenschappen uit `AdditionalProperties`); het koppelt elke control nu aan zijn controlprofiel voor de maximale punten en de titel |
| **Meer Graph, minder bugs.** [`Search-MailboxAuditLog.ps1`](scripts/Office365Toolkit/Exchange/readme.nl.md#search-mailboxauditlogps1) gebruikt nu de Graph Audit Log Query API (aanmaken, wachten, pagineren) met nieuw `-TimeoutMinutes`; `-UseExchange` houdt `Search-UnifiedAuditLog`, nu één gepagineerde zoekopdracht per recordtype. [`Remove-EnterpriseAppConsent.ps1`](scripts/Office365Toolkit/Security/readme.nl.md#remove-enterpriseappconsentps1) filtert grants op de server in plaats van alle grants van de tenant te lezen, stopt bij een mislukte leesactie in plaats van "geen grants" te melden, escapet apostroffen in filters, toont rolnamen in plaats van GUID's en vraagt schrijfscopes alleen met `-Apply`. [`Test-MailboxForwardingRisk.ps1`](scripts/Office365Toolkit/Exchange/readme.nl.md#test-mailboxforwardingriskps1) noemt een ontvanger `[EX:/o=...]` niet langer extern. Wat op Exchange blijft (add-ins, doorstuur- en sweepregels, CAS-instellingen, EOP-beleid, de lijst met gedeelde mailboxen) heeft geen Graph-API; elke readme zegt dat |
| Geverifieerd: syntaxcheck; linkcheck; elke gebruikte Mg-cmdlet bestaat in Microsoft.Graph 2.41.1 en de twee verdwenen niet; offline runs met gemockte Graph-aanroepen van de logica voor Secure Score, de Intune-inventaris (paging, aantallen toewijzingen), de auditquery (request body, twee pagina's, mislukte status) en app-consent (filters, escaping, rolopzoeking); de classificatie van doorstuurontvangers met een unittest. **Niet** geverifieerd: een run tegen een tenant - de echte statuswaarden en recordvelden van de auditquery, `$expand=assignments` op beta `configurationPolicies`, of de previewscopes volstaan, en het GDAP-pad in de praktijk |

### 2026-10-08 (9)
| Wijziging |
|--------|
| **Nieuw [`Update-SessionHostImage.ps1`](scripts/RDS/Update-SessionHostImage.ps1): een Windows 11 multi-session-image (of AVD-host) waarop de nieuwe Teams, de nieuwe Outlook en Copilot blijven werken met FSLogix, zonder FSLogix bij te werken.** Drie gedeelde hosts, gebouwd van een image uit 2024 (24H2, 26100), gingen steeds op dezelfde manier stuk: een app werkt zichzelf per gebruiker bij op één host, FSLogix speelt die exacte versie opnieuw af op een andere host die hem niet heeft, en de registratie mislukt met `0x80070490`. Repair-AppxPackageStore en Update-TeamsClient herstellen de apps, maar niets controleerde wat de image eromheen meedraagt, of hield het weglopen tegen. Het script controleert de editie en een openstaande herstart, de FSLogix-build (alleen lezen), de rem op updates voor de Store en Teams, WebView2 tegenover Edge Stable, de klaargezette builds en gebruikers met een nieuwere, elk framework waar de manifests van de apps van afhangen, Teams op AVD (IsWVDEnvironment, de minimale build voor SlimCore, de vergaderinvoegtoepassing, de WebRTC-redirector die sinds 1 oktober 2026 niet meer ondersteund wordt en op 1 april 2027 verdwijnt), Shared Computer Activation, de aanmeldbroker en `redirections.xml`; `-ForCapture` voegt de Sysprep-controle toe. Het herstelt het beleid, SCA en WebView2 zelf, de apps via de twee bestaande scripts, leest alles opnieuw uit en vergelijkt met `-ComputerName` de pool. Menu-item `J` |
| Geverifieerd: syntaxcontrole; het opvragen van Edge Stable, het uitlezen van WebView2 / Edge / het Office-kanaal uit het register en de regex voor pakketfamilies zijn lokaal gedraaid op Windows 11 (niet multi-session, niet verhoogd). **Niet** geverifieerd: een volledige run, de herstelacties, `-ComputerName` of `-ForCapture` op een echte sessiehost of image-VM |

### 2026-10-08 (8)
| Wijziging |
|--------|
| **Nieuw [`Connect-M365.ps1`](scripts/Startup/Connect-M365.ps1): één aanmelding voor elk script, Graph eerst en standaard delegated.** Een audit van alle M365-scripts liet zien dat elk script op zijn eigen manier aanmeldde: alleen de start van `functies.ps1` volgde `useDeviceCodeAuth` uit `load.config.ps1`, geen enkel Exchange-script bereikte een GDAP-klant (ze gaven `-Organization` mee, dat Exchange alleen bij app-only aanmelden gebruikt; een partner heeft `-DelegatedOrganization` nodig), een twaalftal scripts kon alleen app-only draaien en zo'n 35 alleen in de browser. Het nieuwe bestand geeft `Connect-M365Graph`, `Connect-M365Exchange` (met `-IncludeCompliance`), `Connect-M365Teams` en `Connect-M365PnP` dezelfde regels: standaard delegated, device code als `load.config.ps1` dat zegt, de GDAP-klant uit `$global:cid` / `Connect-Tenant`, app-only met `-ClientId` + `-CertificateThumbprint` of `-AppOnly` uit `graph.appid.json`; een bestaande sessie wordt hergebruikt als die past, en `Disconnect-M365Graph` / `Disconnect-M365Exchange` sluiten alleen wat het script zelf opende. Exchange, Teams en PnP alleen voor werk waar Graph geen API voor heeft. De scripts stappen erop over in de commits hierna |
| Geverifieerd: syntaxcheck; de tenantkeuze (geen instelling, GDAP met `cid`, expliciete `-TenantId`, Direct), het Exchange-klantdomein onder GDAP, de keuze voor device code (`useDeviceCodeAuth`, `-Interactive` dat het overschrijft) en het opzoeken in `graph.appid.json` (per tenant, de enige entry, een onbekende tenant met een duidelijke fout) lokaal uitgevoerd; parameternamen gecontroleerd tegen ExchangeOnlineManagement 3.10.1 en Microsoft.Graph.Authentication 2.41.1. **Niet** geverifieerd: een echte aanmelding bij een tenant |

### 2026-10-08 (7)
| Wijziging |
|--------|
| **GitHub Actions: [`.github/workflows/ci.yml`](.github/workflows/ci.yml).** Tot nu toe draaide elke controle alleen lokaal, via de pre-commit-hook en de Claude Code-hooks; een commit uit een clone zonder `core.hooksPath`, of uit de webeditor van GitHub, kwam ongecontroleerd op `main`. De workflow draait bij elke push en PR naar `devel`/`main` en voert niets uit - hij parset en lint alleen. Vier jobs: **PowerShell 7** ([`Test-PowerShellSyntax.ps1`](scripts/Startup/Test-PowerShellSyntax.ps1) op elke `.ps1`/`.psm1`, en PSScriptAnalyzer op foutniveau, zonder `PSAvoidUsingConvertToSecureStringWithPlainText`, die de break-glass-scripts bewust raken); **Windows PowerShell 5.1** (elk script zonder `#Requires -Version 7` parsen); **readmes** ([`Test-MarkdownLinks.ps1`](scripts/Startup/Test-MarkdownLinks.ps1), [`Update-ReadmeHeader.ps1`](scripts/Startup/Update-ReadmeHeader.ps1) - dat faalt op een ontbrekende taal - en [`Update-ScriptIndex.ps1`](scripts/Startup/Update-ScriptIndex.ps1), gevolgd door `git diff --exit-code` zodat verouderde gegenereerde bestanden falen); **shell** (`bash -n` en ShellCheck op waarschuwingsniveau op elk `.sh`). Bevindingen verschijnen als annotaties op bestand en regel |
| **De 5.1-job vond 66 scripts die niet parsen in Windows PowerShell 5.1.** Bijna allemaal UTF-8 zonder BOM met een teken als `—` of `é`: 5.1 leest ze als ANSI, de bytes worden een losse quote, en het script breekt met "string is missing the terminator". PowerShell 7 heeft dat probleem niet, dus het viel niet op - maar Intune, GPO en geplande taken draaien 5.1. Een paar andere gebruiken `??` of `?.` zonder `#Requires -Version 7` (`Import-M365Users.ps1`, `create_scheduled_task.ps1`, `Get-SharePointStorageReport.ps1`). De job is daarom voorlopig `continue-on-error`: hij meldt, hij blokkeert niet. De scripts repareren is een aparte wijziging |
| Geverifieerd: op een schone checkout van `HEAD`, lokaal, zijn PowerShell 7-syntax (194 bestanden), de analyzer op foutniveau (alleen de uitgezonderde regel), de linkcontrole, het genereren van headers en index (geen verschil) en ShellCheck 0.11 op [`Invoke-LinuxCleanup.sh`](scripts/Linux/Invoke-LinuxCleanup.sh) allemaal schoon; de 5.1-parse is gedraaid met `powershell.exe` en geeft de lijst hierboven. Had de eerste run op GitHub een correctie nodig, dan staat die in de commit hierna |

### 2026-10-08 (6)
| Wijziging |
|--------|
| **Modules worden bij het starten zonder vraag geïnstalleerd en bijgewerkt.** [`load.ps1`](load.ps1) draait [`Update-Modules.ps1`](scripts/Startup/Update-Modules.ps1) nu met het nieuwe `-Auto` in plaats van `-Prompt`: wat ontbreekt wordt geïnstalleerd, wat verouderd is wordt bijgewerkt, en alleen dat wordt getoond; als alles actueel is is het één regel, `Modules OK`. `-Prompt` blijft voor wie gevraagd wil worden. Dezelfde regel `-RequiredOnly -Auto -MaxAgeHours 24` is wat in een PowerShell-profiel hoort |
| **Nieuw: [`Test-RequiredModules.ps1`](scripts/Startup/Test-RequiredModules.ps1), door de docs-hook na elke wijziging gedraaid.** De startcontrole installeert alleen wat [`RequiredModules.psd1`](scripts/Startup/RequiredModules.psd1) noemt, en een script dat een nieuwe module ging gebruiken werkte op de machine van de maker en faalde overal anders tot iemand eraan dacht hem toe te voegen. Het script doorzoekt elke `.ps1`/`.psm1` op `#Requires -Modules`, `Import-Module` en `Install-Module` met een letterlijke naam en meldt elke naam die in de lijst ontbreekt. [`sync-docs.ps1`](.claude/hooks/sync-docs.ps1) draait het na elke wijziging van een `.ps1`, `.psd1` of `.md` (en maakt Claude wakker) en waarschuwt ermee bij pre-commit. Modules die bewust niet uit de gallery komen staan in de nieuwe sectie `NotManaged`, met reden: `ActiveDirectory`, `WebAdministration`, `AzureAD`, `Microsoft.Graph` |
| De eerste run van die controle vond vijf modules die scripts gebruikten maar die in geen lijst stonden: `Microsoft.Graph.Reports` en `Az.OperationalInsights` (in `#Requires`-regels), `DCToolbox`, `IntuneBackupAndRestore` en `Az.Accounts`. Alle vijf staan nu in de lijst. Menutoetsen `U` (Update-Modules, dat nog geen toets had) en `Z` (Test-RequiredModules) |
| Geverifieerd: syntaxcontrole; `Test-RequiredModules.ps1` op de repository is schoon onder PowerShell 7.6 en 5.1, en een testbestand met een `#Requires`-lijst met een modulespecificatie en een `Import-Module -Name '...'` gaf precies die drie namen, terwijl `Import-Module $dynamic` werd overgeslagen; de PostEdit-hook meldde de ontbrekende module voor een testbestand en bleef stil voor de schone repository. `-Auto` draaide echt op deze machine: het installeerde de ontbrekende `DCToolbox` 2.1.6 zonder vraag (ongeveer 30 s, eenmalig), en de volgende start toonde alleen `Modules OK (20 vereist, actueel)` in 2 s inclusief het starten van pwsh. **Niet** geverifieerd: een module bijwerken die voor alle gebruikers is geïnstalleerd vanuit een sessie zonder adminrechten (verwacht: een foutmelding) |

### 2026-10-08 (5)
| Wijziging |
|--------|
| **[`Invoke-LinuxCleanup.sh`](scripts/Linux/Invoke-LinuxCleanup.sh) na de eerste run op een echte 3CX-server.** De proefdraai daar liet drie problemen zien. Hij meldde `apt/dpkg is running` en sloeg elke pakketstap over, terwijl `apt-get` gewoon werkte: de controle zocht naar een proces `unattended-upgr`, en `unattended-upgrades` houdt er altijd een draaiende. Nu wordt de eigen lock van dpkg in `/proc/locks` gelezen. De journal (daar 3,2 GB) zat niet in de schatting; de proefdraai rekent nu uit wat `journalctl --vacuum-time/--vacuum-size` vrijmaakt, zoals journald het beslist: alleen gearchiveerde bestanden, de oudste eerst, op de tijd in de bestandsnaam. En een back-up van 1,2 GB uit 2020 in `/var/lib/3cxpbx/Data/Backups`, de map van vóór `Instance1`, verscheen niet als back-up. Die map en de bijbehorende `Logs` doen nu mee, en elke back-up wordt met datum en grootte getoond, zodat `--keep-backups` een bewuste keuze is |
| Geverifieerd: `bash -n`; in een Debian 12-container met een draaiende `systemd-journald` en geroteerde journals kwam de schatting van de proefdraai (74,2 MB) overeen met wat `--apply` vrijmaakte (74,2 MB), en een nagemaakt gearchiveerd bestand dat volgens zijn naam 60 dagen oud is, werd meegeteld en verwijderd; met `--keep-backups 3` werden de back-ups uit 2020 (oude map) en die van v18 verwijderd en de 3 nieuwste gehouden; een proces `unattended-upgr` blokkeert de pakketstappen niet meer, een vastgehouden dpkg-lock (`fcntl`) nog wel. **Niet** geverifieerd: `--apply` op de echte 3CX-server |

### 2026-10-08 (4)
| Wijziging |
|-----------|
| **[`Install-Printer.ps1`](scripts/Device/Printer/Install-Printer.ps1) gehard voor onbewaakte runs na een golden image.** Eén echte bug: de preflight vroeg de spooler of een driver geïnstalleerd was *voordat* er op de spooler werd gewacht, dus bij een eerste opstart zou elke driver als ontbrekend zijn gemeld. Verder kan een run niet meer halverwege vastlopen op foute invoer: de hele JSON wordt eerst gevalideerd en elk probleem in één keer gemeld (onbekende velden zoals `adress`, dubbele namen, namen die Windows weigert, adressen, poorten, enumwaarden, `"true"` als tekst, twee printers op één poort met verschillende adressen); de INF wordt gelezen voordat pnputil hem ziet (printerklasse, een sectie voor deze architectuur, de exacte drivernaam tussen de modellen — met de best passende namen als hij niet klopt — en een ondertekende catalogus voor deze architectuur); alleen de driver voor de eigen architectuur telt als geïnstalleerd. Gedocumenteerd in de [Printer-readme](scripts/Device/Printer/readme.nl.md#install-printerps1) |
| Verder: een machinebrede vergrendeling zodat een opstarttaak en een RMM-job niet allebei installeren; de spooler wordt afgewacht tot hij antwoordt, en herstart met één nieuwe poging als hij tijdens een installatie vastloopt (bewust niet na elke driver, zoals sommige gepubliceerde scripts doen — dat onderbreekt het afdrukken op een sessiehost in gebruik); afdrukstandaarden worden gelezen en geschreven in een job met time-out; proxy-/loginpagina's en bestanden die geen zip zijn worden geweigerd als download, 1 GB vrij vereist; de JSON van een URL wordt als terugval bewaard; `-Proxy`; openbare GitHub-bestanden komen via de downloadlink van de release en `raw.githubusercontent.com`, buiten de API-limiet van 60 verzoeken per uur die een pool achter één NAT zou opmaken; LFS-pointers en afgekapte trees worden geweigerd; een gewijzigd adres verplaatst of herbouwt de poort; één geroteerde `Install-Printer.log`; en een schone run schrijft `ConfigSha256`/`LastSuccess` onder `HKLM:\SOFTWARE\M365-Scripts\InstallPrinter` voor detectie. Vergeleken met gepubliceerde scripts van MSEndpointMgr, Konrad Brunner (AlyaKoni) en Printune |
| Geverifieerd onder Windows PowerShell 5.1 en PowerShell 7: de INF-lezer op zes eigen printer-INF's van Windows, exacte en bijna-goede namen op `prnms009.inf`, synthetische pakketten (alleen x86, `%token%`, ontbrekende catalogus, alleen een installer, geen printer); HTML en rommel opgeslagen als `.zip`; de time-out; de vergrendeling met drie parallelle processen (één wacht en krijgt hem, één geeft op na zijn budget); de cache-terugval bij een 404; een raw-download terwijl de API gelimiteerd was (die limiet werd tijdens het testen echt bereikt); een kapotte JSON met 19 problemen; volledige `-CheckOnly`/`-WhatIf`-runs, een typfout, een leeg bestand en een foute proxy. Die runs liepen met de controle op verhoogde rechten omzeild, omdat deze sessie niet verhoogd was. **Niet** geverifieerd: een verhoogde run die een driver en printer installeert, het herbouwen van een poort, en een eerste opstart uit een golden image |

### 2026-10-08 (3)
| Wijziging |
|--------|
| **[`load.ps1`](load.ps1) controleert de modules bij elke start: ontbrekend, te oud, of met een update.** Voorheen keek het alleen of zeven vaste modules bestonden — een verouderde module, of een module die een nieuwer script nodig had, viel pas op als een commando faalde. Nu draait het [`Update-Modules.ps1`](scripts/Startup/Update-Modules.ps1) `-RequiredOnly -Prompt`, toont wat ontbreekt, onder de minimumversie zit of achterloopt op de PowerShell Gallery, en vraagt `Deze n module(s) nu installeren/updaten? [J/n]`. De gallery-versies worden 24 uur gecachet (`%LOCALAPPDATA%\M365-Scripts\module-gallery-cache.json`), dus een normale start kost minder dan een seconde in plaats van zes. `-SkipModuleCheck` slaat het één keer over. Dezelfde aanroep, `-RequiredOnly -Prompt -MaxAgeHours 24`, kan in een PowerShell-profiel voor wie via `$PROFILE` start in plaats van via `load.ps1` |
| **Eén modulelijst: nieuw [`RequiredModules.psd1`](scripts/Startup/RequiredModules.psd1).** `load.ps1`, [`Install-Modules.ps1`](scripts/Startup/Install-Modules.ps1) en `Update-Modules.ps1` hadden elk een eigen lijst (7, 14 en 7 modules) en die kwamen niet overeen. Alle drie lezen nu dit bestand, dus een module daar toevoegen is genoeg om hem op elke machine bij de volgende start aangeboden te krijgen. Toegevoegd: `PnP.PowerShell` (gebruikt door 10 SharePoint/Teams-scripts, overgeslagen onder PowerShell 7.4) en `MicrosoftTeams`, die scripts gebruikten maar geen lijst installeerde. Verwijderd: `AzureAD` — Microsoft heeft die van de PowerShell Gallery gehaald, waardoor `Install-Modules.ps1` er bij elke run op faalde |
| `Update-Modules.ps1` herschreven: status per module (`Missing`, `BelowMinimum`, `UpdateAvailable`, `OK`, `Unknown`, `Skipped`), nieuw `-CheckOnly`, `-RequiredOnly`, `-MaxAgeHours`, `-Scope`, `-Quiet`, `-PassThru`, `-Prompt`. Het leest de geïnstalleerde versie met `Get-Module -ListAvailable` (ziet ook modules die niet via PowerShellGet zijn geïnstalleerd), bevraagt de gallery met `Find-PSResource` waar beschikbaar (3 s in plaats van 9 s met `Find-Module`), en installeert ernaast waar `Update-Module` zou weigeren. Zonder parameters werkt het daarna nog steeds alle andere geïnstalleerde modules bij, zoals voorheen |
| Geverifieerd: syntaxcontrole; op PowerShell 7.6 meldt `-RequiredOnly -CheckOnly` tegen de live gallery alle 15 modules `OK` op deze machine (6 s), en uit de cache in 1,7 s inclusief het starten van pwsh (0,8 s in een draaiende sessie); `-Prompt` geeft één regel `Modules OK`, en valt op een niet-interactieve host terug op niets wijzigen; met een testlijst en een aangepaste cache meldt het `Missing`, `BelowMinimum`, `UpdateAvailable`, `OK` en `Skipped` correct, in lijstvolgorde, en `-PassThru` geeft de objecten terug die `load.ps1` leest; dezelfde test onder Windows PowerShell 5.1 werkt en ziet de eigen modulemappen van die runtime. **Niet** geverifieerd: een echte installatie- of updaterun (er is niets geïnstalleerd op deze machine), en `load.ps1` interactief van start tot menu |

### 2026-10-08 (2)
| Wijziging |
|--------|
| **Nieuw: [`Invoke-LinuxCleanup.sh`](scripts/Linux/Invoke-LinuxCleanup.sh) in de nieuwe map [`Linux/`](scripts/Linux/readme.nl.md)** — de Linux-tegenhanger van `Invoke-WindowsCleanup.ps1`, voor een Debian/Ubuntu-server en vooral een server waarop 3CX Phone System draait. Een bash-script, omdat zo'n server geen PowerShell heeft. Ruimt de APT-cache op, `autoremove` (oude kernels; geweigerd als de lijst een 3CX-pakket bevat, overgeslagen terwijl apt/dpkg draait), achtergebleven pakketconfiguratie, uitgeschakelde snap-revisies, de systemd-journal, geroteerde logs, crashdumps, `/tmp`, gebruikerscaches en prullenbakken, optioneel Docker (`--docker`, nooit volumes), en als 3CX gevonden wordt de 3CX-logs en back-ups voorbij de nieuwste N (`--keep-backups`). Gespreksopnames, de database en de configuratie worden alleen gerapporteerd. Standaard een proefdraai, `--apply` om op te ruimen, `--check-only` voor monitoring met exitcode `2` als er werk is |
| Nieuw: [`.gitattributes`](.gitattributes): `*.sh` wordt met LF-regeleinden uitgecheckt, ook op Windows — met CRLF faalt bash op de server al op de eerste regel |
| Geverifieerd: `bash -n` en ShellCheck (geen waarschuwingen); in een Debian 12-container met een nagebootste 3CX-mapindeling, verouderde bestanden, 7 back-ups, een opname, een autoremove-kandidaat en een pakket met achtergebleven configuratie: proefdraai en `--check-only` wijzigen niets (exit `0` / `2`), `--apply` verwijdert precies de oude bestanden (actieve logs, recente bestanden, de opname, het lockbestand van PostgreSQL en `systemd-private-*` blijven), houdt de 3 nieuwste back-ups, een tweede `--apply` vindt niets, zonder 3CX vallen de 3CX-onderdelen weg, en totalen boven 2 GB kloppen (Debians `mawk` liep met `printf "%d"` over bij 2 GiB, nu `%.0f`). **Niet** geverifieerd: een echte 3CX-server (de log- en back-uppaden komen uit de Linux-indeling van 3CX), de journal (de container heeft geen systemd), snap en `--docker` |

### 2026-10-08
| Wijziging |
|-----------|
| **Nieuw: [`Install-Printer.ps1`](scripts/Device/Printer/Install-Printer.ps1) in de nieuwe map [`Device/Printer/`](scripts/Device/Printer/readme.nl.md).** Installeert printerdrivers en TCP/IP-printers zoals beschreven in één JSON-bestand ([`printers.example.json`](scripts/Device/Printer/printers.example.json)). Drivers komen van een GitHub-release-asset, een map in een GitHub-repository (via de API, zodat een privé-repository werkt met `-GitHubToken` / `GITHUB_TOKEN`; het token gaat alleen naar GitHubs eigen hosts), een willekeurige https-URL of een share. Alleen een ontbrekende driver, of een die ouder is dan de `version` in de JSON, wordt gedownload; een optionele `sha256` en de catalogushandtekening worden gecontroleerd vóór `pnputil /add-driver /install` en `Add-PrinterDriver`. Daarna poort, printer, locatie/opmerking/delen en afdrukstandaarden; `"ensure": "absent"` verwijdert een printer. Het bestaande [`Add-NetworkPrinterConnection.ps1`](scripts/TenantOnboarding/AppDeployment/Add-NetworkPrinterConnection.ps1) voegt alleen een printer toe voor een driver die er al is |
| Gemaakt om zonder toezicht te draaien op een server of sessiehost die net uit een golden image komt: een Print Spooler die nog niet gestart is wordt gestart en afgewacht, downloads die falen op DNS of een time-out worden opnieuw geprobeerd binnen `-WaitSeconds` (een 401/403/404 faalt meteen), het start zichzelf opnieuw als 64-bit omdat `pnputil` niet bestaat onder SysWOW64, en elke run is idempotent zodat het ook bij elke opstart kan draaien. Werkwijzen overgenomen uit gepubliceerde Intune/RMM-printerhandleidingen: pnputil-exitcodes `259`/`3010`/`1641` als succes met een verwijzing naar `setupapi.dev.log`, SNMP uit op nieuwe poorten tenzij `"snmp": true`, `Set-PrintConfiguration` in een job met een time-out van 2 minuten omdat sommige universele drivers erin blijven hangen. Menutoets `N` |
| Geverifieerd: syntaxcontrole; onder Windows PowerShell 5.1 en PowerShell 7 de functies afzonderlijk — een echte release-asset van `cli/cli` (en de weigering als een patroon 5 assets oplevert), een map van 7 bestanden uit `actions/checkout` en een los bestand via de API, een 404 met de tokenhint, `sha256` die klopt en niet klopt, INF-zoeken in een UTF-16-pakket met x86/x64-mappen, de catalogushandtekening van Windows' eigen `prnms009.inf` (Microsoft Print To PDF) en de versie ervan gedecodeerd als `10.0.26100.8951`, opnieuw proberen bij een tijdelijke fout, niet opnieuw bij een 404, opgeven binnen het budget; het hele script met `-CheckOnly` (exit `2`), `-WhatIf`, `-Printer` met één treffer, `-Quiet` op een apparaat dat in orde is (geen uitvoer, exit `0`), RMM-variabelen, een onvolledige JSON en de 32-bit-herstart. Bij die runs was de controle op verhoogde rechten omzeild, omdat deze sessie niet verhoogd was. **Niet** geverifieerd: een verhoogde run die echt een driver en een printer installeert, en een eerste opstart uit een golden image |

### 2026-10-07
| Wijziging |
|-----------|
| **[`Update-TeamsClient.ps1`](scripts/Device/Update-TeamsClient.ps1) installeert de build waartegen het heeft vergeleken.** De versiecontrole vraagt de Teams-configservice welke build actueel is, maar de installatie liet `teamsbootstrapper.exe -p` downloaden wat zijn eigen gefaseerde uitrol uitdeelde — en die twee liepen wekenlang uiteen. Een run eindigde met `Installed build 26246.1604.5133.838 is still older than the published 26260.1701.5139.3736`, drie weken nadat die build was gepubliceerd, en de volgende geplande run zou de host weer verouderd noemen en opnieuw installeren. De configservice geeft ook een `buildLink` naar precies die MSIX, die het script wel las maar nooit gebruikte. Stap 5 downloadt dat pakket nu en controleert grootte en Microsoft-handtekening voordat er iets wordt verwijderd, en stap 7 provisiont het met `-p -o`. Mislukt de download of de controle, dan waarschuwt de run en valt terug op de keuze van de bootstrapper zelf, want er is dan nog niets verwijderd |
| Nieuwe `-UseBootstrapperBuild` (NinjaOne: `useBootstrapperBuild`) zet het oude gedrag terug, waarbij Microsofts gefaseerde uitrol beslist. Niet te combineren met `-UseWinget`. Beschreven in de [Device-readme](scripts/Device/readme.nl.md#update-teamsclientps1), [Update-TeamsClient.md](scripts/Device/Update-TeamsClient.md) en de IT Glue-versie (md + opnieuw gegenereerde html) |
| Geverifieerd: syntaxcontrole; de live configservice publiceert `26260.1701.5139.3736` met een `buildLink` op `teamsinstaller.public.onecdn.static.microsoft`; de eigen `Get-LatestTeamsBuild` en `Save-VerifiedDownload` van het script met de logica van stap 5 downloadden onder Windows PowerShell 5.1 het pakket van 274 MB en accepteerden de handtekening (`Valid`, `O=Microsoft Corporation`, ook onder PowerShell 7); een link die 404 antwoordt gaf de terugvalwaarschuwing en liet geen bestand achter; `-UseWinget -UseBootstrapperBuild` samen wordt op beide runtimes met exitcode `1` geweigerd. **Niet** geverifieerd: een volledige run met adminrechten die vanuit het gedownloade pakket provisiont — er is nog geen host met deze versie bijgewerkt |
### 2026-10-06
| Wijziging |
|-----------|
| **[`Get-SharePointStorageReport.ps1`](scripts/Reporting/Get-SharePointStorageReport.ps1) spreekt zichzelf niet langer tegen over versiehistorie.** Versiehistorie overslaan doet `-SkipVersions` al, en `-FastMode` impliceert dat — maar die implicatie werd pas toegepast *nadat* de modusregel geschreven was, waardoor een `-FastMode`-run eerst `Full scan including version history` meldde en twee regels verder `Fast scan (no version history, no detail rows)`. Bij een run van enkele uren is dat het verschil tussen de uitvoer vertrouwen of niet. `-FastMode` zet `-SkipVersions` nu vóór de modusregel en heeft daarin een eigen regel |
| Geverifieerd: syntaxcontrole; de modusregel doorlopen voor alle vier de combinaties — `-Apply` geeft `Full scan including version history`, `-Apply -SkipVersions` geeft `Full scan (version history skipped)`, `-Apply -FastMode` en `-Apply -FastMode -SkipVersions` geven allebei precies één regel, `Fast scan (no version history, no detail rows)`. Aan wat er gescand wordt is niets veranderd |

### 2026-10-05 (15)
| Wijziging |
|--------|
| **[`Get-SharePointStorageReport.ps1`](scripts/Reporting/Get-SharePointStorageReport.ps1) toetst pdf's nu ook aan de limiet van Adobe.** Acrobat en Reader openen geen pdf waarvan het pad langer is dan 255 tekens — vooral vanuit een gesynchroniseerde of netwerkmap, waar de fix van Adobe uit 2021 niet altijd helpt — dus een pdf van 256 tot 259 lokale tekens kwam door de Windows-controle maar ging niet open. Zo'n bestand wordt nu gemarkeerd als `Adobe (255)` in de CSV met lange paden, de console en het Markdown-rapport. Beschreven in de [Reporting-readme](scripts/Reporting/readme.nl.md#lange-paden-windows-limieten) |
| Geverifieerd: syntaxcontrole; de meetfunctie gedraaid op pdf's van 255, 256, 259 en 260 lokale tekens — niets, `Adobe (255)`, `Adobe (255)` en `Windows (260)`. Niet tegen een live tenant gedraaid |

### 2026-10-05 (14)
| Wijziging |
|--------|
| **[`Get-SharePointStorageReport.ps1`](scripts/Reporting/Get-SharePointStorageReport.ps1) rapporteert nu de langste paden en toetst ze aan de Windows-limieten.** Een bibliotheek die in SharePoint in orde is, kan alsnog stuklopen zodra hij met OneDrive gesynchroniseerd wordt: het lokale pad `C:\Users\<gebruiker>\<Organisatie>\<Site> - <Bibliotheek>\...` is langer dan het SharePoint-pad, en niets in het rapport liet dat zien. Met `-Apply` (ook `-FastMode`) wordt nu elk bestand en elke map gemeten tegen de 400 tekens van SharePoint, Windows `MAX_PATH` (260) en, voor werkmappen, de 218 van Excel. Resultaat in `SharePoint_LongPaths_<timestamp>.csv`, langste eerst, plus een top 10 in de console en het Markdown-rapport; het overleeft hervatten vanaf een checkpoint |
| Het lokale pad wordt gemeten voor het ingeschakelde member-account met de **langste UPN** in de tenant, omdat de profielmap naar het UPN-voorvoegsel heet — een pad dat voor die gebruiker past, past voor iedereen. Daarvoor komt `User.Read.All` bij de interactieve aanmelding. De nieuwe parameters `-SyncProfilePath`, `-OrganizationName` en `-LongPathThreshold` (standaard 200) overschrijven de schatting. Beschreven in de [Reporting-readme](scripts/Reporting/readme.nl.md#lange-paden-windows-limieten) |
| Geverifieerd: syntaxcontrole; de meetfunctie gedraaid op voorbeeldpaden — een Excel-bestand van 205 lokale tekens blijft onder 218, een diep pad van 282 wordt gemarkeerd als `Windows (260)`, een pad van 441 SharePoint-tekens als `SharePoint (400)`, en een persoonlijke OneDrive-site wordt gemeten als `OneDrive - <Organisatie>`. Nog niet tegen een live tenant gedraaid, dus het opzoeken van UPN en organisatie via Graph is ongetest |

### 2026-10-05 (13)
| Wijziging |
|--------|
| **`Remove-CorporateWallpaper.ps1` verwijderde ook de bedrijfs-lockscreen.** Het wiste de hele `PersonalizationCSP`-sleutel en de hele map `C:\ProgramData\Wallpapers`, terwijl `Make-lockscreen.ps1` zijn `LockScreen*`-waarden in die sleutel en zijn afbeelding in die map bewaart. Het verwijdert nu alleen de `Desktop*`-waarden en de `corporate-background-*`-bestanden, en de sleutel of map alleen als er daarna niets meer in staat |
| Het miste ook de helft van wat `Set-CorporateWallpaper.ps1` schrijft: de terugval in `Policies\System` en elke andere geladen gebruikershive bleven op de bedrijfsachtergrond staan, en als SYSTEM trof de `HKCU`-reset het eigen profiel van SYSTEM in plaats van dat van een gebruiker. Het zet nu de beleidswaarden, elke geladen gebruikershive en het Default User-profiel — alleen waar ze naar een bedrijfsbestand wijzen — terug naar de standaardafbeelding van Windows, wist de getranscodeerde achtergrondcache van die gebruikers, en raakt `HKCU` alleen aan als het niet als SYSTEM draait. Logt naar de Intune-logmap; `-WhatIf` toont wat het zou doen |
| Geverifieerd: syntaxcontrole; de functies getest tegen een tijdelijke registersleutel — een bedrijfswaarde wordt teruggezet naar `img0.jpg` met stijl Opvullen, een lockscreen-bestand of een achtergrond elders wordt niet als de onze herkend, een vreemde achtergrond blijft staan, en `-WhatIf` wijzigt niets; en een volledige `-WhatIf`-run op een werkstation, die de Default User-hive met een melding overslaat als het niet verhoogd draait. Niet als SYSTEM of via Intune gedraaid |

### 2026-10-05 (12)
| Wijziging |
|--------|
| **Het `LocalAdmin`-wachtwoord van de USB-toolkit stond hardcoded in `scripts/Deployment/start.bat`**, werd na elke run op het scherm getoond en stond uitgeschreven in de Engelse readmes — samen met het interne IP-adres van de install-share. `start.bat` leest beide nu uit `start.local.cmd` ernaast (door git genegeerd; sjabloon `start.local.example.cmd`). Ontbreekt dat bestand of een waarde, dan vraagt het erom: het wachtwoord verborgen, het share-pad wanneer optie `E` gekozen wordt. Zonder wachtwoord stoppen optie `D`/`E` in plaats van een account aan te maken, en het wachtwoord wordt niet meer getoond |
| **Het wachtwoord staat nog in de git-geschiedenis en op elk toestel dat de toolkit heeft voorbereid — wijzig het.** Kopieer `start.local.example.cmd` naar `start.local.cmd` op de USB-stick met het nieuwe wachtwoord en de share |
| Geverifieerd met een kopie van `start.bat` waarin `net`, `wmic` en `reg` alleen tonen wat ze zouden doen: met `start.local.cmd` wordt het account aangemaakt met het wachtwoord uit het bestand (ook met `$`, `&` en `!`) en toont het menu de share; zonder en met een leeg antwoord wordt niets aangemaakt en vraagt optie `E` om het pad. De verborgen invoer zelf heeft een console nodig en is apart gecontroleerd (SecureString terug naar tekst in Windows PowerShell). Niet in OOBE gedraaid |

### 2026-10-05 (11)
| Wijziging |
|--------|
| De root-readme is overal klikbaar. De **Repositorystructuur**-boom was een codeblok, dus geen van de 215 regels was aanklikbaar; het is nu een `<pre>`-blok waarin elke map naar zijn readme linkt (in de taal van de lezer) en elk bestand naar het bestand |
| De **Menu**-tabellen linken elke tool naar wat de toets echt start, uit `menu.ps1`: 48 rijen, ook `Test-GroupPermissions` → `Test-DistributionGroupPermissions.ps1` en `Get-DLMembers` → `Get-DistributionGroupMembers.ps1`, waarvan de naam afwijkt van het label; de M365-functies linken naar de sectie over `functies.ps1`. Elke categorie in **Scriptcategorieën** kreeg een mapregel, en bestandsnamen in de lopende tekst linken naar het bestand — 384 per taal, alleen waar de naam naar precies één getrackt bestand wijst |
| Geverifieerd: elke link in de boom wijst naar een getrackt bestand of een getrackte map, in elke taal is hetzelfde aantal links toegevoegd, en de linkcontrole slaagt. Onderweg twee verouderde notities in de boom rechtgezet (Custom Scripts "aan hun pad vastzitten", de gedeelde Provisioning-module "door alle vier") |

### 2026-10-05 (10)
| Wijziging |
|--------|
| Elke map-readme volgt nu het patroon van `scripts/Intune/`: elk script in de tabel `## Scripts` linkt naar het bestand **en** naar zijn sectie (`([docs](#…))`). 18 mappen deden dat niet, in alle drie de talen: Azure/VM, DNS, Deployment, Device/DriveMapping, Graph en Intune/Desktop/Background/Desktop en /Lockscreen hadden helemaal geen scripttabel, en Reporting/Licensing alleen een boom; Device/audio, ClaudeDesktop, CoworkPrerequisites, DiskCleanup, iOS-Compliance-Updater, Get-Autopilot (geen bestandslink voor `GetAutoPilot.CMD`), UniFi, SMTP, Startup en één rij in SharePoint/Provisioning hadden rijen zonder docs-link |
| Waar een script onder een beschrijvende kop stond, draagt die kop nu de bestandsnaam, zodat de anchor in elke taal gelijk is (eerst gecontroleerd dat niets naar de oude anchor linkte). Scripts zonder sectie kregen een korte sectie op basis van hun eigen headercommentaar: `Remove-CorporateWallpaper.ps1`, `Invoke-`/`Detect-DiskCleanupIntune.ps1`, `UnifiApi.ps1`, `SharePointStructure.Common.ps1`, `Browse-InstallScripts.ps1`, en een gedeelde sectie voor de install/uninstall/detect-scripts van ClaudeDesktop. De opmerkingen bij `Remove-CorporateWallpaper.ps1` vermelden dat het niet alles terugdraait wat `Set-CorporateWallpaper.ps1` 2.3+ schrijft |
| Ook gecorrigeerd: de Intune-readme zei nog dat de Office-themascripts hun URL hardcoden, en de Provisioning-opmerkingen zeiden dat de gedeelde module door "alle vier" de scripts wordt gedot-sourcet — alle tien in de map gebruiken hem |
| Geverifieerd: elk script in elke map-readme heeft een bestandslink en een docs-link waarvan de anchor bestaat (gescripte controle over alle 57 map-readmes), en de linkcontrole slaagt over 4562 interne links. Er is niets gedraaid |

### 2026-10-05 (9)
| Wijziging |
|--------|
| `Test-MarkdownLinks.ps1` liet elke underscore vallen bij het omzetten van een kop naar een anchor, waardoor `## testsmtp_5min.ps1` `#testsmtp5minps1` werd terwijl GitHub er `#testsmtp_5minps1` van maakt. Een correcte link werd als kapot gemeld (en een kapotte zou zijn doorgelaten). Underscores worden nu alleen aan een woordrand verwijderd, waar ze nadruk betekenen; binnen een woord blijven ze staan, zoals bij GitHub |
| Geverifieerd: syntaxcontrole, en de linkcontrole over alle 204 markdownbestanden waarbij de nieuwe `[docs]`-link naar `#testsmtp_5minps1` klopt. `testsmtp_5min.ps1` is de enige kop in de repo met een underscore binnen een woord, dus geen ander resultaat verandert |

### 2026-10-05 (8)
| Wijziging |
|--------|
| [`Install-SharePointStructure.ps1`](scripts/SharePoint/Provisioning/Install-SharePointStructure.ps1) sloot een geslaagde opbouw af met de opdracht om de beveiligingsgroepen van één klant te vullen, op naamprefix, welke config er ook net was opgebouwd. Het noemt nu het aantal groepen en de config waar ze vandaan komen, gelezen via `Get-ConfigValue` zodat een config zonder groepen niet over strict mode struikelt. Voorbeelduitvoer in [`Update-TeamsClient.md`](scripts/Device/Update-TeamsClient.md) toonde een echt domeinaccount; nu `CONTOSO\admin` |
| Geverifieerd: syntaxcontrole, en de melding weergegeven met de voorbeeldconfig (13 groepen) en een config zonder groepen (0) onder strict mode. Een zoektocht door de hele repo buiten de versiegeschiedenis vindt geen klantnamen meer |

### 2026-10-05 (7)
| Wijziging |
|--------|
| **`Invoke-TeamsArchive.ps1 -DryRun` deed bij een eerste run geen dry-run.** Het script verwijdert conflicterende Graph-modules en herstart zichzelf in een schone `pwsh`-sessie, maar de herstart gaf alleen het scriptpad door — elke parameter viel weg. De herstarte sessie draaide met de standaardwaarden: geen `-DryRun`, geen `-Step10Only`, geen `-ChannelAction`, dus een run die als simulatie bedoeld was, deed de echte export en de interactieve Stap 10. Alleen een run in een sessie waarin de herstartvlag al gezet was, hield zijn parameters |
| De herstart geeft nu elke opgegeven parameter door (switches alleen als ze gezet zijn, waarden zoals ze gegeven zijn) en stopt met de exitcode van de herstarte run in plaats van altijd 0 |
| Geverifieerd met een nagebouwd script op basis van het echte param-blok en de doorgeefcode: `-DryRun -Step10Only -Step10Action undo` en waarden met spaties komen ongewijzigd aan in de herstarte sessie, standaardwaarden blijven standaard, en de exitcode van het kind komt terug. De archiver zelf is niet gedraaid |

### 2026-10-05 (6)
| Wijziging |
|--------|
| `scripts/Teams/vias_archiver.ps1` hernoemd naar [`Invoke-TeamsArchive.ps1`](scripts/Teams/Invoke-TeamsArchive.ps1) en er één klant uit gehaald: de wizardtitels, de vragen naar tenant en admin-account, de voorbeeld-SharePoint-URL, de naam van de tijdelijke app, de tijdelijke bestanden, de naam van de eDiscovery-case en de bestandsnaam van het rapport noemden allemaal die klant, en het standaard-Excel-bestand en de archiefmap wezen naar diens eigen bestand en netwerkschijf. De standaardwaarden zijn nu `C:\Temp\Teams_Channels.xlsx` en `C:\Temp\Teams_Archive` |
| Het Excel-werkblad werd gelezen via een hardcoded werkblad met de klantnaam. Nieuwe `-WorksheetName`; zonder wordt het eerste werkblad gelezen. De omgevingsvariabele voor de herstart is mee hernoemd |
| De Teams-readme kreeg de `## Scripts`-tabel die ontbrak, de nieuwe parameter en de kolommen die het Excel-bestand nodig heeft. Staat niet in [`menu.ps1`](menu.ps1), dus daar valt niets te hernoemen |
| Geverifieerd: syntaxcontrole en een zoektocht naar resterende klantnamen. Niet tegen een tenant gedraaid |

### 2026-10-05 (5)
| Wijziging |
|--------|
| [`SharePoint/Provisioning/`](scripts/SharePoint/Provisioning/readme.nl.md) noemde zich klantneutraal, maar leverde de volledige configuratie van één klant mee (tenant, eigenaar, site-URL's, groepen), een handleiding die voor een andere geschreven was, en vijf scripts waarvan de standaard `-ConfigPath` een configbestand met een klantnaam was dat niet bestond — zonder `-ConfigPath` faalden ze dus op een ontbrekend bestand |
| De klantconfig is vervangen door [`example.config.json`](scripts/SharePoint/Provisioning/example.config.json): hetzelfde model met Contoso-namen en `CHANGEME` in de tenant, de eigenaar en de site-URL's. Klantconfigs (`<klant>.config.json`) staan ernaast maar worden door git genegeerd, dus een bestaande blijft lokaal werken en wordt niet meer gepubliceerd |
| Nieuwe `Resolve-StructureConfigPath` in [`SharePointStructure.Common.ps1`](scripts/SharePoint/Provisioning/SharePointStructure.Common.ps1): zonder `-ConfigPath` nemen de vijf scripts nu de ene `*.config.json` waarin geen `CHANGEME` meer staat — de regel die [`Install-SharePointStructure.ps1`](scripts/SharePoint/Provisioning/Install-SharePointStructure.ps1), [`Remove-SharePointStructure.ps1`](scripts/SharePoint/Provisioning/Remove-SharePointStructure.ps1) en [`Sync-SharePointChannelMember.ps1`](scripts/SharePoint/Provisioning/Sync-SharePointChannelMember.ps1) al volgden. [`menu.ps1`](menu.ps1) zegt dat in de vraag in plaats van een bestand te noemen |
| De handleiding hernoemd naar [`SharePoint-Handleiding.md`](scripts/SharePoint/Provisioning/SharePoint-Handleiding.md) en omgezet naar een sjabloon (Contoso NV, merken Northwind en Fabrikam, met een notitie om ze te vervangen). [`New-StructureConfig.ps1`](scripts/SharePoint/Provisioning/New-StructureConfig.ps1) stelt niet langer de naam en merken van één klant als standaard voor; voorbeelden en readmes gebruiken Contoso. Interne kolomnamen (`PsMerk`, …) zijn ongewijzigd — die staan in elke config en in sites die al gebouwd zijn |
| Geverifieerd: syntaxcontrole op de map en [`menu.ps1`](menu.ps1); het voorbeeld laadt foutloos zodra `CHANGEME` is ingevuld en wordt zoals geleverd geweigerd; de resolver kiest de ene ingevulde config en slaat het voorbeeld over. Niet tegen een tenant gedraaid |

### 2026-10-05 (4)
| Wijziging |
|--------|
| [`Deploy-OfficeTheme.ps1`](scripts/Custom%20Scripts/Intune/Desktop/Deploy-OfficeTheme.ps1) en [`Deploy-Officecolors.ps1`](scripts/Custom%20Scripts/Intune/Desktop/Office%20Themes/Deploy-Officecolors.ps1) waren voor één klant gebouwd: de download-URL en bestandsnaam van het thema stonden hardcoded en wezen naar de `.thmx` en kleuren-XML van die klant in een GitHub-repo. Ze krijgen nu `-ThemeUrl`/`-ThemeName` en `-ColorsUrl`/`-ColorsName`; de naam is standaard het laatste deel van de URL en moet op `.thmx` of `.xml` eindigen. Zonder URL stoppen ze met exitcode 1 in plaats van te vragen, want onder Intune beantwoordt niemand die vraag |
| De themabestanden van de klant (`.thmx` en kleurenschema-`.xml`) uit de repo verwijderd. De readmes zeggen niet langer dat de scripts aan dit pad vastzitten, en leggen uit hoe je onder Intune parameters meegeeft (installatieopdracht van een Win32-app, of een kopie met ingevulde standaardwaarden) |
| **Bestaande Intune-uitrollen hebben hun eigen kopie van het oude script en blijven downloaden van de URL daarin** — die URL wijst naar een andere GitHub-repository, en als die vanuit deze wordt gesynchroniseerd, verliezen die uitrollen het bestand zodra dit op `main` staat |
| Geverifieerd: syntaxcontrole, de paden zonder URL en met verkeerde extensie stoppen met exitcode 1 en hun melding, en een procent-gecodeerde URL levert de verwachte bestandsnaam op. Er is geen download of Intune-uitrol gedraaid |

### 2026-10-05 (3)
| Wijziging |
|--------|
| [`Init-TempDisk.ps1`](scripts/Device/TempDisk/Init-TempDisk.ps1) hield de laatste herstart die het zelf veroorzaakte bij onder een registersleutel met de naam van één bedrijf. De sleutel is nu de parameter `-RestartMarkerPath`, standaard `HKLM:\SOFTWARE\M365-Scripts\InitTempDisk`, gevalideerd als `HKLM:`- of `HKCU:`-pad |
| **Op machines waar het al draaide, wordt de oude sleutel niet meer gelezen**, dus de herstart-cooldown begint één keer opnieuw: hoogstens één extra herstart per machine, en alleen als alle andere herstartvoorwaarden kloppen. Geef de oude sleutel mee als `-RestartMarkerPath` om hem te houden |
| Geverifieerd: syntaxcontrole, en het patroon van de parameter accepteert de standaard en weigert een bestandspad. Niet op een toestel gedraaid |

### 2026-10-05 (2)
| Wijziging |
|--------|
| Klantgegevens in voorbeelden vervangen door Contoso-placeholders: [`Set-UserManager.ps1`](scripts/Entra/Set-UserManager.ps1) (een maildomein van een klant), [`Import-DnsRecords.ps1`](scripts/DNS/Import-DnsRecords.ps1) (DNS-zone en DC van een klant), [`Get-ComputerLastLogon.ps1`](scripts/Reporting/Get-ComputerLastLogon.ps1) (het OU-pad van een klant) en [`Get-SharePointStorageReport.ps1`](scripts/Reporting/Get-SharePointStorageReport.ps1), waarvan de help de mailbox van een echte persoon noemde |
| Het licentierapport had een OneDrive-pad van een bedrijf (`C:\OneDrive\<Company>\...`) hardcoded in zowel [`genereer_rapport.ps1`](scripts/Reporting/Licensing/genereer_rapport.ps1) als [`genereer_licentie_overzicht.py`](scripts/Reporting/Licensing/genereer_licentie_overzicht.py), en de readme zei dat je de scripts moest aanpassen. De map komt nu uit `-ExportDir` / `--export-dir`, anders uit de omgevingsvariabele `LICENSING_EXPORT_DIR`; zonder een van beide stoppen ze met exitcode 2 in plaats van te gokken. De launcher controleert dat vóór `Join-Path`, dat anders op een leeg pad zou crashen |
| [`create_scheduled_task.ps1`](scripts/Reporting/Licensing/create_scheduled_task.ps1) haalde zijn instellingen uit aan te passen variabelen, met een vast serviceaccount. `-ExportDir` en `-RunAsUser` zijn nu verplichte parameters, `-RunDay`/`-RunTime` optioneel, en de taak geeft `--export-dir` aan Python mee. `-RunTime` werd bovendien genegeerd bij het berekenen van de eerste run (altijd 08:00); nu niet meer. **Een eerder geregistreerde taak draait zonder `--export-dir` en stopt nu meteen — registreer hem opnieuw** |
| Geverifieerd: syntaxcontrole op de gewijzigde PowerShell, `py_compile` op de Python-engine, en de launcher zonder exportmap stopt met exitcode 2 en de melding. De Python-engine zelf is niet gedraaid (geen `pandas` op deze machine) en de geplande taak is niet opnieuw geregistreerd |

### 2026-10-05
| Wijziging |
|--------|
| `scripts/djm` en `scripts/djm.pub` verwijderd — een OpenSSH private key (`djm-portaal`) en de publieke helft, die in de repo gecommit waren. Niets in de repo gebruikte ze. [`.gitignore`](.gitignore) sluit nu `id_*`, `*.pem`, `*.key` en `*.pub` uit. **De sleutel staat nog in de git-geschiedenis en moet als gelekt worden beschouwd: roteer hem op elke host die hem vertrouwt** |

### 2026-10-02 (5)
| Wijziging |
|-----------|
| Een live run van [`Revoke-SharePointUserAccess.ps1`](scripts/SharePoint/Revoke-SharePointUserAccess.ps1) meldde `Sites with access: 15` en `Grants found: 0` — zonder fouten. Het rechtenrapport noemde 30 toekenningen voor dezelfde gebruiker op dezelfde sites, dus de twee spraken elkaar tegen en de revoke-kant had ongelijk |
| **De roltoewijzingen werden van de verkeerde URL gelezen.** `Get-ScopeRoleAssignments` kreeg de scope-basis (`/_api/web`) en bevroeg die rechtstreeks in plaats van `/_api/web/roleassignments`. SharePoint antwoordde met het web-object, dat geen `value`-array heeft, dus de paging-helper vond niets om over te lopen en gaf een lege collectie terug. Er faalde niets; er werd simpelweg niets gevonden. De functie plakt `/roleassignments` er nu zelf achter, wat ook overeenkomt met waar de verwijder-URL op gebouwd is |
| **`\24384` is een alleen-lezen automatische variabele.** `\24384 = [int]\.PrincipalId` gooit `Cannot overwrite variable PID`. Het zat achter de URL-fout en kwam daardoor nooit bovendrijven, maar zou elke scope-evaluatie in een opgevangen uitzondering hebben veranderd. Hernoemd, en een controle loopt nu beide scripts na op toewijzingen aan alleen-lezen automatische variabelen |
| De algemene afdekking voor de stille helft toegevoegd: een collectie-endpoint antwoordt altijd met `value` (of `d.results`), ook als hij leeg is. Een antwoord zonder beide is dus de verkeerde URL en geen leeg resultaat. De paging-helper gooit nu in plaats van niets terug te geven, in beide scripts |
| Geverifieerd met 126 controles (6 nieuw) plus een reproductie op de vormen die die tenant werkelijk teruggaf: een directe `Beperkte toegang` wordt nu wél gevonden, net als deellinks, Entra-groepen waar de gebruiker in zit en `Everyone`, terwijl een andere persoon en een groep waar hij niet in zit niet matchen. **De gecorrigeerde leesactie is nog niet tegen een echte tenant geverifieerd** |

### 2026-10-02 (4)
| Wijziging |
|-----------|
| De twee SharePoint-toegangsscripts aan elkaar gekoppeld via de uitvoer van het rapport zelf. [`Revoke-SharePointUserAccess.ps1`](scripts/SharePoint/Revoke-SharePointUserAccess.ps1) kreeg `-FromReport`: het haalt de te bezoeken sites uit een run van [`Get-SharePointPermissionsReport.ps1`](scripts/Reporting/Get-SharePointPermissionsReport.ps1) in plaats van de tenant een tweede keer af te lopen. Het rapport beantwoordt wie waar bij kan, jij leest het en beslist, en de revoke werkt op precies datgene waar je naar keek — op een tenant waar een volledige sweep een kwartier duurt, is een gebruiker met toegang tot een handvol sites nu in seconden ingetrokken |
| Het leest bij voorkeur het site-access bestand van het rapport in plaats van de ruwe grant-lijst. In dat bestand is elke groep al naar personen herleid, dus een site wordt alleen bezocht als de gebruiker daadwerkelijk in de groep zit die toegang geeft. De eerste versie gebruikte de grant-lijst, die de groep noemt maar niet de leden — op een tenant waar de meeste sites via `Site Members` toegang geven betekende dat bijna elke site bezoeken, waarmee het hele nut verdween. Een test bewijst nu dat de voorkeursroute minder sites bezoekt dan de terugval |
| Het rapport bepaalt waar gekeken wordt, nooit wat er weg moet: elke genoemde site wordt alsnog live gelezen, dus een toekenning die er tussentijds al af was komt terug als `AlreadyGone` in plaats van als fout, en iets dat met de hand is verwijderd wordt niet teruggezet. Het omgekeerde wordt benoemd in plaats van aangenomen — alles wat ná het rapport is toegekend, en alles wat het rapport zelf niet kon lezen, staat in de samenvatting, en een rapport ouder dan een dag meldt dat |
| `-FromReport` accepteert de detail-CSV, een ander bestand uit dezelfde run, of de map; zonder `-TenantUrl` wordt de tenant ook uit het rapport gehaald, want een URL herhalen die al in het bestand staat is een manier om hem fout te typen |
| Geverifieerd met 120 controles (22 nieuw), waarvan 20 de echte functies tegen echte rapportbestanden op schijf draaien: de detail-CSV vinden vanuit een map, een ander bestand of de werkmap; de voorkeurs- en terugvalroute; een gast gevonden op zijn e-mail óf zijn tenant-UPN; regels van iemand anders genegeerd; een foutregel die geen site toevoegt; en een deelstring van een echte UPN die niets matcht. **Nog niet geverifieerd tegen een echte tenant** |

### 2026-10-02 (3)
| Wijziging |
|-----------|
| `-RemoveFromEntraGroups` kon altijd alleen handelen op de groepen die de eigen scan van die run had gevonden, en nergens stond dat. Een run op één site, een versmalde `-Scope`, uitgesloten OneDrive- of verborgen lijsten, of scopes die niet gelezen konden worden maken die lijst kleiner — en "alle groepen die toegang geven verwijderd" leest dan als volledig terwijl het dat niet is. Zo wordt een offboarding half afgetekend |
| De run bepaalt nu wat hij **niet** heeft gedekt en zegt dat twee keer: vóór er iets verwijderd wordt, en opnieuw in de samenvatting, met elke beperking erbij. Een groep die toegang geeft op een plek die nooit doorzocht is, wordt expliciet als ontbrekend genoemd |
| Expliciet vermeld, want het was een terechte vraag: het revoke-script draait zijn eigen scan. [`Get-SharePointPermissionsReport.ps1`](scripts/Reporting/Get-SharePointPermissionsReport.ps1) is geen voorwaarde — ontdekking, intrekken en de Entra-fase gebeuren in één run, in die volgorde |
| `$scanLimits` staat nu naast `$stats` in plaats van binnen de scan, zodat een run die vroeg afbreekt de samenvatting een lege lijst geeft in plaats van een niet-bestaande variabele |
| Geverifieerd met 83 controles (7 nieuw): elke beperking wordt verzameld, de waarschuwing verschijnt vóór de verwijderingen én aan het eind, en de lijst overleeft een vroege afbreking |

### 2026-10-02 (2)
| Wijziging |
|-----------|
| `-RemoveFromEntraGroups` toegevoegd aan [`scripts/SharePoint/Revoke-SharePointUserAccess.ps1`](scripts/SharePoint/Revoke-SharePointUserAccess.ps1), waarmee de tweede helft van een offboarding wordt afgemaakt in plaats van alleen gemeld. Tot nu toe haalde het script elke SharePoint-toekenning weg en zei daarna dat je de Entra-groepen zelf moest doen |
| **Alleen de groepen die deze run daadwerkelijk een roltoewijzing zag houden op een scope binnen bereik worden aangeraakt** — nooit elke groep waar de gebruiker in zit. Iemand die vertrekt zit vaak in vijftig groepen, en dat verbreden zou het verschil zijn tussen een toegang intrekken en iemand van de organisatie losknippen |
| Een Entra-groep is geen SharePoint-object: datzelfde lidmaatschap draagt vaak een Teams-team, een mailbox, licenties en app-toewijzingen die dit rapport niet ziet. De schakelaar staat standaard uit, de banner en de samenvatting zeggen wat hij raakt, en het menu-item staat standaard op nee |
| Vier gevallen worden gemeld in plaats van afgedwongen, omdat afdwingen zou falen of het verkeerde zou doen: een dynamische groep (lidmaatschap volgt een regel, er staat niets opgeslagen om te verwijderen), een groep gesynchroniseerd uit on-premises AD (alleen-lezen in de cloud), een lidmaatschap via een geneste groep (de gebruiker is geen direct lid, dus de knip moet bij de groep die hem écht bevat), en een gebruiker die niet in Entra gevonden kon worden |
| De schrijfpermissie volgt de schakelaar: `GroupMember.ReadWrite.All` wordt alleen gevraagd als `-RemoveFromEntraGroups` is meegegeven, zodat een rapportage-run niets bezit dat tenantbreed groepslidmaatschap kan wijzigen. Verwijderingen lopen door dezelfde trechter als elke andere wijziging, dus `-Apply`, `-WhatIf`, de bevestigingsvraag en de audit-CSV gedragen zich identiek |
| Geverifieerd met 76 controles (11 nieuw): de schakelaar bestaat en bepaalt de schrijfrol, de Entra-fase loopt over de groepen die toegang bleken te geven en nooit over `$userGroupIds`, alle vier de weigeringen zijn aanwezig, de verwijdering loopt door de trechter, en de scope-voor-scope pas registreert een Entra-toekenning nog steeds alleen in plaats van erop te handelen |

### 2026-10-02
| Wijziging |
|--------|
| [`scripts/RDS/Invoke-FSLogixShrink.ps1`](scripts/RDS/Invoke-FSLogixShrink.ps1) toegevoegd: dynamische FSLogix-profiel-/ODFC-VHDX-bestanden groeien maar geven nooit ruimte terug, en het verkleinen gebeurde met de hand vanuit geplakte commando's die downloadden wat er op dat moment op de master-branch van Invoke-FslShrinkDisk stond, het log naar een `C:\Temp` schreven die misschien niet bestaat (de `Export-Csv` faalt dan), en de share van één klant noemden. Het script downloadt Invoke-FslShrinkDisk op een vastgezette commit (`bfe0504`, 2025-06-19) en weigert het tenzij de SHA-256 klopt, toont elke container op de share met de grootste eerst (`-ReportOnly`), verkleint met dezelfde standaarden (≥ 5 GB, ≥ 10% vrij, 4 tegelijk), maakt de logmap aan, en vat teruggewonnen GB samen plus de schijven die niet verwerkt konden worden — meestal gekoppeld omdat de gebruiker is aangemeld |
| Op GitHub gezocht naar iets beters: Invoke-FslShrinkDisk wordt nog onderhouden door het FSLogix-team en blijft het gereedschap; de forks en ShrinkVHD doen hetzelfde met minder erachter. De echte verbetering is de eigen VHD Disk Compaction van FSLogix bij elke afmelding (2210 en later, standaard aan), dus `-CheckHost` vertelt of die op een host kan draaien: versie, `VHDCompactDisk`, `defragsvc` niet Disabled, dynamische schijven. Slaagt die, dan haalt een handmatige verkleining alleen nog in |
| Menu-item `K` (FSLogix-Shrink) toegevoegd, en [`Get-FSlogix-errors.ps1`](scripts/RDS/Get-FSlogix-errors.ps1) aan de RDS-categorie en de structuurboom van de root-readme, waar het ontbrak |
| Geverifieerd in Windows PowerShell 5.1 op een werkstation: de download van de vastgezette commit en de hashcontrole, de tweede run die die hergebruikt, een aangepaste kopie geweigerd, `-ReportOnly` op een testmap met twee VHDX-bestanden (6 GB en 1 GB, plus een niet-VHD-bestand overgeslagen), `-CheckHost` die meldt dat FSLogix niet is geïnstalleerd (exit 1), en de CSV-samenvatting op een voorbeeldlog (4,75 GB teruggewonnen, een gekoppelde schijf genoemd, exit 1). Het echte verkleinen is niet tegen een share gedraaid — dat vraagt een verhoogde sessie op een host met toegang tot de profielshare |

### 2026-10-01 (4)
| Wijziging |
|--------|
| Voor een pakket dat blijft falen terwijl de juiste build geprovisiond is, beantwoordt [`Repair-AppxPackageStore.ps1`](scripts/Device/Repair-AppxPackageStore.ps1) nu de vraag die bepaalt of het ertoe doet: heeft elke aangemelde gebruiker de app? lem-avd-4 had Outlook 915 geprovisiond en FSLogix logde die middag nog steeds `Deployment Register ... from:  (AppxManifest.xml) failed with error 0x80070490` — FSLogix die registreert met een leeg pad. Of gebruikers zonder Outlook zaten of dat alleen het log vol liep, viel uit de fout niet af te lezen |
| De run vergelijkt de geladen gebruikershives met de gebruikers voor wie het pakket geregistreerd (Installed) is, en noemt de nieuwste build die elk heeft. Iedereen gedekt: de fouten zijn de eigen herhaalpoging van FSLogix, de run zegt dat, wijst op `InstallAppxPackages = 0` als de gedocumenteerde manier van Microsoft om het stil te zetten zonder het te veranderen, en eindigt met 0. Mist iemand de app: die wordt genoemd en de run faalt |
| End-to-end geverifieerd in Windows PowerShell 5.1 met nagebootste AppX-status: lem-avd-4 met Outlook geregistreerd voor de aangemelde gebruiker → "all 1 signed-in user(s) have it (1.2026.915.300)", exit 0; lem-avd-5 met de app geregistreerd voor iemand anders → de gebruiker wordt genoemd, exit 2; een lege host → exit 0. Nog niet op de hosts gedraaid |

### 2026-10-01 (3)
| Wijziging |
|--------|
| [`Repair-AppxPackageStore.ps1`](scripts/Device/Repair-AppxPackageStore.ps1) brak de eerste live poolrun af met `The property 'Name' cannot be found on this object` (lem-avd-4). `@($exactTargets.Name)` gooit onder `Set-StrictMode` in Windows PowerShell 5.1 een fout als de lijst leeg is — en dat is hij op een host die al de nieuwste build heeft. Nu opgebouwd vanuit de items zelf |
| Gevonden door de end-to-endrun die er eerder al had moeten zijn: met `-Name teams,outlook -Provision` draaiden de installers van Microsoft ook voor pakketten die al geprovisiond waren, en die leveren een oudere laatst bekende goede build — Outlook 818 over een geprovisionde 915, een downgrade. De installers draaien nu alleen voor een pakket dat helemaal niet geprovisiond is; nieuwere builds komen via de route voor de exacte build / `-Latest` |
| Geverifieerd door het **hele** script te draaien in Windows PowerShell 5.1 met de AppX-cmdlets, eventlogs, downloads en handtekeningen nagebootst, in het scenario van lem-avd-4 (915 geprovisiond, FSLogix faalt op 902/915), dat van lem-avd-5 (profielen vragen 922) en een lege host, met `-Name teams,outlook -Latest -Provision -RemoveOld` en met `-CheckOnly`: geen afbreking, geen installer over een geprovisiond pakket, 922 exact geprovisiond in het lem-avd-5-scenario, exitcodes 0/1/2 zoals verwacht. Nog niet opnieuw op de hosts gedraaid |

### 2026-10-01 (2)
| Wijziging |
|--------|
| `Repair-AppxPackageStore.ps1 -RemoveOld` verwijdert elke verwijzing die een host nog heeft naar een oudere build van de genoemde pakketten, nadat de nieuwste is geprovisiond: oudere geprovisionde kopieën, oudere builds die voor een gebruiker zijn geregistreerd (voor alle gebruikers, per gebruiker waar dat weigert), en wat `AppxAllUserStore` er nog van onthoudt in gebruikers-, end-of-life-, deferred-removal- en machinevermeldingen — elke sleutel eerst geback-upt naar `.reg`. Op de host die bleef falen stond Outlook 818 nog geprovisiond naast 915 en was 902 nog geregistreerd, waardoor oudere builds binnen bereik van een aanmelding bleven |
| Bewust begrensd: alleen pakketten die één voor één genoemd zijn (`-Name teams,outlook`; genegeerd bij een wildcard), en helemaal niets als de build die blijft niet geprovisiond is, zodat geen gebruiker zonder de app komt te zitten. De mappen in `WindowsApps` laat het aan Windows over, dat ze beheert en verwijdert zodra niets er nog naar verwijst, en de lijst in elke profielcontainer aan FSLogix, dat die bij de volgende afmelding herschrijft — beide worden gemeld. Menu `R` vraagt ernaar na het provisionen, samen met `-Latest` |
| Geverifieerd in PowerShell 5.1 met de cmdlets nagebootst en een kladversie van `AppxAllUserStore`: met 915 als blijvende build werden de geprovisionde 818, de geregistreerde 902 en de drie storevermeldingen voor 902/818 verwijderd (drie `.reg`-back-ups), bleef 915 overal staan en werden de twee oude `WindowsApps`-mappen benoemd; zonder geprovisionde build werd niets verwijderd. Niet op een sessiehost gedraaid |

### 2026-10-01
| Wijziging |
|--------|
| `Repair-AppxPackageStore.ps1 -Latest` provisiont de nieuwste Teams-/Outlook-build die er is, niet alleen de build waarop FSLogix faalde. Teams komt van de configuratieservice van Microsoft, de feed die de client zelf gebruikt (vandaag 26246, met de MSIX-link). Voor Outlook bestaat zo'n feed niet — de Store-catalogus meldde 1.2026.818.0 terwijl 915.300 al op het CDN en in de profielen van gebruikers stond — dus wordt de nieuwste build gebruikt die aantoonbaar bestaat (gevraagd door FSLogix, geregistreerd voor een gebruiker op de host, of aanwezig in `WindowsApps`), en de run zegt welke bron hij gebruikte |
| De run zegt niet langer "Nothing to repair" als een pakket blijft falen terwijl de juiste build is geprovisiond. Een live run na de fix voor de exacte build toonde Outlook 1.2026.915.300 geprovisiond, FSLogix 26.01, profielen die om 902 en 915 vragen — en FSLogix die die middag nog steeds faalde, plus 55× `0x80073CF9`. Stap 1b zegt nu dat het geen versieverschil is (waar hij eerder gokte op "een oude opgeslagen versie die bij de volgende afmelding verdwijnt"), de run eindigt met 1, en stap 1c toont het bewijs: de nieuwste AppX-deploymentfout met de specifieke fouttekst van Windows en de bijbehorende `Get-AppPackageLog -ActivityID`, en de regels over het pakket in het profiellog van FSLogix |
| Geverifieerd in PowerShell 5.1: `-Latest` tegen de **echte** Teams-configuratieservice (26246 gevonden als nieuwer dan een geprovisionde 26225, met de juiste MSIX-URL) en met Outlook afgeleid van wat gezien is (915 boven 818); het bewijs tegen het **echte** AppX-log van deze machine, dat de specifieke fouttekst en een ActivityId toonde. Nog niet op de sessiehosts gedraaid |

### 2026-09-30 (12)
| Wijziging |
|-----------|
| `Request_UnsupportedQuery: Unsupported or invalid query filter clause specified for property appId` bij het opstarten opgelost, veroorzaakt door de vorige commit. Door de rollenlijst uit het gedeelde blok te halen naar `\` kwam die **bóven** de app-id-constanten te staan waaruit hij wordt opgebouwd, dus was elke `ResourceAppId` leeg en werd het filter `appId eq ` |
| De constanten staan nu in elk script boven de rollenlijst in plaats van in het gedeelde blok — daar horen ze als de rollenlijst ze gebruikt |
| Een variabele die vóór haar toewijzing wordt gebruikt vangt geen parser, dus de test controleert de volgorde nu rechtstreeks: de app-ids moeten vóór de rollenlijst staan, en de rollenlijst vóór het gedeelde blok. Ook bewezen door de proloog van elk script uit te voeren en te bevestigen dat elke rol naar een echte GUID verwijst |

### 2026-09-30 (11)
| Wijziging |
|-----------|
| [`scripts/SharePoint/Revoke-SharePointUserAccess.ps1`](scripts/SharePoint/Revoke-SharePointUserAccess.ps1) meldde een bestaand, actief account als `Not found in Entra ID`. De tijdelijke app kreeg nooit Graph `User.Read.All` — `GroupMember.Read.All` geeft geen toegang tot een willekeurig gebruikersobject — dus `GET /users/{upn}` gaf `403`, en de catch las dat als "gebruiker bestaat niet" |
| Dezelfde fout als eerder, op een nieuwe plek: geweigerd worden is een ander feit dan er niet zijn, en maar één daarvan mag je laten passeren. Het script stopt nu en noemt de ontbrekende permissie. Dat gaat verder dan een verkeerde melding — zonder de gebruiker opgelost worden de Entra-groepen die óók toegang geven nooit opgesomd, en juist die lijst is de helft van het rapport die zegt wat dit script **niet** kan intrekken |
| `User.Read.All` toegevoegd aan de rollen die het revoke-script vraagt. Om het rapport op least privilege te houden staat de rollenlijst niet meer hardgecodeerd in het gedeelde blok: elk script zet `$RequiredAppRoles` ervóór, en de tokenrol-controle valideert wat dát script heeft gevraagd in plaats van een vast paar. Het rapport vraagt nog steeds geen `User.Read.All`, want dat breidt groepen uit en leest nooit een gebruikersobject |
| Geverifieerd met 63 controles (10 nieuw): het revoke-script vraagt `User.Read.All` en het rapport niet, beide vragen nog steeds de drie gedeelde rollen, de tokencontrole volgt de lijst per script, een `403` bij de lookup is fataal en noemt de permissie, en een echte afwezigheid waarschuwt nog steeds alleen |

### 2026-09-30 (10)
| Wijziging |
|-----------|
| Een tenantbrede run van [`scripts/Reporting/Get-SharePointPermissionsReport.ps1`](scripts/Reporting/Get-SharePointPermissionsReport.ps1) liet zien dat de veldselectie-ladder op elke site hetzelfde opnieuw ontdekte: drie systeemlijsten (`Galerie van thema''s`, `Galerie met basispagina''s`, `Bibliotheek met onderhoudslogboeken`) weigerden dezelfde velden op alle 131 sites, telkens goed voor een verspilde round trip en een logregel |
| Welke velden een lijst accepteert is een eigenschap van het **template**, niet van de site. De uitkomst wordt nu één keer per template geleerd en hergebruikt. Een simulatie van het waargenomen patroon over 131 sites komt uit op de helft van de round trips (1048 naar 528), waarbij elk template nog steeds precies op de trede landt die het accepteert — er gaat dus geen veld verloren aan de snelkoppeling |
| De log meldt het één keer per template in plaats van één keer per site — ook de `[SKIP]` voor de User Information List, die op alle 131 sites verscheen. Zo''n 350 herhaalde regels minder, precies wat de rest onzichtbaar maakte |
| Geverifieerd door de ladder over 131 sites te simuleren met en zonder geheugen: minder calls, identieke uitkomst per template, en een template dat niets accepteert stopt nog steeds in plaats van te blijven draaien |

### 2026-09-30 (9)
| Wijziging |
|-----------|
| [`scripts/Reporting/Get-SharePointPermissionsReport.ps1`](scripts/Reporting/Get-SharePointPermissionsReport.ps1) faalde op **elke** site met `Cannot validate argument on parameter 'Kind'. The argument "A" does not belong to the set "U,G"`. Het toevoegen van de geconsolideerde toegangsweergave leerde het checkpoint een derde sleutelsoort (`A`) te *lezen*, maar de `ValidateSet` van de functie die er een *schrijft* is nooit meegegroeid — de eerste web gooide een fout en alle 131 sites meldden een mislukking |
| Ontstaan samen met het tabblad `Toegang` en niet opgemerkt omdat de testsuite van het rapport in een sessie-scratchpad stond die tussen sessies is geleegd — precies de prijs die daar destijds voor is benoemd |
| Er is een controle op de hele klasse toegevoegd in plaats van op dit ene geval: elke geschreven soort moet in de `ValidateSet` staan **én** door de resume-switch worden teruggelezen, en elke toegestane soort moet daadwerkelijk gebruikt worden. Bewezen dat hij afgaat door hem op beide kapotte varianten te draaien — de soort die niet in de set staat, en een soort die wel geschreven maar nooit gelezen wordt, wat geen fout geeft maar stilzwijgend de hervat-status verliest |
| Er is geen data verloren. De mislukte webs schreven foutregels mét hun `UnitKey`, en de supersede-logica laat die vallen zodra de web wél slaagt, dus een gewone her-run ruimt zichzelf op |


### 2026-09-30 (8)
| Wijziging |
|--------|
| Hardeningronde op [`scripts/SharePoint/Revoke-SharePointUserAccess.ps1`](scripts/SharePoint/Revoke-SharePointUserAccess.ps1), gestuurd door de code te lezen op de faalwijzen die een destructief script heeft in plaats van die van een rapport. Drie ervan waren echt |
| **Het matchen van een gast had de verkeerde persoon kunnen intrekken.** De fallback-lookup vergeleek met `-like "*needle*"`, en `an@contoso.com` is een substring van `jan@contoso.com`. Vervangen door een exacte vergelijking met de UPN, het mailadres, het claim-achtervoegsel en een correct gedecodeerde gastlogin (`jan_partner.com#ext#@tenant` terug naar `jan@partner.com`, gesplitst op de laatste underscore zodat het lokale deel er zelf een mag bevatten). Wanneer twee verschillende accounts op hetzelfde adres antwoorden, blijft de site onaangeroerd en stopt de run met beide bij naam te noemen — kiezen is aan de operator, niet aan het script |
| **De audit-CSV werd één keer geschreven, aan het einde.** Een run die tweehonderd dingen had ingetrokken en daarna crashte, zou geen enkel spoor hebben achtergelaten van wat hij had verwijderd, en dat is het enige wat een script als dit nooit mag doen. Rijen worden nu toegevoegd op het moment dat het gebeurt, via de gedeelde helper die een vergrendeld bestand opnieuw probeert en de run stopt in plaats van een rij te laten vallen |
| **Een `404` bij een verwijdering telde als fout.** Het betekent dat de toekenning al weg is, wat bij een tweede ronde de normale uitkomst is — een schone herhaling zou fouten hebben gerapporteerd. Wordt nu vastgelegd als `AlreadyGone` |
| Een mislukte verwijdering van een sitecollectiebeheerder is nu luid en telt als fout: die rol reikt tot elk bereik in de site, dus elke andere verwijdering daar is cosmetisch zolang hij blijft staan. De samenvatting zegt dat expliciet in plaats van als een succes te lezen |
| `-WhatIf` neemt nu dezelfde tak als een proefdraai, dus legt het `WouldRevoke` vast in plaats van `Skipped`, wat suggereerde dat iemand een prompt had afgewezen |
| [`Test-SharePointAccessScripts.ps1`](scripts/SharePoint/Test-SharePointAccessScripts.ps1) groeide van 27 naar 50 controles: het decoderen van gastlogins inclusief een lokaal deel met underscore, exacte matching tegen de bijna-treffers die een substringtest zou hebben geaccepteerd (korter, langer, domein met achtervoegsel, de gast van een andere tenant, leeg), de audit-CSV die halverwege de run bestaat en elke rij bevat, en een 404 die als al verdwenen wordt gelezen. **Nog steeds niet geverifieerd op een live tenant** |

### 2026-09-30 (7)
| Wijziging |
|--------|
| Een dode `-Restart`-parameter verwijderd uit [`scripts/SharePoint/Revoke-SharePointUserAccess.ps1`](scripts/SharePoint/Revoke-SharePointUserAccess.ps1). Hij was gedeclareerd en de help beloofde dat hij `discard any existing checkpoint and start over instead of resuming` zou doen - maar het script heeft geen checkpoint en geen hervatting, dus de switch deed niets en de help beschreef gedrag dat niet bestaat. Gevonden door het parameterblok te vergelijken met de comment-based help en de mapreadme in plaats van aan te nemen dat ze overeenkwamen |
| Vervangen door een `.NOTES`-regel die uitlegt waarom er bewust geen hervatting is: intrekken is idempotent, dus een tweede run vindt alleen wat de eerste niet heeft verwijderd. Opnieuw draaien na een onderbreking is zowel het herstel als de verificatie, en veiliger dan een half toegepaste destructieve operatie hervatten vanaf een opgeslagen positie |
| Geverifieerd dat alle 17 resterende parameters in de comment-based help en de mapreadme staan, dat `Get-Help` `-Restart` niet meer noemt, en dat de 27 controles in [`Test-SharePointAccessScripts.ps1`](scripts/SharePoint/Test-SharePointAccessScripts.ps1) nog steeds slagen |

### 2026-09-30 (6)
| Wijziging |
|--------|
| Nieuw [`scripts/SharePoint/Trace-SharePointFile.ps1`](scripts/SharePoint/Trace-SharePointFile.ps1): zoekt uit waar een OneDrive- of SharePoint-bestand gebleven is — hernoemd, verplaatst, gekopieerd, verwijderd, teruggezet — door wie en wanneer, uit het Unified Audit Log. Voordien was dat met de hand door de auditzoekfunctie van Purview klikken, waar een keten van hernoemingen of een hernoemde bovenliggende map makkelijk gemist wordt |
| Het spoor wordt gevolgd via het item-ID en via het pad waarnaar een bestand hernoemd of verplaatst werd, zodat `A → B → C` eindigt bij C. Hernoemingen, verplaatsingen en verwijderingen van mappen worden afgespeeld op het pad van het bestand, omdat SharePoint daarvoor geen record per bestand schrijft |
| Tijden staan in Brusselse tijd (`Europe/Brussels`, met de UTC-offset, zomer-/wintertijd inbegrepen) en de periode wordt opgegeven als Brusselse kloktijd in notatie met de dag eerst; een einddatum zonder tijd neemt de hele dag mee |
| Robuustheid: de periode wordt per dag gelezen, een stuk met meer dan 50.000 records wordt gesplitst (tot 15 minuten), een mislukte of inconsistente zoekopdracht (`ResultIndex -1`) wordt met oplopende wachttijd opnieuw geprobeerd, en dubbele records worden weggelaten. [`menu.ps1`](menu.ps1) heeft het onder toets `O` |
| Geverifieerd: syntaxcontrole; draait in PowerShell 7 en Windows PowerShell 5.1 tegen een **gesimuleerde** `Search-UnifiedAuditLog` — keten van hernoemingen, kopie gemeld maar niet gevolgd, hernoemde en naar de prullenbak verplaatste map afgespeeld op het bestand, oude URL en deellink `/:w:/r/`, `-SiteUrl` die een naburige site met hetzelfde voorvoegsel niet meeneemt, de overgang naar zomertijd op 29 maart 2026 (+01:00 → +02:00), en het splitsen bij 50.000 records. **Nog niet gedraaid tegen een echte tenant**; de indeling van de auditvelden (`SourceRelativeUrl`, `DestinationFileName`, `ListItemUniqueId`) volgt het gedocumenteerde schema van Microsoft |

### 2026-09-30 (5)
| Wijziging |
|--------|
| De documentatie houdt zichzelf nu actueel. [`.claude/hooks/sync-docs.ps1`](.claude/hooks/sync-docs.ps1) genereert [`scripts/INDEX.md`](scripts/INDEX.md) en de readme-headers opnieuw en draait de linkcontrole; hij wordt aangeroepen door een git pre-commit hook ([`.githooks/pre-commit`](.githooks/pre-commit), voor wijzigingen met de hand) en door Claude Code-hooks in [`.claude/settings.json`](.claude/settings.json) (na elke wijziging, op de achtergrond). Voorheen moest je aan alle drie denken — en [`INDEX.md`](scripts/INDEX.md) liep al twee scripts achter |
| Voordat Claude klaar is, controleert een Stop-hook of een wijziging aan een Engelse readme ook in het Nederlands en Frans is gedaan, en of bij een gewijzigd script de readme van de map is aangepast; de git-hook waarschuwt voor het eerste, omdat een hook niet kan vertalen. Een kapotte link stopt de commit |
| Geverifieerd: elke modus gedraaid op deze repository — een schone wijziging blijft stil, een ingevoegde kapotte link geeft exitcode 2 met bestand en doel, een onvertaalde readme en een ongedocumenteerd script blokkeren Stop elk één keer (en geen tweede keer), en de Claude-hook is na een wijziging zien afgaan. De pre-commit hook draaide op deze commit |

### 2026-09-30 (4)
| Wijziging |
|--------|
| Elke readme bestaat nu in drie talen: [`readme.md`](readme.md) (Engels, nog steeds de hoofdversie), [`readme.nl.md`](readme.nl.md) (Nederlands) en [`readme.fr.md`](readme.fr.md) (Frans) — 66 mappen, de hoofd-readme inclusief de volledige Versiegeschiedenis. De taalwissel bovenaan elke pagina gaat naar dezelfde pagina in de andere taal, en het kruimelpad blijft binnen de taal die je leest |
| Koppen die een scriptnaam zijn (`### Set-UserManager.ps1`) worden niet vertaald, zodat elk `#…ps1`-anker in alle drie de talen gelijk is; andere koppen wel, met hun links binnen de pagina aangepast. Parameternamen, commando's, paden en de letterlijke teksten die een script toont of wegschrijft (Nederlandse Excel-tabnamen, foutmeldingen) blijven in elke taal zoals ze zijn |
| `Reporting/readme.md` en een deel van `SharePoint/readme.md` waren Nederlands in een Engelse set; die zijn eerst Engels gemaakt, en de Nederlandse versies houden de oorspronkelijke formulering aan |
| Het wachtwoord van de lokale admin dat in platte tekst in [`scripts/Deployment/readme.md`](scripts/Deployment/readme.md) en in deze Versiegeschiedenis staat, is **niet** meegekopieerd naar de Nederlandse en Franse versies; daar staat het als weggelaten |
| [`.claude/CLAUDE.md`](.claude/CLAUDE.md) eist nu dat een wijziging aan een readme in alle drie de talen wordt gedaan, gevolgd door [`Update-ReadmeHeader.ps1`](scripts/Startup/Update-ReadmeHeader.ps1) |
| Geverifieerd met [`Test-MarkdownLinks.ps1`](scripts/Startup/Test-MarkdownLinks.ps1): 204 markdownbestanden, elke interne link werkt; `Update-ReadmeHeader.ps1 -Check` meldt elke header actueel. De vertalingen zijn gecontroleerd op structuur (secties, tabellen, regelaantallen tegen het Engels), niet regel voor regel nagelezen door een moedertaalspreker |

### 2026-09-30 (3)
| Wijziging |
|--------|
| Nieuw [`scripts/Startup/Update-ReadmeHeader.ps1`](scripts/Startup/Update-ReadmeHeader.ps1) schrijft de twee regels bovenaan elke readme: een taalwissel (`English · Nederlands · Français`) en het kruimelpad terug omhoog, waarin elk niveau naar zijn readme in de huidige taal linkt. Met de hand bijgehouden zijn juist die relatieve paden wat breekt als een map verhuist; gegenereerd uit de map waarin een readme staat, kan dat niet. `-Check` stopt met exitcode 1 bij een verouderde header of een ontbrekende taalversie |
| [`scripts/INDEX.md`](scripts/INDEX.md) opnieuw gegenereerd: naast het nieuwe script staan er nu ook [`Revoke-SharePointUserAccess.ps1`](scripts/SharePoint/Revoke-SharePointUserAccess.ps1) en [`Test-SharePointAccessScripts.ps1`](scripts/SharePoint/Test-SharePointAccessScripts.ps1) in, die waren toegevoegd zonder [`Update-ScriptIndex.ps1`](scripts/Startup/Update-ScriptIndex.ps1) opnieuw te draaien |
| Geverifieerd: syntaxcontrole schoon; gedraaid in PowerShell 7 en een `-Check`-run in Windows PowerShell 5.1 op deze repository — 66 mappen, 198 readmes, daarna elke header actueel |

### 2026-09-30 (2)
| Wijziging |
|--------|
| Elke readme begint nu met een breadcrumb (`M365-Scripts › scripts › Intune › Desktop`) die elk niveau terug naar boven linkt. Voorheen hadden 40 van de 66 mapreadmes geen weg terug naar hun bovenliggende map, behalve de terugknop van de browser |
| De root-readme opent met een `## Folders`-tabel die naar elke workloadmap linkt, zodat je de repository vanaf de voorpagina naar beneden kunt doorbladeren in plaats van alleen via [`scripts/readme.md`](scripts/readme.md) |
| Submappen staan overal onder een `## Folders`-kop. [`Device/`](scripts/Device/readme.nl.md), [`Network/`](scripts/Network/readme.nl.md), [`Reporting/`](scripts/Reporting/readme.nl.md) en [`SharePoint/`](scripts/SharePoint/readme.nl.md) mengden ze in de Scripts-tabel, [`Intune/Desktop/`](scripts/Intune/Desktop/readme.nl.md) en [`Custom Scripts/Intune/Desktop/`](scripts/Custom%20Scripts/Intune/Desktop/readme.nl.md) gebruikten een `Contents`-tabel, [`TenantOnboarding/`](scripts/TenantOnboarding/readme.nl.md) zei `Subfolders` en [`LegacyUtilities/`](scripts/LegacyUtilities/readme.nl.md) had helemaal geen kop |
| Geverifieerd met [`Test-MarkdownLinks.ps1`](scripts/Startup/Test-MarkdownLinks.ps1): 1.072 interne links in 72 markdownbestanden worden correct opgelost. Alleen documentatie; geen script gewijzigd |

### 2026-09-29 (11)
| Wijziging |
|--------|
| [`Repair-AppxPackageStore.ps1`](scripts/Device/Repair-AppxPackageStore.ps1) provisiont de **exacte** Teams-/Outlook-build waarop FSLogix faalt. Een productiehost liet Outlook in een week 196× falen — 186× `0x80070490` — voor 1.2026.902 en 915, terwijl de host 818 provisionde en de bestanden van beide gevraagde builds op schijf stonden. Het eerdere oordeel ("met een actuele FSLogix is het verschil onschadelijk, geen actie nodig") was fout, en dat gold ook voor het najagen ervan met de installers, die alleen een oudere last-known-good build leveren |
| De MSIX voor één exacte build staat op Microsofts CDN op de geversioneerde URL die de manifests van winget gebruiken (`res.cdn.office.net/.../v2/<version>/Microsoft.OutlookForWindows_x64.msix`, `teamsinstaller.public.onecdn.static.microsoft/production-windows-x64/<version>/MSTeams-x64.msix`) — gecontroleerd dat die antwoordt voor Outlook 812/818/902/915 en Teams 26198/26225/26246. `-Provision` neemt nu de nieuwste build waarop FSLogix faalde, downloadt die, controleert de Microsoft-handtekening, provisiont hem en leest de geprovisionde versie terug; de installer wordt voor dat pakket overgeslagen |
| Foutcodes worden gedecodeerd met Windows' eigen melding voor elke Win32-code in plaats van een kort, handgeschreven lijstje, één code per regel: `0x80073D19` bleek "An error occurred because a user was logged off" te zijn — onschadelijk — en wordt nu ook zo gelabeld |
| Geverifieerd in PowerShell 5.1: het scenario van die host (FSLogix vraagt 902 en 915, host op 818) levert 915 met de juiste URL op, een **echte** download van die MSIX van 32 MB met een geldige Microsoft-handtekening, de geprovisionde versie teruggelezen (met `Add-AppxProvisionedPackage` gemockt), en geen doel meer zodra de host 915 heeft; eerdere scenario's ongewijzigd. **Niet op de host zelf uitgevoerd** |

### 2026-09-29 (10)
| Wijziging |
|--------|
| `Repair-AppxPackageStore.ps1 -Copilot -Provision` installeert nu de **nieuwe**, verenigde Microsoft Copilot-app in plaats van de oude Microsoft 365 Copilot-app. De installer die in (9) is toegevoegd levert het oude AppX-pakket, dat de unificatie daarna alsnog moet overzetten; de nieuwe app wordt machinebreed geïnstalleerd door Edge Update. De gedocumenteerde weg wordt gebruikt: `Install{C50565E9-...}` = 5 (Force Installs), `UpdaterExperimentationAndConfigurationServiceControl` = 1 (wat Force Installs vereist) en `CopilotUnificationAllowed{...}` = 1 onder `HKLM\SOFTWARE\Policies\Microsoft\EdgeUpdate`, geschreven na een `.reg`-back-up van die sleutel; daarna wordt de machinetaak van Edge Update gestart en wacht de run tot 10 minuten op de app onder `EdgeUpdate\Clients`. Verschijnt hij niet, dan is de oude installer de fallback. `Install` = 0 wordt nooit overschreven. Diagnose en verificatie tellen Copilot nu pas als aanwezig wanneer de nieuwe app er is |
| `-Name` begrijpt `teams`, `outlook` en `copilot`, dus de nieuwe Outlook en de nieuwe Copilot-app op de pool wordt `-ComputerName lem-avd-4,lem-avd-5,lem-avd-6 -Name outlook,copilot -Provision`. Het menu (`R`) accepteert dezelfde woorden |
| Gevonden tijdens het testen, opgelost: onder Windows PowerShell 5.1 met `ErrorActionPreference = Stop` is `reg.exe` dat naar stderr schrijft een afbrekende fout, dus één mislukte `.reg`-back-up zou de hele run hebben beëindigd in plaats van die sleutel met rust te laten. De back-up accepteert nu ook `HKLM:`/`HKCU:`-paden |
| Geverifieerd in PowerShell 5.1 en 7: de verkorte namen (vijf combinaties), de Edge Update-installatie tegen een gemockte policysleutel en taak — waarden geschreven, back-up gemaakt, het "verschijnen" van de app wordt opgepikt — en `Install` = 0 onaangeroerd gelaten; het eerdere store-scenario ongewijzigd. **Niet op een sessiehost uitgevoerd**: of Edge Update de app daar binnen de 10 minuten installeert, is niet getest |

### 2026-09-29 (9)
| Wijziging |
|--------|
| `Repair-AppxPackageStore.ps1 -Copilot` diagnosticeert en herstelt Copilot. Stap 1d rapporteert de Microsoft 365 Copilot-app (`Microsoft.MicrosoftOfficeHub`) en de Windows Copilot-app (`Microsoft.Copilot`) als geregistreerd en geprovisiond, de verenigde Microsoft Copilot-app die Edge Update sinds de unificatie van september 2026 installeert (gelezen uit `EdgeUpdate\Clients\{C50565E9-...}`), de Edge Update-versie tegenover de 1.3.253.25 die nodig is, en elke policy die Copilot tegenhoudt — `Install` / `Uninstall` / `Update{C50565E9-...}` onder `Policies\Microsoft\EdgeUpdate` (waarbij Force Installs, zoals gedocumenteerd, Uninstall overschrijft), de pauze op de unificatie, en Windows' `WindowsCopilot`- / `WindowsAI`-policy's machinebreed en per aangemelde gebruiker. Policy's worden met pad en waarde gerapporteerd en laten de run falen, maar worden nooit gewijzigd: ze komen uit GPO of Intune |
| Met `-Provision` wordt Copilot voor alle gebruikers geïnstalleerd met Microsofts gedocumenteerde `M365CopilotDesktopInstaller.exe --quiet --start -p` van `go.microsoft.com/fwlink/?linkid=2325486` — vandaag gecontroleerd dat die een door Microsoft ondertekende `xpdBootstrapper` 16.0.19305 levert — en geaccepteerd wanneer óf het AppX-pakket geprovisiond is óf de verenigde app onder Edge Update verschijnt. `-Copilot` neemt ook de Deprovisioned-markeringen van beide pakketten mee, en dat is precies wat een debloat-tool achterlaat. winget heeft er alleen een `.exe` voor, dus `-UseWinget` valt terug op de installer. De pooltabel kreeg een Copilot-kolom; het menu (`R`) accepteert `copilot` als antwoord voor het pakket |
| Het vorige item hernummerd naar (8): dat en het SharePoint-item hieronder waren dezelfde middag allebei als (7) gecommit |
| Geverifieerd in PowerShell 5.1 en 7: stap 1d tegen het echte register en de echte pakketten van deze machine, en tegen gemockte Edge Update-policy's (Uninstall alleen laat de run falen, Uninstall met Force Installs niet); de pooltabel van de orchestrator met de nieuwe kolom; de download van de installer en de handtekening ervan. **Niet op een sessiehost uitgevoerd**: het provisionen via `-p` van de installer en het daarna verschijnen van de verenigde app zijn niet getest |

### 2026-09-29 (8)
| Wijziging |
|--------|
| [`Repair-AppxPackageStore.ps1`](scripts/Device/Repair-AppxPackageStore.ps1) draait over een hele pool met `-ComputerName lem-avd-4,lem-avd-5,lem-avd-6` (optioneel `-Credential`): het kopieert zichzelf via PowerShell remoting naar `C:\IT\AppxRepair` op elke host, draait daar met dezelfde parameters — de eigen uitvoer van de host streamt terug — en eindigt met één tabel over de hele pool (exitcode, FSLogix-build, geprovisionde Teams / Outlook) die elk verschil tussen hosts benoemt. Een reparatie wordt eenmaal voor de hele pool bevestigd, omdat een remote sessie een bevestigingsprompt niet betrouwbaar kan beantwoorden. Opgenomen in het menu (toets `R` vraagt om de hosts) |
| Het advies van de verificatiestap was fout. Na een live `-Provision`-run zei het dat Teams (26225) en Outlook (1.2026.818) "still older than the 26246 / 902 profiles ask for - bring the other hosts to the same build" waren. Maar geen enkele host loopt voor: beide apps werken zichzelf per gebruiker bij, en Microsofts installers provisionen een last-known-good build die daarachter ligt, dus het profiel loopt altijd voor op elke host en een nieuwere build provisionen houdt alleen stand tot de volgende update. Wat bepaalt of het pijn doet is FSLogix: vanaf 2210 HF4 (Teams) / 25.06 (Outlook) registreert het op family name en is het verschil onschadelijk (nu als OK gerapporteerd, exitcode 0); op een oudere build is het advies om FSLogix bij te werken. Zo'n verschil telt niet langer als iets om te provisionen |
| Een transcript dat niet wil starten — zoals in sommige remote- en RMM-sessies — breekt de reparatie niet meer af; het is een waarschuwing |
| Geverifieerd in PowerShell 5.1 en 7: de orchestrator tegen twee onbereikbare hosts (elk benoemd met zijn WinRM-fout, de pooltabel, exitcode 1), en het versieverschil met een gemockte FSLogix boven en onder het minimum. **Niet tegen echte sessiehosts uitgevoerd**: van hieruit geen WinRM naar lem-avd-4/5/6, dus het kopiëren, de remote run en de pooltabel met echte waarden zijn niet getest |

### 2026-09-29 (7)
| Wijziging |
|--------|
| [`scripts/SharePoint/Revoke-SharePointUserAccess.ps1`](scripts/SharePoint/Revoke-SharePointUserAccess.ps1) toegevoegd — de tegenhanger van het rechtenrapport. Het vindt elke plek waar één genoemde gebruiker toegang heeft en verwijdert die: eerst sitecollectiebeheerder (dat overschrijft alles eronder, dus laten staan zou de rest cosmetisch maken), directe roltoewijzingen op sites, subsites, lijsten, mappen en losse bestanden, lidmaatschap van SharePoint-groepen, en de `SharingLinks.*`-groepen die "Anyone with the link" en "Specific people" dragen. Rapporteren is de standaard; er verandert niets zonder `-Apply`, en elke run schrijft een CSV van wat er gevonden is en wat ermee gebeurde |
| Het weigert bewust twee dingen en zegt dat luid. Een toekenning via een Entra ID-groep wordt niet ingetrokken — de groep *is* de toekenning, en de gebruiker uit SharePoint verwijderen zou de toegang laten staan terwijl het lijkt alsof hij dicht is; de groep wordt in de CSV genoemd onder `Action = CannotRevoke`, zodat offboarding zichtbaar twee stappen is. Een toekenning aan `Everyone` blijft om de omgekeerde reden staan: die verwijderen trekt de toegang in voor de hele tenant in plaats van voor deze persoon |
| De app-only-authenticatie en de SharePoint REST-laag worden byte voor byte gedeeld met het rechtenrapport, afgebakend door `SHARED BLOCK START/END`. Het kostte vier live runs tegen een tenant om dat goed te krijgen, en een tweede kopie die ongemerkt afwijkt is een correctheidsrisico in het script dat rechten verwijdert. Om het deelbaar te maken is de banner van het rapport boven het blok gezet en komt de naam van de tijdelijke app nu uit `$TempAppNamePrefix`; het gedrag van het rapport is ongewijzigd |
| [`scripts/SharePoint/Test-SharePointAccessScripts.ps1`](scripts/SharePoint/Test-SharePointAccessScripts.ps1) toegevoegd, dat controleert dat de twee kopieën identiek zijn (en de eerste afwijkende regel toont wanneer dat niet zo is) en de intrekkingstrechter echt doorloopt: een proefdraai legt zijn intentie vast en voert niets uit, `-Apply` voert uit en legt vast, een fout belandt in het audittrail in plaats van te verdwijnen, en de weigeringen hierboven blijven weigeringen. 27 controles, allemaal geslaagd, uit te voeren vanuit elke map |
| Het menu-item (toets `W`) toegevoegd en beide scripts gedocumenteerd in de SharePoint-mapreadme, de repositoryboom en deze categorielijst. Geverifieerd dat elk `docs`-anker in die readme correct wordt opgelost |

### 2026-09-29 (6)
| Wijziging |
|--------|
| [`Repair-AppxPackageStore.ps1`](scripts/Device/Repair-AppxPackageStore.ps1) probeert niet langer een pakket opnieuw te registreren dat vervangen is. De eerste live run probeerde in stap 3 `aimgr_0.20.61.0` en kreeg `0x80073D06` ("a higher version 0.20.62.0 of this package is already installed"): een oude versie waarvan de status niet Ok is terwijl er een nieuwere van hetzelfde pakket naast staat, is geen schade maar Windows dat wacht om hem te verwijderen, en opnieuw registreren kan nooit slagen. De diagnose vergelijkt nu versies per pakketnaam, architectuur en resource-id, rapporteert deze als *Superseded* in één grijze regel en laat ze buiten de reparatietelling; stap 3 behandelt een `0x80073D06` die toch opduikt ook als "overgelaten aan Windows" in plaats van als waarschuwing |
| Offline geverifieerd in PowerShell 7 en 5.1 met precies dat paar (0.20.61.0 `Modified` naast 0.20.62.0 `Ok`): gerapporteerd als vervangen en niet meegeteld, terwijl een echt beschadigd pakket in dezelfde run nog steeds wordt opgepikt voor herregistratie. Nog niet opnieuw uitgevoerd op de host waar het gebeurde |

### 2026-09-29 (5)
| Wijziging |
|--------|
| [`Repair-AppxPackageStore.ps1`](scripts/Device/Repair-AppxPackageStore.ps1) kan Teams en de nieuwe Outlook uit winget halen (`-UseWinget`): `winget download` van `Microsoft.Teams` / `Microsoft.Outlook`, waarvan de manifests naar de MSIX op Microsofts CDN wijzen, en daarna `Add-AppxProvisionedPackage` met eventuele afhankelijkheden die winget meebracht, zodat het pakket voor alle gebruikers landt in plaats van alleen voor wie `winget install` draaide. Elk bestand moet een geldige Microsoft-handtekening hebben. De manifests van winget lopen achter op Microsofts installers (vandaag gecontroleerd: Teams 26198 tegenover de 26246 waar de profielen om vragen, Outlook 1.2026.812 tegenover 902), dus de installers blijven de standaard en de run waarschuwt wanneer de build van winget ouder is dan waar de profielen om vragen. `-WingetId` provisiont elke andere app op dezelfde manier |
| Het toont nu elke app die faalt, niet alleen die in de package store: stap 1c leest het AppX-deploymentlog en het FSLogix Apps-log over `-Days`, gegroepeerd per pakket, met de foutcodes benoemd (`0x80073D02` in gebruik, `0x80073CF6` registratie mislukt, ...), de gevraagde versies en of deze host hun bestanden heeft; `0x80070490` eerst, top 15 |
| Gevonden tijdens het testen, opgelost: `Get-WinEvent` gooit een afbrekende fout voor een provider die niet geregistreerd is — elke machine zonder FSLogix — en die wordt niet door `-ErrorAction SilentlyContinue` afgevangen, dus de FSLogix-controle zou de run daar hebben afgebroken; alle eventreads gaan nu via één wrapper. En het voortgangsfilter voor winget bevatte twee niet-ASCII-tekens, die Windows PowerShell 5.1 in een bestand zonder BOM als ANSI leest en dan niet kan parsen — het hele script zou niet vanuit NinjaOne hebben gedraaid. Het bestand is weer puur ASCII, gecontroleerd |
| Geverifieerd in PowerShell 7 en 5.1: het overzicht van falende apps tegen het **echte** AppX-log van deze machine (20 pakketten, codes vertaald, afgekapt op 15); een **echte** `winget download` van `Microsoft.Outlook` (MSIX van 32 MB, hash geverifieerd door winget, handtekening door het script) tot en met een gemockte `Add-AppxProvisionedPackage`; en het eerdere gemockte store-scenario, ongewijzigd. Het provisionen zelf en de Teams-download (271 MB) zijn hier niet uitgevoerd |

### 2026-09-29 (4)
| Wijziging |
|--------|
| Nieuw [`scripts/Device/Repair-AppxPackageStore.ps1`](scripts/Device/Repair-AppxPackageStore.ps1): repareert AppX-pakketten die falen met `0x80070490` en een leeg pad ("Deployment Register operation ... from:  (AppxManifest.xml)"), voor elk pakket — dezelfde fout kwam terug voor `Microsoft.OutlookForWindows` op een host waar alleen Teams een reparatie had, en `Update-TeamsClient.ps1 -RepairAppxStore` is bewust beperkt tot `MSTeams` |
| De fouten op die host werden gelogd door `Apps (Microsoft-FSLogix-Apps)`, en dat is een andere oorzaak dan een beschadigde store: FSLogix slaat de pakketten van elke gebruiker op exacte versie op in `AppxPackages.xml` en speelt ze bij het aanmelden opnieuw af (`InstallAppxPackages`, standaard aan), dus een host die een andere build provisiont — of geen — antwoordt `0x80070490`. Het script leest die events en vergelijkt de versie waar de profielen om vragen met wat de host provisiont, controleert de FSLogix-build tegen de eerste releases die Teams (2210 HF4) en Outlook (25.06) op family name registreren, en zet met `-Provision` Teams / de nieuwe Outlook voor alle gebruikers terug met Microsofts eigen installer (`teamsbootstrapper.exe -p`, Outlook `Setup.exe --provision true --quiet --start-`; van beide links gecontroleerd dat ze naar Microsofts CDN leiden, van beide de handtekening gecontroleerd vóór het uitvoeren) |
| De store-reparatie generaliseert die voor Teams en voegt toe wat het veilig maakt om op een hele store te draaien: elke registersleutel wordt naar een `.reg`-back-up geëxporteerd voordat hij wordt verwijderd, en niet verwijderd als de back-up mislukt; met een wildcard-`-Name` worden systeem- en frameworkpakketten gerapporteerd maar nooit aangeraakt en blijven Deprovisioned-markeringen (zo worden verwijderingen van bloatware onthouden) met rust; een gebruikersregistratie telt ook als verweesd wanneer het pakket nergens bestanden heeft, niet alleen wanneer de SID geen profiel heeft. Het bewerken van `StateRepository-Machine.srd` of `AppxPackages.xml` is onderzocht en bewust weggelaten — beide worden niet ondersteund |
| Opgenomen in [`menu.ps1`](menu.ps1) als Device-toets `R` (diagnose, tenzij je de reparatie bevestigt; vraagt apart naar provisionen), gedocumenteerd in de Device-readme |
| Offline geverifieerd in PowerShell 7 en 5.1 met gemockte AppX-cmdlets, FSLogix-events en een kladversie van `AppxAllUserStore` in HKCU: het Teams-pakket met leeg pad wordt als ghost gevonden, de gebruikers- en machine-items ervan als verweesd, een Outlook-item voor een SID zonder profiel als verweesd, de oudere geprovisionde Teams en de ontbrekende Outlook als te provisionen, een framework-ghost en een Deprovisioned-markering blijven met `*` met rust en worden meegenomen wanneer ze bij naam genoemd worden, en de `.reg`-back-up wordt geschreven. Die run ving ook dat `-Name A,B` via `powershell.exe -File` (en via de eigen herstarts van het script) als één string binnenkwam; wordt nu gesplitst. **Niet op een live host uitgevoerd**: er was hier geen elevatie of AVD-host beschikbaar, dus de verwijderingen, de registerwijzigingen en beide installers zijn niet echt uitgeprobeerd |

### 2026-09-29 (3)
| Wijziging |
|--------|
| [`Restore-MailboxMessages.ps1`](scripts/Exchange/Restore-MailboxMessages.ps1) behandelt "alles vanaf deze datum tot nu" nu als volwaardig geval: `-After` kreeg de aliassen `-From` en `-Since`, en het menu-item (`L`) vraagt of je alleen die dag wilt herstellen of alles sindsdien. Het venster zelf stond het al toe, maar de auditzoekopdracht liep als één query over het hele venster, en één zoeksessie stopt tenantbreed bij 50.000 records — over een paar weken liet dat ongemerkt acties op de te herstellen mailbox vallen |
| Het auditlog wordt nu per dag doorzocht, elke dag in een eigen sessie met paging, en alleen records die deze mailbox noemen worden in het geheugen gehouden. Een dag die op zichzelf 50.000 records overschrijdt, wordt in een waarschuwing genoemd |
| Een lang venster kan verder teruggaan dan wat de mailbox nog bewaart, wat zou lezen als "er is niets verwijderd". De run waarschuwt nu wanneer het venster begint vóór de `RetainDeletedItemsFor` van de mailbox (standaard 14 dagen) en de mailbox niet op hold staat, en wanneer het meer dan 180 dagen geleden begint, voorbij de gebruikelijke auditbewaartermijn |
| Offline geverifieerd in PowerShell 7 en 5.1: `-Since` bindt aan `-After`; een gemockte `Search-UnifiedAuditLog` over een venster van 2,6 dagen werd per dag aangeroepen met UTC-grenzen, waarbij de laatste schijf eindigt op het einde van het venster, dag één over twee aanroepen in één sessie werd gepagineerd, en alleen de records van deze mailbox werden bewaard. De bewaarwaarschuwing is **niet** getest - die heeft een live `Get-Mailbox` nodig |

### 2026-09-29 (2)
| Wijziging |
|--------|
| [`Restore-MailboxMessages.ps1`](scripts/Exchange/Restore-MailboxMessages.ps1) heeft de rol Mailbox Import Export niet meer nodig om verwijderde mail terug te halen. De eerste echte run stopte bij "Get-RecoverableItems is not available" en sloeg elk verwijderd bericht over, terwijl de rol standaard in geen enkele rolgroep zit — dus op de meeste tenants deed het verwijderde deel gewoon niets |
| Zonder de rol schakelt de run nu over naar Graph en herstelt **alles** wat in het venster is verwijderd, niet alleen wat het auditlog zag: elk bericht in Deleted Items en Recoverable Items\Deletions waarvan de wijzigingstijd in het venster valt, gaat terug. Geauditeerde verwijderingen (`MoveToDeletedItems`, `SoftDelete`, die Exchange standaard voor de eigenaar auditeert) gaan naar de map die ze volgens het record verlieten, met de actor exact gematcht op MessageId; de rest gaat naar de Inbox. Een bericht dat *uit* Deleted Items is verwijderd gaat ook naar de Inbox, want het terugzetten in Deleted Items is geen herstel. Definitief verwijderde items (Purges) liggen buiten het bereik van Graph en worden als `Unreachable` gerapporteerd in plaats van ongemerkt te ontbreken |
| Het opzoeken van berichten doorzoekt nu ook `recoverableitemsdeletions`, dat `/messages` niet dekt, zodat een bericht dat eerst verplaatst en daarna verwijderd is in beide delen wordt gevonden. Het verplaatste en het verwijderde deel delen nu één pad voor opzoeken / verplaatsen / rapporteren in plaats van twee kopieën |
| Offline geverifieerd in PowerShell 7 en 5.1 tegen een gemockte Graph: verplaatst-en-daarna-soft-deleted gaat terug naar de oorspronkelijke submap, verwijderd-uit-Deleted-Items gaat naar de Inbox, niet-geauditeerde items uit beide mappen worden hersteld, een item dat vijf dagen eerder is verwijderd blijft met rust, een definitieve verwijdering wordt als `Unreachable` gerapporteerd, en de preview en `-Apply` voeren precies de verwachte verplaatsingen uit. **Niet tegen een live tenant uitgevoerd**; met name of Graph een verplaatsing uit `recoverableitemsdeletions` toestaat, en of een verplaatsing `lastModifiedDateTime` verandert, is niet getest |

### 2026-09-29
| Wijziging |
|--------|
| Nieuw [`scripts/Exchange/Restore-MailboxMessages.ps1`](scripts/Exchange/Restore-MailboxMessages.ps1): zet de berichten terug die op een bepaalde dag in één mailbox zijn verplaatst of verwijderd, en vertelt wie het deed. Er was geen weg terug na een mislukte archiveringsrun of een massale verwijdering, behalve met de hand herstellen in Outlook, en geen antwoord op "wie heeft dit gedaan" zonder vanaf nul een auditlogquery te schrijven |
| Verwijderde berichten gaan terug via `Get-/Restore-RecoverableItems` (Deleted Items, Recoverable Items, Purges), één `EntryID` per keer, gefilterd op het moment van verwijderen — Exchange kent de oorspronkelijke map zelf. Na een `-Apply` worden de mappen opnieuw gelezen, en alles wat er dan nog staat wordt als `NotRestored` gerapporteerd in plaats van op het stilzwijgen van de cmdlet te vertrouwen |
| Verplaatste berichten hebben zo'n geheugen niet: Graph noch Exchange legt vast waar een verplaatst bericht vandaan kwam. De Unified Audit Log wel, dus elke geauditeerde `Move` wordt herleid tot de **eerste** map die het bericht die dag verliet, via Graph gevonden op Internet MessageId en via `$batch` teruggezet. Mappen worden gematcht op hun pad zoals het auditlog dat schrijft, en dat is in de eigen taal van de mailbox (`\Postvak IN\Projecten`). Verplaatsingen uit Deleted Items of Recoverable Items worden overgeslagen, omdat dat herstelacties waren en het terugdraaien ervan het bericht opnieuw zou verwijderen |
| Dezelfde auditrecords noemen de actor — account, eigenaar/gedelegeerde/beheerder, client (Outlook, OWA, Graph-app met app-ID), IP — per bericht in de CSV, als gegroepeerde tabel "wie verplaatste / verwijderde wat" op het scherm, en als ruwe `_Audit.csv`. Verwijderingen worden toegeschreven op onderwerp en dichtstbijzijnde tijd, omdat herstelbare items geen MessageId hebben. De run toont ook welke van de vier acties niet op de mailbox worden geauditeerd, omdat de eigen `Move` van de eigenaar standaard niet wordt geauditeerd en een ontbrekend record anders zou lezen als "niemand heeft het gedaan" |
| Archiefitems zonder auditrecord (bijv. na [`Move-InboxToArchive.ps1`](scripts/Exchange/Move-InboxToArchive.ps1)) worden op wijzigingstijd getoond en alleen met `-UnauditedArchiveToInbox` naar de Inbox verplaatst, omdat lezen of markeren die tijd ook verandert. Graph-toegang hergebruikt het REST-only patroon met drie routes van [`Remove-PhishingMessage.ps1`](scripts/Exchange/Remove-PhishingMessage.ps1), zodat het naast de Exchange-sessie draait zonder het MSAL-conflict. Toegevoegd aan het Exchange-submenu als `L` (eerst preview, dan `-Apply`) |
| Alleen offline geverifieerd, in PowerShell 7 en Windows PowerShell 5.1: syntaxcontrole, het parsen van auditrecords tegen verzonnen records (mailboxfilter, UTC naar lokale tijd, logontypes, clientlabels, toeschrijving op onderwerp/tijd), en het hele pad voor verplaatste berichten tegen een gemockte Graph — een keten van verplaatsingen die teruggaat naar de eerste map, Nederlandse mapnamen, een herstelactie van een gebruiker die met rust wordt gelaten, een al teruggezet bericht dat wordt overgeslagen, een geauditeerd archiefitem dat buiten de niet-geauditeerde lijst blijft, en de resulterende verplaatsingsverzoeken. **Nog niet tegen een live tenant uitgevoerd**: de exacte uitvoereigenschappen van `Get-RecoverableItems`, hoe het de filtertijden interpreteert, en of de auditrecords voor elke client `InternetMessageId` bevatten, zijn allemaal niet getest |

### 2026-09-28 (6)
| Wijziging |
|--------|
| De herstart die `-RestartIfNeeded` activeert wachtte 60 seconden op een host waar niemand kon meekijken. Het aftellen bestaat om mensen te waarschuwen, dus het geldt nu alleen wanneer er mensen zijn: met iemand aangemeld is het `-RestartDelaySeconds` en stopt `shutdown /a` het; met niemand aangemeld - het normale geval bij het opstarten, en het gegarandeerde op een sessiehost waarvan de pool op drain staat - herstart hij binnen enkele seconden. Een paar seconden blijven behouden zodat de eigen logregel van de run wordt geschreven voordat het afsluiten begint |
| Overwogen om aanmeldingen vanuit de guest te drainen (`change logon /drainuntilrestart`) om het venster tussen het starten van de taak en de herstart te sluiten, en dat laten vallen: een host die op deze manier wordt herstart heeft zijn pool al op drain staan, dus de switch aan de guestkant zou alleen dupliceren wat de pool garandeert - en hij zou aanmeldingen geblokkeerd laten bij elke run die crashte voordat hij ze weer inschakelde |
| Geverifieerd dat `change.exe` en `chglogon.exe` op deze Windows 11-build bestaan en dat `change logon /query` "Session logins are currently ENABLED" meldt terwijl het met 1 afsluit; daarom is het idee gemeten voordat het werd laten vallen in plaats van erna |

### 2026-09-28 (5)
| Wijziging |
|--------|
| [`Update-TeamsClient.ps1`](scripts/Device/Update-TeamsClient.ps1) kan de host nu repareren in plaats van hem alleen te diagnosticeren. Een sessiehost waar elke route `0x80070490` antwoordde, had een `AppxAllUserStore` vol items die Windows niet meer kan oplossen, en het eerlijke advies was op dat punt "opnieuw uitrollen" — niet wat iemand wil horen over een machine die verder prima is |
| `-RepairAppxStore` doet het in twee stappen. Een pakket waarvan de bestanden nog op schijf staan, wordt opnieuw geregistreerd vanuit zijn eigen manifest (`Add-AppxPackage -Register`), wat de kennis van de store erover opnieuw opbouwt en de gewone verwijdering meestal weer laat werken. Wat dat overleeft wordt sleutel voor sleutel verwijderd: registraties onder een SID zonder profiel op deze host (ook onder `EndOfLife` en `DeferredRemoval`), een machinebreed `Applications`-item waarvan het manifest weg is, en de `Deprovisioned`-markering die het provisionen botweg weigert. Elke sleutel wordt met zijn volledige registerpad genoemd voordat hij verdwijnt, en niets buiten MSTeams wordt ooit aangeraakt |
| Preflight rapporteert die weesitems ongeacht of de switch is opgegeven, dus `-CheckOnly` is de diagnose en de reparatie een aparte beslissing — dezelfde opzet als `-ClearOrphanedAddInRegistration` voor Windows Installer |
| `-UseWinget` pakt het van de andere kant aan: winget downloadt de MSIX en controleert die tegen de SHA256 in zijn eigen manifest, en de bootstrapper provisiont dat bestand met `-p -o`. De deployment heeft dan een expliciete bron in plaats van een store-item dat hij moet oplossen, en de run weet welke build hij heeft geïnstalleerd. Het manifest van winget loopt achter op de configservice — gemeten op `26198.304.4946.9672` tegenover een `26246`-build — en de run zegt dat wanneer het zo is |
| Als System staat winget helemaal niet op het `PATH`: de alias is een MSIX-shim per gebruiker. Hij wordt in plaats daarvan opgelost vanuit `Program Files\WindowsApps\Microsoft.DesktopAppInstaller_*`, geverifieerd door `PATH` leeg te maken en te zien hoe de fallback hem vindt |
| De store-lezer is uitgevoerd tegen de live `AppxAllUserStore` van dit werkstation, waar hij twee echte weesitems vond (`S-1-0-0` en de SID van een verwijderd profiel onder `EndOfLife`), er geen rapporteerde voor gezonde pakketten en elk pad binnen de store hield. De **verwijdering** is echt uitgeprobeerd tegen een store die onder `HKCU` is nagebouwd: 9 MSTeams-items, 6 verweesd, alle 6 verwijderd, terwijl de gezonde registraties, het `Staged`-item, het weesitem van een ander product en de eigen sleutel van de dode SID allemaal bleven staan |
| `winget download` is van begin tot eind gemeten: 271 MB in 23 seconden, geen Store-account, een eigen hashcontrole, een geldige `O=Microsoft Corporation`-handtekening, de stagingmap eerst geleegd en daarna verwijderd. Tegen een host waarvan de package store echt beschadigd is, zijn beide switches **niet getest** — geen enkele machine hier heeft er een |
| De herstartregel noemt geen reden meer. Hij zei "MSI returned 3010" terwijl drie verschillende dingen hem zetten, en wees lezers naar een installer die nooit had gedraaid |

### 2026-09-28 (4)
| Wijziging |
|--------|
| [`Update-TeamsClient.ps1`](scripts/Device/Update-TeamsClient.ps1) gaf advies dat niet kon helpen. Een productiesessiehost antwoordde `0x80070490` ("Element not found") voor **elke** houder van het pakket, `NT AUTHORITY\SYSTEM` inbegrepen, en het script zei nog steeds de host te drainen en gebruikers af te melden — op een host die al gedraind was en waar niemand op zat. Een registratie die de package store niet kan vinden is geen gebruiker die het pakket vasthoudt |
| Preflight zegt nu of een wachtende verwijdering nog op iemand te wachten heeft. `Installed(pending removal)` wordt pas bij een afmelding voltooid, dus een SID zonder profiel onder `ProfileList` wacht op een gebeurtenis die nooit kan plaatsvinden; die worden apart gerapporteerd van de SID's die echt wachten, en alleen die laatste markeren een herstart |
| Het controleert ook de ene toestand waar niets zichzelf van herstelt: een pakket dat de store vermeldt waarvan de `InstallLocation` weg is, of dat helemaal geen installatielocatie heeft. Die ene regel verklaart de hele fout — elke verwijdering antwoordt `0x80070490` omdat er niets te verwijderen is, en het provisionen van dezelfde versie antwoordt dat ook |
| Wanneer de verwijdering per gebruiker die code voor elke houder antwoordt, zegt de run dat duidelijk, en de uiteindelijke fout past zijn advies daarop aan: niet "drain de host", maar dat `Remove-AppxPackage`, de bootstrapper en DISM allemaal dezelfde inconsistente store lezen, zodat geen van hen hem kan repareren — een gepoolde sessiehost wordt opnieuw uitgerold vanaf zijn image, een persoonlijke wordt ter plekke gerepareerd |
| Uitgeprobeerd tegen de strings die die host echt printte, plus een live SID van deze machine als contrastgeval: vier verweesde profielen lezen als verweesd, een echt profiel leest nog steeds als "meld ze af", een pakket zonder installatielocatie wordt gemarkeerd, en een gezond pakket blijft stil. De **remediatie** is niet getest — deze machine heeft geen beschadigde package store om het op te proberen |

### 2026-09-28 (3)
| Wijziging |
|--------|
| [`Init-TempDisk.ps1`](scripts/Device/TempDisk/Init-TempDisk.ps1) repareerde de tijdelijke schijf en configureerde het wisselbestand erop, en liet de machine daarna de rest van die sessie zonder draaien - Windows leest de wisselbestandconfiguratie bij het opstarten en leest die nooit opnieuw, dus de boot die `D:` opnieuw moest opbouwen is precies de boot waarop het wisselbestand niet bestaat. `-RestartIfNeeded` toegevoegd, dat dat gat dicht in plaats van op de volgende boot te wachten |
| Een script dat bij elke boot draait en de machine mag herstarten is een herstartlus die op het punt staat te gebeuren, dus het gaat alleen af wanneer dit allemaal geldt: de run is schoon afgerond (een mislukte run herstart nooit - dat zou de fout achter een herstart verbergen), de schijf is er, het wisselbestand is erop geconfigureerd, en het enige wat ontbreekt is dat deze sessie het niet gebruikt |
| Er mag niemand aangemeld zijn, verbonden of niet verbonden. Sessies worden geteld als één `explorer.exe` per interactief bureaublad in plaats van door `query.exe` te parsen, waarvan de kolomkoppen de weergavetaal volgen en op een Nederlandse sessiehost een lege lijst zouden opleveren. `-RestartEvenIfUsersSignedIn` overschrijft dit waar het aftellen waarschuwing genoeg is |
| Hoogstens één herstart per `-RestartCooldownMinutes` (standaard 60), onthouden als round-trip-tijdstempel onder `HKLM:\SOFTWARE\ICTKanon\InitTempDisk` - een tijdstempel in landinstellingsopmaak dat door de ene run wordt geschreven en door een andere gelezen, is hoe een cooldown ongemerkt ophoudt te werken. Een tweede herstart voor hetzelfde betekent dat de eerste niet hielp, en de run zegt dat in plaats van hem te herhalen |
| De herstart gaat via `shutdown.exe` met een aftelling van 60 seconden en de geplande reden "Operating System: Reconfiguration", zodat iedereen op de machine hem ziet aankomen, `shutdown /a` hem stopt, en hij niet als onverwachte herstart wordt gerapporteerd |
| [`Register-InitTempDiskTask.ps1`](scripts/Device/TempDisk/Register-InitTempDiskTask.ps1) rolt de taak nu uit met `-Quiet -RestartIfNeeded`, en zegt bij het registreren of de taak de machine mag herstarten. `-ScriptArguments '-Quiet'` laat de herstart weg |
| De twee eerdere items van vandaag genummerd: er waren twee identieke `### 2026-09-28`-koppen in de geschiedenis beland, wat leest als één wijziging die in tweeën is gesplitst |
| Geverifieerd op deze machine onder PowerShell 5.1 en 7: de sessiedetectie noemt het aangemelde account (dus deze machine zou weigeren te herstarten), een ontbrekende markering leest als `$null`, een geschreven en teruggelezen markering wordt geparsed naar een `DateTime` en blokkeert een tweede herstart binnen de cooldown, een markering van 90 minuten oud staat er een toe, en een corrupte markering degradeert naar "geen markering" in plaats van een fout te gooien |
| Ook gemeten hoe een falende `shutdown.exe` zich meldt, omdat de code daarop vertakt: `shutdown /a` zonder iets in behandeling antwoordt 1116 en zet `$LASTEXITCODE` in zowel 5.1 als 7.6 zonder een fout te gooien, dus de tak voor de exitcode is degene die draait. De `try` eromheen blijft voor `$PSNativeCommandUseErrorActionPreference`, dat daar op 7.4 en later een afbrekende fout van kan maken |
| **Er is vanuit deze sessie geen herstart geactiveerd** en de beveiligingen blijven ongeverifieerd tegen een live Azure-VM |

### 2026-09-28 (2)
| Wijziging |
|--------|
| [`Update-TeamsClient.ps1`](scripts/Device/Update-TeamsClient.ps1) crashte in de preflight op elke machine waar de meeting-add-in nergens geregistreerd is: `The property 'Count' cannot be found on this object`. `$x = if (...) { @() }` kent `$null` toe, omdat een lege array die naar de pipeline wordt geschreven nul objecten is — de `@()` moet om de hele `if` heen, niet binnen de takken ervan. Gereproduceerd tegen de gecommitte versie en opgelost; alle vijf paden door de rapportagefunctie slagen nu, en de drie lege gooiden aantoonbaar eerder een fout |
| Een package dat de AppX-stack weigert te verwijderen, beëindigt de run niet meer. `Remove-AppxPackage -AllUsers` antwoordde `Catastrophic failure` op een session host met twee `MSTeams`-versies, en `-ErrorAction` dekt geen terminating error af, dus er was een `try`/`catch` nodig. De run gaat door en de provisioning upgradet ter plekke wat er is overgebleven — daar afbreken had de host achtergelaten met de add-in gedeïnstalleerd en geen Teams teruggezet |
| De **deïnstallatie** van de add-in is verplaatst van stap 6 naar stap 8, naast de installatie die hem vervangt. De opruiming was daar al naartoe verhuisd; de deïnstallatie achterlaten betekende dat elke latere fout via een andere route hetzelfde resultaat opleverde. Alles wat destructief is aan de add-in staat nu bij datgene wat het ongedaan maakt |
| Exitcodes zijn leesbaar. `teamsbootstrapper.exe` antwoordt met een HRESULT, die PowerShell als een groot negatief geheel getal toont: "exit code -2147023728" zegt niets, `0x80070490 - Element not found` zegt waar je moet kijken. MSI-codes blijven gewone getallen, en een HRESULT buiten de Win32-facility valt terug op kale hex in plaats van een betekenis te verzinnen |
| Een mislukte provisioning probeert nu eenmalig de door Microsoft gedocumenteerde machinebrede deïnstallatie (`teamsbootstrapper.exe -x -m`) en provisiont opnieuw voordat hij opgeeft, en de fout die hij dan geeft noemt de gebruikelijke oorzaak op een session host: een package dat wordt vastgehouden door een aangemelde gebruiker. **Niet getest** — dat herstel heeft nog niet gedraaid op een host die het nodig had |
| Die foutmelding at vervolgens haar eigen exitcode op: `-f` bindt sterker dan `+`, dus het formatteren van een samengevoegde string paste de opmaak alleen toe op het laatste stuk en toonde een letterlijke `{0}`. Gemeld vanaf een live host, waar het juist de code verborg die de lezer nodig had |
| De bootstrapper print zijn eigen oordeel, en hem verborgen uitvoeren gooide dat weg. `Invoke-Installer` kan nu stdout en stderr opvangen, en de regels van de bootstrapper worden herhaald als `bootstrapper:`-uitvoer. Geverifieerd met een proces dat een JSON-oordeel print en met een niet-nul-code afsluit; zonder de switch wordt er niets opgevangen en blijven er geen tijdelijke bestanden achter |
| Het opvangen van die uitvoer brak vervolgens elk oordeel, en alleen op de runtime die ertoe doet: onder Windows PowerShell 5.1 meldt een omgeleide `Start-Process -PassThru` helemaal geen exitcode, tenzij de proceshandle eerst wordt aangeraakt. Een `-x -m` die `{"success": true}` printte, werd gemeld als mislukt. Gemeten op beide runtimes; `$null = $proc.Handle` lost het op, en PowerShell 7 heeft het probleem nooit gehad |
| Succes wordt nu bepaald door het eigen JSON-oordeel van de bootstrapper als dat er is, niet door een exitcode die kan ontbreken. Niet-JSON, vreemde JSON en misvormde uitvoer vallen allemaal terug op de exitcode in plaats van te gokken |
| De preflight telde `PackageUserInformation`-entries en noemde een package "geïnstalleerd voor 1 gebruikersprofiel" terwijl de enige entry `S-1-5-18` was die het **stagede** — geen gebruiker, en niet geïnstalleerd. Hij leest nu de states: alleen-gestaged wordt als zodanig gemeld, en een package waarvan de entries `Installed(pending removal)` zeggen, wordt gemeld als al verwijderd en wachtend tot die gebruikers zich afmelden, bij naam, met de herstart gemarkeerd. Gemeten tegen de twee packages die een productie-session host echt rapporteerde |
| `Remove-AppxPackage -AllUsers` is alles of niets, dus één profiel dat hij niet kan aanraken laat de hele aanroep mislukken. Als dat gebeurt, wordt het package nu per gebruiker verwijderd, en wordt genoemd wie het nog vasthoudt — "een aangemelde gebruiker houdt het vast" is pas bruikbaar als je weet welke gebruiker. De SID komt uit de stringvorm van `PackageUserInformation`, die per build verschilt, getest tegen zeven vormen, waaronder de Entra-vorm `S-1-12-1`. **Niet getest** tegen een package dat verwijdering echt weigert |
| Het AppX-log beantwoordde toen de vraag die de `0x80070490` van de bootstrapper verborg: hij provisiont `MSTeams_26246...`, de build die voor één profiel geregistreerd is, en Windows kan de bestanden van dat package niet vinden. Twee MSTeams-versies naast elkaar, waarvan er één kapot is, is de toestand waar je naar moet zoeken |
| Een mislukte provisioning print nu ook de AppX-deploymentfouten die Windows heeft gelogd, die de reden bevatten die de `0x80070490` verbergt — "Unable to install because the following apps need to be closed &lt;package&gt;". Alleen-lezen, 10 ms, en stil als het log niets recents bevat |
| De preflight meldt een AppX-package waarvan de `Status` niet `Ok` is. Dat Windows een package als Modified of Tampered beschouwt, is precies wat `Remove-AppxPackage` `Catastrophic failure` laat antwoorden en de provisioning daarna laat mislukken, en tot nu toe was dat onzichtbaar |

### 2026-09-28
| Wijziging |
|--------|
| [`scripts/Device/TempDisk/Init-TempDisk.ps1`](scripts/Device/TempDisk/Init-TempDisk.ps1) toegevoegd: de tijdelijke (ephemeral) temp disk van een Azure VM wordt gewist bij elke deallocate, resize of hostverhuizing en komt terug als RAW, offline of zonder stationsletter. Windows leest de pagefile-configuratie bij het opstarten en leest die daarna nooit opnieuw, dus een pagefile die op `D:` is geconfigureerd terwijl die er bij het opstarten niet is, wordt gewoon nooit aangemaakt en de machine pagineert weer op `C:` - of draait helemaal zonder pagefile. Het script herstelt het volume als `D:` en laat de pagefile er weer naar wijzen |
| Een temp disk die alleen zijn stationsletter kwijt is, krijgt de letter terug in plaats van opnieuw geformatteerd te worden, herkend aan zijn label (`Temporary Storage`) of aan de `DataLoss_Warning_Readme.txt` die Azure op de resource disk schrijft. Alleen een RAW-schijf die geen boot- of systeemschijf is, wordt ooit geïnitialiseerd: een lege temp disk en een ongeformatteerde datadisk zien er van buitenaf identiek uit, dus een schijf met partities wordt gemeld en met rust gelaten, en bij meer dan één RAW-kandidaat weigert het script te gokken en vraagt het om `-DiskNumber`. `-Force` plus `-DiskNumber` is de enige route om een schijf te formatteren die nog data bevat |
| Een optisch station dat `D:` bezet, wordt eerst uit de weg gezet - Windows geeft `D:` aan de dvd-speler op een image zonder temp disk en geeft hem nooit terug, wat de tweede manier is waarop de pagefile op `C:` belandt |
| De run maakt onderscheid tussen de pagefile zoals *geconfigureerd* (register) en de pagefile *in gebruik* (deze sessie) en zegt welke welke is, in plaats van succes te melden voor een wijziging die pas bij de volgende herstart ingaat. Een pagefile configureren op een station dat niet kon worden hersteld, is een harde fout in plaats van een instelling die Windows stilletjes negeert |
| [`scripts/Device/TempDisk/Register-InitTempDiskTask.ps1`](scripts/Device/TempDisk/Register-InitTempDiskTask.ps1) toegevoegd, gebouwd op een concept met twee fouten: de standaardwaarde van `-ScriptSourcePath` verwees naar `$ScriptTargetDir`, een parameter die *erna* werd gedeclareerd, dus de standaardwaarde werd `\Init-TempDisk.ps1` en loste nooit op; en de kopie draaide met `-ErrorAction SilentlyContinue`, dus een ontbrekende bron registreerde een boot-taak tegen een bestand dat er niet is - die mislukt vervolgens bij elke boot zonder dat iemand meekijkt. De bron is nu standaard de kopie naast het script, een ontbrekende bron is een harde fout, en na het registreren wordt gecontroleerd dat de taak bestaat |
| Beide gedocumenteerd in een nieuwe [`scripts/Device/TempDisk/readme.md`](scripts/Device/TempDisk/readme.md), de map toegevoegd aan de [`Device/`](scripts/Device/readme.nl.md)-readme en de repository-boom, de root-readme een entry **Temp Disk & Pagefile (Azure / AVD)** gegeven, en [`Init-TempDisk.ps1`](scripts/Device/TempDisk/Init-TempDisk.ps1) in [`menu.ps1`](menu.ps1) gehangen als Device-toets `V` (standaard `-CheckOnly`, tenzij je de reparatie bevestigt) |
| Geverifieerd: beide bestanden komen schoon door [`Test-PowerShellSyntax.ps1`](scripts/Startup/Test-PowerShellSyntax.ps1). De alleen-lezen-helpers zijn echt uitgevoerd op deze Windows 11-machine onder zowel PowerShell 5.1 als 7 met `Set-StrictMode -Version Latest` - zoeken naar een vrije letter, opzoeken van het optische station, detectie van de temp disk en RAW-kandidaten, en het uitlezen van de pagefile-status (die correct automatisch beheer aan en `C:\pagefile.sys` in gebruik meldde) - en de trigger-, principal- en settings-objecten van de geplande taak zijn opgebouwd en hun waarden gecontroleerd. **Nog niet geverifieerd op een live Azure VM of session host**: er is vanuit deze sessie geen schijf geïnitialiseerd, geen pagefile gewijzigd en geen taak geregistreerd |

### 2026-09-25 (20)
| Wijziging |
|--------|
| Het `Pivot toegang`-blad omgedraaid zodat het **site → groep → persoon** nest in plaats van site → persoon → groep. Zo verleent SharePoint daadwerkelijk toegang — een site heeft groepen, groepen hebben mensen — dus ingeklapt toont het de groepen op een site en uitgeklapt noemt het iedereen die ze binnenlaten |
| `Pivot per persoon` (persoon → site → groep) toegevoegd, zodat de andere richting nog steeds vanuit hetzelfde blad te beantwoorden is: waar kan deze ene persoon bij, en via wat. Dat is de offboardingvraag, en een pivot die bij de site begint kan die niet beantwoorden |
| Een direct gemachtigde persoon heeft geen groep, en in een hiërarchie van drie niveaus leest dat lege middelste niveau als ontbrekende data in plaats van als "verleend zonder groep". `ViaName` zegt nu `(direct toegekend)` voor die rijen in plaats van leeg te zijn |
| Lokaal geverifieerd met 240 controles over elf suites: beide pivots worden uit de werkmap teruggelezen met hun rijvelden in de bedoelde volgorde, en een directe toekenning wordt benoemd in plaats van leeg gelaten |

### 2026-09-25 (19)
| Wijziging |
|--------|
| De documentatie getoetst aan de repositoryregels in plaats van aan te nemen dat ze compleet was, en drie gaten gevonden. De parameters klopten: alle 19 parameters van [`Get-SharePointPermissionsReport.ps1`](scripts/Reporting/Get-SharePointPermissionsReport.ps1) staan in de comment-based help en in de parametertabel van de mapreadme, zonder verouderde vermeldingen in een van beide |
| [`scripts/Reporting/readme.md`](scripts/Reporting/readme.md) had helemaal geen `## Scripts`-tabel, terwijl [`Exchange/`](scripts/Exchange/readme.nl.md), [`Entra/`](scripts/Entra/readme.nl.md), [`Device/`](scripts/Device/readme.nl.md) en [`SharePoint/`](scripts/SharePoint/readme.nl.md) er allemaal een hebben. Toegevoegd, met alle vijf entries in de map — niet alleen het nieuwe script — zodat de tabel de map beschrijft in plaats van de laatste wijziging eraan. Van elke link en elk anker erin is gecontroleerd dat ze werken |
| De categorie `### 📊 Reporting` in de root-readme noemde alleen de Computer Last Logon- en Licensing-rapporten. Alle drie de SharePoint-rapportagescripts ontbraken, waaronder twee die van vóór dit werk dateren. Een entry toegevoegd voor [`Get-SharePointPermissionsReport.ps1`](scripts/Reporting/Get-SharePointPermissionsReport.ps1) en korte entries voor [`Get-SharePointStorageReport.ps1`](scripts/Reporting/Get-SharePointStorageReport.ps1) en [`Remove-SharePointFileVersionsByDate.ps1`](scripts/Reporting/Remove-SharePointFileVersionsByDate.ps1) |
| De repository-boom beschreef het rechtenrapport nog als "naar CSV", wat niet meer klopte sinds `-Excel` is toegevoegd; er staat nu CSV + Excel. Het [`menu.ps1`](menu.ps1)-label zei "wie heeft toegang tot wat, op elk niveau", wat de oude vorm van het rapport beschrijft in plaats van de geconsolideerde weergave per site waarmee het nu opent |
| Bevestigd dat er voor [`f.ps1`](f.ps1) niets hoeft te gebeuren: de index bouwt zichzelf opnieuw op wanneer de schrijftijd van een script verandert, dus `f-sharepointpermissionsreport -Excel` pikt nieuwe parameters op zonder `f-refresh` |

### 2026-09-25 (18)
| Wijziging |
|--------|
| [`scripts/Reporting/Get-SharePointPermissionsReport.ps1`](scripts/Reporting/Get-SharePointPermissionsReport.ps1) beantwoordde "welke toekenningen bestaan er", maar niet de vraag waarmee mensen het eigenlijk openen: **wie kan bij deze SharePoint, en hoe zijn ze daar gekomen.** `Rechten` zei dat een groep rechten had, `Groepen` zei wie erin zat, en niets verbond die twee — "Site Owners heeft Full Control" plus "Site Owners bevat vijf mensen" is geen antwoord. `SharePoint_Permissions_SiteAccess_<ts>.csv` toegevoegd (werkblad `Toegang`): één rij per persoon per site, met de groep waarlangs hun toegang loopt, de id van die groep en het machtigingsniveau |
| Bewust geconsolideerd per sitecollectie: iemand die in één site via dezelfde groep bij dertig mappen kan, is één rij, geen dertig. Een ander niveau of een andere groep is een aparte rij, want dat is andere toegang. Details per scope blijven achter `-IncludeEffectiveAccess` |
| Drie dingen vallen bewust niet uit die weergave weg: een direct gemachtigde persoon verschijnt als zichzelf met `ViaType = Direct`; `Everyone` en `Everyone except external users` lossen naar niemand op maar krijgen een rij die de claim noemt, omdat dat precies is waar een reviewer naar zoekt; en met `-SkipGroupExpansion` blijven de directe toekenningen zichtbaar, alleen de groepsleden ontbreken |
| `SiteTitle` toegevoegd — een geconsolideerde weergave van 130 sites is niet leesbaar als 130 URL's, en de titel van de root web is alleen bekend terwijl die web wordt gescand, dus die wordt daar vastgelegd en per rij opgezocht. `ViaId` toegevoegd naast `ViaName` na vergelijking met [NovaPoint](https://github.com/Barbarur/NovaPoint/wiki/Solution-Report-PermissionsReport), dat om dezelfde reden `GroupId` naast `AccessType` meeneemt: een titel als `Site Owners` komt op elke site in de tenant terug |
| Een `Pivot toegang`-blad toegevoegd dat site → persoon → groep nest tegen machtigingsniveau, gefilterd op extern en toegangstype. NovaPoint zet zijn gebruikers als lijst in één `Users`-kolom; hier krijgt elke gebruiker in plaats daarvan een eigen rij, wat minder compact leest maar het verschil is tussen wel of niet kunnen filteren of pivoteren op een persoon |
| Lokaal geverifieerd met 238 controles over elf suites (25 nieuw): een groepstoekenning toont haar mensen met de groepsnaam, id en het niveau; dezelfde toegang via dezelfde groep op een diepere scope wordt niet herhaald, een ander niveau wel; directe toekenningen, `Everyone`-claims en `-SkipGroupExpansion` gedragen zich allemaal zoals beschreven; checkpointsleutels zijn één per rij en uniek; en het blad en zijn pivot worden uit de werkmap teruggelezen. **Nog niet geverifieerd tegen een live tenant** |

### 2026-09-25 (17)
| Wijziging |
|--------|
| De `-Excel`-werkmap van [`scripts/Reporting/Get-SharePointPermissionsReport.ps1`](scripts/Reporting/Get-SharePointPermissionsReport.ps1) echt pivoteerbaar gemaakt. Eerst gecontroleerd in plaats van aangenomen: numerieke kolommen komen al als getallen in Excel aan, niet als tekst, dus aggregatie was nooit het probleem — het obstakel was `PermissionLevels`, dat SharePoint met meerdere niveaus tegelijk vult (`Read; Limited Access`). Een pivot behandelt elke combinatie als een eigen waarde, dus `Full Control` en `Full Control; Limited Access` komen op aparte rijen terecht |
| Bladen met `PermissionLevels` krijgen nu direct daarnaast een kolom `PrimaryPermission`, met het ene sterkste niveau van die toekenning. `Limited Access` verliest altijd van een echt niveau — SharePoint voegt het automatisch toe voor doorgang — en een aangepast niveau staat boven `Read` maar onder `Full Control`, omdat het bewust is aangemaakt en niet achter een ingebouwd niveau mag verdwijnen. Zowel Nederlandse als Engelse niveaunamen worden herkend, wat ertoe doet op een Nederlandstalige tenant |
| Drie kant-en-klare pivotbladen toegevoegd: `Pivot rechten` (site × machtigingsniveau, aantal toekenningen, gefilterd op principal en scopetype), `Pivot principals` (principal × scopetype, aantal scopes, gefilterd op site en extern) en `Pivot groepen` (groep × extern lid, aantal leden, gefilterd op site en groepstype). Elk verwijst alleen naar kolommen die het bronblad echt heeft, en een ontbrekende of versmalde bron wordt overgeslagen in plaats van een kapotte pivot op te leveren |
| Het aanmaken van pivots is best-effort en geïsoleerd: een fout geeft een waarschuwing en laat de databladen ongemoeid, volgens hetzelfde principe als dat de werkmap zelf de CSV's niet mag kosten |
| Lokaal geverifieerd met 213 controles over tien suites (33 nieuw): de niveaurangschikking over enkelvoudige, samengevoegde, omgekeerde, Nederlandse, aangepaste, hoofdlettervariërende en lege invoer; de afgeleide kolom die naast het origineel landt op de juiste bladen en niet op de andere; en de pivots die uit het package worden teruggelezen met de juiste rij-, kolom-, data- en filtervelden, waarbij ontbrekende bronnen en bladen zonder kolommen worden overgeslagen. **Nog niet geverifieerd tegen een live tenant** |

### 2026-09-25 (16)
| Wijziging |
|--------|
| `-Excel` toegevoegd aan [`scripts/Reporting/Get-SharePointPermissionsReport.ps1`](scripts/Reporting/Get-SharePointPermissionsReport.ps1): één `.xlsx` naast de CSV's met een werkblad per rapport — `Samenvatting`, `Rechten`, `Groepen` en, met `-IncludeEffectiveAccess`, `Effectief` — elk een echte Excel-tabel met filterdropdowns en een vastgezette koprij, volgens hetzelfde `ImportExcel`-patroon als [`Get-DistributionGroupMembers.ps1`](scripts/Exchange/Get-DistributionGroupMembers.ps1) |
| De CSV's worden nog steeds altijd geschreven en de werkmap wordt ervan opgebouwd, niet in plaats ervan. Daar streamt de scan naartoe en daar voegt een hervatte run aan toe, dus ze bestaan hoe dan ook — en een werkmap die niet geschreven kan worden (module ontbreekt, bestand open, geheugen vol) kost dan een gemakskopie in plaats van het rapport |
| Een werkblad stopt bij 1.048.576 rijen en laat de rest zonder klagen vallen, dus bladen worden afgekapt op 1.000.000 met een waarschuwing die het blad noemt en de CSV die nog alles bevat. Op een grote tenant komt realistisch gezien alleen `Effectief` daarbij in de buurt |
| Bij het inbouwen hiervan een echt gat in het groepslidmaatschap gedicht: een Entra ID-groep die **direct** op een site, lijst of item is gemachtigd, komt nooit langs `/sitegroups`, dus dat was de enige soort groep waarvan het rapport het lidmaatschap nooit toonde — alleen de eerste tien namen in `MemberPreview`. Die groepen krijgen nu hun eigen rijen in de Groups-uitvoer, opgelost naar personen, eenmaal per groep vastgelegd in plaats van eenmaal per toekenning, en met hetzelfde schema dat de SharePoint-groepsrijen al gebruiken |
| De Excel-vraag toegevoegd aan de [`menu.ps1`](menu.ps1)-entry |
| Lokaal geverifieerd met 180 controles over negen suites (20 nieuw): een werkmap wordt geschreven en teruggelezen met alle vier bladen in volgorde en hun rijen intact, een herhaalde run vervangt in plaats van toe te voegen, afwezige/lege/ontbrekende bronnen worden overgeslagen, niets te schrijven laat geen bestand achter, een te groot blad wordt afgekapt in plaats van door Excel afgekort, een direct gemachtigde Entra-groep wordt eenmaal getoond met haar echte leden, SharePoint-groepen worden aan `/sitegroups` overgelaten, en beide groepsbronnen delen één schema. **Nog niet geverifieerd tegen een live tenant** |

### 2026-09-25 (15)
| Wijziging |
|--------|
| Eerste volledige live run van [`scripts/Reporting/Get-SharePointPermissionsReport.ps1`](scripts/Reporting/Get-SharePointPermissionsReport.ps1): 130 webs, 2066 lijsten, 453 unieke scopes, 1554 toekenningen, 83 deellinks, 13 externe toekenningen, 111 `Everyone`-toekenningen. Drie fouten in de uitvoer zelf, allemaal gevonden door de geproduceerde CSV's te lezen in plaats van de logs |
| `-IncludeEffectiveAccess` leverde een leeg bestand op een tenant met 1554 toekenningen en meer dan duizend opgeloste leden. De guard was `if ($IncludeEffectiveAccess -and $EffectiveRows)`, en **een lege `List[object]` is falsy in PowerShell** — dus de test faalde al bij de allereerste rij en de lijst kon nooit gevuld worden, waardoor hij leeg bleef, waardoor de test bleef falen. Nu een expliciete `$null -ne`-controle |
| 121 van de 158 rijen "kon niet worden gelezen" waren één enkele verborgen systeemlijst, `Lijst met gebruikersgegevens` (template 112, de User Information List), op elke site. SharePoint weigert `/items` daarop met `400` bij elke `$select`-breedte, inclusief de smalste trede van de ladder. De items daarin zijn directoryrecords in plaats van inhoud, dus scopes op itemniveau betekenen daar niets voor een toegangsreview — de item-sweep slaat template 112 nu over en meldt dat, terwijl de eigen scope van de lijst nog wel wordt gerapporteerd |
| De overige 37 waren verouderd: foutrijen geschreven door de eerder onderbroken poging, door de hervatting meegenomen in de uiteindelijke CSV, hoewel die lijsten bij de nieuwe poging slaagden. Een mislukte unit wordt bewust ongemarkeerd gelaten zodat hij opnieuw wordt geprobeerd, maar niets verwijderde de oude rijen ervan. Detailrijen dragen nu de `UnitKey` die ze heeft geproduceerd, en een rij waarvan de unit als voltooid is gemarkeerd, wordt weggelaten wanneer de uiteindelijke CSV wordt geschreven — zodat het aantal onvolledigheden het bestand beschrijft dat de lezer opent |
| De samenvatting wordt nu opgebouwd uit de gepubliceerde detail-CSV in plaats van uit de gedeeltelijke, zodat de aantallen en het bestand overeenkomen |
| Lokaal geverifieerd met 158 controles over acht suites (26 nieuw): effectieve rijen worden één per opgeloste gebruiker uitgegeven met de groep waarlangs ze kwamen, een null-lijst wordt verdragen, achterhaalde foutrijen worden weggelaten terwijl nog steeds falende en sleutelloze behouden blijven, verder gaat er niets verloren, en de samenvatting telt alleen wat is gepubliceerd. Twee eerdere asserties bleken verkeerd tussen haakjes te staan — een ervan een valse pass — en zijn gecorrigeerd. **De fixes voor de bevindingen van deze run zijn zelf nog niet geverifieerd tegen een live tenant** |

### 2026-09-25 (14)
| Wijziging |
|--------|
| De tweede live run van [`scripts/Reporting/Get-SharePointPermissionsReport.ps1`](scripts/Reporting/Get-SharePointPermissionsReport.ps1) authenticeerde schoon — de controle op tokenrollen ving de replicatievertraging bij de eerste poging op en wachtte die uit, SharePoint en Graph accepteerden allebei hun tokens, en 130 webs werden ontdekt en gingen scannen. Daarna herhaalden zich twee fouten op scanniveau op elke site |
| `ConvertTo-PermissionRows` weigerde een lege collectie role assignments: een `Mandatory [object[]]`-parameter weigert `@()`, dus elke systeemlijst met unieke rechten maar zonder resterende role assignments (`User Information List`, `Converted Forms`, `Bibliotheek met onderhoudslogboeken`) faalde met `Cannot bind argument to parameter 'RoleAssignments'`. Opgelost met `[AllowEmptyCollection()]` — een scope zonder assignments levert terecht geen rijen op |
| Belangrijker nog: een onleesbare lijst role assignments was niet te onderscheiden van een lege. `Invoke-SPGet` slikt `403`/`404` in en geeft `$null` terug, wat `Get-SPCollection` omzet in een lege collectie — en een lege collectie leest als "niemand heeft rechten op deze scope". Het lezen van role assignments gebruikt nu `-ThrowOnDenied`, zodat een weigering een foutrij wordt die zegt dat de rechten onbekend zijn, in plaats van een stille bewering dat er geen zijn. Dit is de enige plek waar een 403 niet wordt overgeslagen, omdat het de enige plek is waar "niet mogen kijken" als bevinding zou worden misgelezen |
| De gallerylijsten (`Galerie van thema's`, `Galerie met basispagina's`) antwoordden `400 Bad Request` op de item-`$select`, omdat hun schema niet elk veld bevat dat erin wordt genoemd, en een 400 is niet iets wat opnieuw proberen oplost. De item-sweep stapt nu een ladder van vier treden af met steeds smallere `$select`-clausules totdat SharePoint er een accepteert; elke trede houdt `Id` en `HasUniqueRoleAssignments`, dus in het slechtste geval gaat een bestandsnaam verloren in plaats van de unieke scopes van de lijst. Alleen een 400 leidt tot versmallen — een weigering, een throttle of een view threshold antwoordt hetzelfde, hoe weinig velden er ook worden gevraagd |
| Lokaal geverifieerd met 132 controles over zeven suites (21 nieuw): een lege set assignments crasht niet meer en levert geen rijen op, een geweigerde leesactie gooit een fout met "unknown rather than empty", een echte lege `200` blijft van begin tot eind leeg, een gewone sweep slaat een 403 nog steeds over, elke trede van de ladder houdt de velden waar de scan van afhangt, en alleen een 400 versmalt. **De scanfase voorbij web 11 is nog steeds niet geverifieerd tegen een live tenant** |

### 2026-09-25 (13)
| Wijziging |
|--------|
| De eerste live run van [`scripts/Reporting/Get-SharePointPermissionsReport.ps1`](scripts/Reporting/Get-SharePointPermissionsReport.ps1) kwam langs SharePoint — de certificaatcredential werkte en de preflight meldde `SharePoint accepted the token (root web: ...)` — en faalde daarna op Graph met `401` bij het ophalen van sites. Oorzaak: het Graph-token werd direct na het toekennen van de app-rollen aangemaakt, voordat de toekenning was gerepliceerd, dus het had helemaal geen `roles`-claim. Graph beantwoordt zo'n token met `401`, niet `403`, en omdat het token zijn volle uur in de cache stond, kreeg elk van de zes nieuwe pogingen hetzelfde dode token terug |
| Tokens moeten zich nu bewijzen: `Get-ResourceToken` neemt `-RequiredRoles`, decodeert de uitgegeven JWT en weigert een token te cachen waarvan de `roles`-claim mist wat de run nodig heeft. Hij blijft opnieuw aanmaken (tot 15 pogingen, backoff begrensd op 20s) totdat de toekenning verschijnt, en faalt dan met de ontbrekende rol bij naam. Beide tokens worden vooraf gevalideerd — Graph op `Sites.Read.All` + `GroupMember.Read.All`, SharePoint op `Sites.FullControl.All` — zodat een replicatievertraging wordt uitgewacht voordat de scan begint, in plaats van pas na 130 sites te worden ontdekt |
| `Invoke-GraphGet` gooit nu bij een `401` het gecachte token weg en maakt eenmalig een nieuw aan, hetzelfde herstel dat `Invoke-SPGet` al had. Alleen het verzoek opnieuw proberen had nooit kunnen werken tegen een vergiftigde cache-entry |
| Een door de gebruiker opgegeven `-ClientId`-app wordt bewust **niet** op rollen gevalideerd: een werkende app kan bredere rollen hebben (`Directory.Read.All` in plaats van `GroupMember.Read.All`), en die afwijzen zou een valse fout zijn. De SharePoint-preflight vangt een app met werkelijk te weinig rechten nog steeds af |
| `Get-JwtClaim` geeft `$null` terug voor een leeg token in plaats van een parameter binding error te gooien, en `Disconnect-MgGraph` lekt zijn contextobject niet meer als losse `ClientId`/`TenantId`/`Scopes`-tabel na de samenvatting |
| Lokaal geverifieerd met 111 controles over zes suites (23 daarvan nieuw, die de echte `Get-ResourceToken` tegen een nep-tokenendpoint aansturen): een rol die laat aankomt wordt uitgewacht en alleen het token dat hem draagt wordt gecachet, een rol die nooit aankomt faalt luid zonder dat er iets wordt gecachet, de backoff groeit en blijft begrensd, en de caching blijft per resource geïsoleerd. **Het gecorrigeerde Graph-pad is nog niet geverifieerd tegen een live tenant** |

### 2026-09-25 (12)
| Wijziging |
|--------|
| [`scripts/Reporting/Get-SharePointPermissionsReport.ps1`](scripts/Reporting/Get-SharePointPermissionsReport.ps1) robuuster gemaakt voor lange tenant-brede runs. Een `401` kon nog steeds eindigen als foutregel per site: de handler per lijst gooide hem opnieuw op, maar de handler per web ving hem weer af, dus een credential die halverwege de run ophield te werken zou één foutregel per resterende site hebben geschreven — precies het faalpatroon dat de certificaatfix net had weggenomen. Beide handlers laten een 401 nu door en de run stopt |
| De parallelle item-lookups lazen het bearer-token één keer per bibliotheek in plaats van één keer per golf. Een bibliotheek met genoeg unieke scopes leeft langer dan een token, dus het staartstuk ervan zou zijn mislukt zonder enige aanwijzing waarom. Het token wordt nu vóór elke golf opnieuw gelezen |
| Het opsommen van items materialiseert niet langer een complete bibliotheek vóór het filteren. `Invoke-SPCollectionPaged` geeft elke pagina aan een callback en alleen items die echt een eigen scope hebben worden bewaard — een bibliotheek met een miljoen items kost nu één pagina geheugen in plaats van een miljoen levende objecten |
| Een paging-beveiliging toegevoegd: als SharePoint een identieke `nextLink` terugstuurde, was dat een oneindige lus tegen een live tenant; dat wordt nu gedetecteerd en gestopt |
| Checkpoint-sleutels zijn verhuisd van het JSON-statusbestand naar een append-only `.keys.partial.log`. Na elke lijst een gesorteerde lijst van alle voltooide sleutels herschrijven is kwadratisch; op een tenant met duizenden lijsten kostte het checkpointen meer dan het scannen. Een afgebroken laatste regel van een gekild proces wordt getolereerd — die eenheid wordt gewoon opnieuw gescand |
| Een mislukte CSV-schrijfactie (het deelbestand dat open staat in Excel) wordt vijf keer opnieuw geprobeerd en stopt daarna de run. Voorheen werd er een fout gegooid terwijl de eenheid al als voltooid was gemarkeerd, waardoor die regels definitief uit het rapport verdwenen |
| Een lijst die mislukt kost nu alleen die lijst, niet de rest van de site: foutafhandeling per lijst schrijft een foutregel, behoudt wat de lijst al had opgeleverd en laat de eenheid bewust ongemarkeerd zodat een hervatte run hem opnieuw probeert. Een mislukte item-sweep krijgt een eigen regel, want zonder die regel lijkt het alsof de lijst gewoon niets met unieke rechten had |
| Workers per item melden `401`/`403` niet langer als een lege set rechten — alleen `404` (item echt verwijderd tijdens de scan) betekent "geen rechten". Beweren dat een onleesbaar item geen rechten heeft is erger dan dat gewoon zeggen |
| Een schrijftest op de uitvoermap toegevoegd vóór het authenticeren, een afbreking wanneer discovery helemaal geen sites vindt, en een `trap` die de tijdelijke Full Control app-registratie opruimt bij elke onafgehandelde fout |
| De contexttabel van `Set-MgRequestContext` die naar stdout lekte onderdrukt, en de run sluit nu af met de vermelding of elke beoogde scope is gelezen of hoeveel er zijn gemist |
| Lokaal geverifieerd met 53 controles verdeeld over vier suites: parsing van principals/claims, consistentie van het CSV-regelschema (zes regelvormen, elk 26 kolommen), generatie van het certificaat en de ondertekende assertion, en HTTP-gedrag aangestuurd via een nep-transport — 401 breekt af na één herauthenticatie, 403/404 blijven per object, 429 wordt herhaald tot succes, paging-lussen worden doorbroken, vergrendelde bestanden worden opnieuw geprobeerd en het checkpoint-log overleeft een afgebroken regel. **Nog steeds niet geverifieerd op een live tenant** |

### 2026-09-25 (11)
| Wijziging |
|--------|
| Opgelost dat [`scripts/Reporting/Get-SharePointPermissionsReport.ps1`](scripts/Reporting/Get-SharePointPermissionsReport.ps1) een leeg rapport opleverde tegen een live tenant: alle 130 webs kwamen terug met `[SKIP] Web not accessible with the current permissions`. De tijdelijke App Registration authenticeerde met een client secret, en **SharePoint Online weigert elk app-only token dat met een secret is verkregen** — `401` met `x-ms-diagnostics: ... Unsupported app only token`. Graph accepteerde dezelfde credential, dus het opsommen van sites werkte en alleen de `_api`-aanroepen faalden, en daarom leek het een rechtenprobleem per site |
| De tijdelijke app krijgt nu een certificaat in plaats van een secret. Het wordt in het geheugen gegenereerd met `CertificateRequest`, geregistreerd als `keyCredential` en gebruikt om een RFC 7523 client assertion te ondertekenen — het komt nooit in de certificaatopslag of op schijf, dus een onderbroken run laat niets achter |
| `Invoke-SPGet` slikt `401` niet langer in samen met `403`/`404`. Een `401` is nooit per site — het is hetzelfde antwoord voor de hele tenant — en hem behandelen als "deze ene site is niet toegankelijk" is precies wat één credential-fout veranderde in 130 regels die lazen als bevindingen. Er wordt nu een fout gegooid, met de reden uit `x-ms-diagnostics` en, bij het secret-geval, wat je eraan moet doen |
| Een SharePoint-preflight toegevoegd: één aanroep tegen de tenant-root na het verbinden, voordat er iets wordt opgesomd. Of SharePoint de credential accepteert is één ja/nee voor de hele run, dus dat uitzoeken kost nu één request in plaats van een volledige sweep |
| `-ClientSecret` waarschuwt nu bij het opstarten dat het SharePoint-deel zal mislukken, en de documentatie zegt hetzelfde. Alternatieven met alleen Graph zijn overwogen en verworpen: Graph heeft geen endpoint voor rol-toewijzingen op webs, SharePoint-groepen, sitecollectiebeheerders of benoemde machtigingsniveaus, en zou één `/permissions`-aanroep per item nodig hebben in plaats van één `HasUniqueRoleAssignments`-sweep per lijst |
| Een verdwaalde `ClientTimeout RetryDelay MaxRetry`-tabel onderdrukt die `Set-MgRequestContext` aan het eind van elke run naar stdout schreef |
| Lokaal geverifieerd: 21 controles op de certificaatgeneratie en de ondertekende assertion, onder meer dat de handtekening klopt tegen de publieke sleutel van het certificaat, dat `x5t` overeenkomt met de SHA-1-hash ervan, en dat er niets naar `Cert:\CurrentUser\My` wordt geschreven. Het gecorrigeerde auth-pad zelf is **nog niet geverifieerd op een live tenant** |

### 2026-09-25 (10)
| Wijziging |
|--------|
| [`Convert-MarkdownToHtml.ps1`](scripts/Startup/Convert-MarkdownToHtml.ps1) gaf elke genummerde lijst weer als lege opsommingstekens. `$Matches` is één variabele per scope: de lijst-tak ving de itemtekst af en voerde daarna een tweede `-match` uit om te bepalen of de lijst genummerd was, en die tweede match gooide de vangst weg. Lijsten met streepjes bleven alleen heel omdat hun tweede match mislukte en `$Matches` met rust liet. Beide vangsten komen nu uit één match en het teken bepaalt het type zonder opnieuw te matchen |
| Een fenced code block dat was ingesprongen om binnen een genummerde stap uit te lijnen, hield die inspringing, dus wie het commando uit de pagina kopieerde, kopieerde de voorloopspaties mee. De eigen inspringing van de fence wordt nu van de inhoud gestript — en alleen die: een blok dat op kolom 0 is gefenced houdt elke spatie, en dat is wat de voorbeelduitvoer van het script nodig heeft |
| Geverifieerd op de opnieuw gegenereerde pagina: 36 lijstitems en **geen enkele** leeg, parseert nog steeds als XML, 29 tabellen en 19 code blocks intact, het ingesprongen commando komt er schoon uit, en de zeven code blocks die terecht met witruimte beginnen doen dat nog steeds |

### 2026-09-25 (9)
| Wijziging |
|--------|
| Je kunt nu vanuit een readme direct doorklikken naar het script dat hij beschrijft. Elke scriptnaam in de `Scripts`-tabel van een folder-readme linkte naar een sectie verderop op dezelfde pagina, nooit naar het bestand — dus de readme vertelde je wat een script deed, maar gaf je geen manier om het te openen. 172 links in 47 readmes wijzen nu naar het bestand, met een `([docs](#…))`-link ernaast voor de sectie die er eerst stond |
| 34 daarvan waren helemaal geen links: een scriptnaam in een tabelcel, tussen backticks, zonder iets erachter. Dat zijn nu ook bestandslinks |
| [`scripts/Startup/Test-MarkdownLinks.ps1`](scripts/Startup/Test-MarkdownLinks.ps1) toegevoegd, want links die nooit worden gecontroleerd zijn links die ongemerkt verrotten. Het loopt elke `.md` langs en faalt op twee dingen: een relatieve link naar een bestand dat er niet is (percent-encoded spaties eerst gedecodeerd, zoals GitHub ze serveert), en een anchor zonder kop erachter. Anchors worden opgelost zoals GitHub ze opbouwt, inclusief het `-1`/`-2`-achtervoegsel voor herhaalde koppen |
| Het vond drie anchors die nooit hadden gewerkt: `#watch-rdslivesps1` had een `s` te veel voor `### Watch-RDSLive.ps1`, en twee links in de Intune-readme gebruikten `#detect--remediate-…` waar de kop `### Detect- / Remediate-StuckWin32AppEnforcement.ps1` `#detect---remediate-…` oplevert — drie streepjes, omdat de slash verdwijnt en de spaties eromheen elk één streepje worden. Dat vindt niemand met het blote oog |
| Onzichtbare tekens worden zowel uit de kop als uit de link gestript voordat ze worden vergeleken. Zonder dat lijken de vier emoji-items in de inhoudsopgave van de root kapot: de kop en de link bevatten allebei een variation selector, en dat is geen letter en geen cijfer. GitHub's slugger byte voor byte nabootsen op tekens die niemand kan zien is niet het doel — vaststellen dat een link en een kop bij elkaar horen wel |
| Geverifieerd: 854 interne links in 71 markdown-bestanden worden allemaal opgelost, alle 181 bestanden parseren, en de scriptindex is actueel met 178 scripts. `L` toegevoegd aan het menu voor de linkcontrole, naast `X` voor de index |

### 2026-09-25 (8)
| Wijziging |
|--------|
| De Teams-procedure voor IT Glue bestaat nu ook als opgemaakte HTML-pagina, [`scripts/Device/Update-TeamsClient-ITGlue.html`](scripts/Device/Update-TeamsClient-ITGlue.html), om in IT Glue te plakken of af te drukken. Hij wordt **gegenereerd** door het nieuwe [`scripts/Startup/Convert-MarkdownToHtml.ps1`](scripts/Startup/Convert-MarkdownToHtml.ps1) in plaats van met de hand geschreven: dat document is in twee dagen zes keer gewijzigd, en een handgemaakte kopie zou de volgende ochtend al fout zijn geweest |
| De converter dekt wat deze documenten daadwerkelijk gebruiken — koppen, tabellen, fenced code blocks inclusief de ingesprongen exemplaren binnen genummerde stappen, blockquotes, beide soorten lijsten, horizontale lijnen, en inline code, vet, cursief en links — en geeft al het andere als tekst door in plaats van te gokken. `-Check` schrijft niets en eindigt met `1` wanneer de gecommitte pagina achterloopt op zijn markdown, en dat is wat een hook of pipeline zou aanroepen |
| Void-elementen worden zelfsluitend uitgevoerd, zodat de pagina zowel als XML als als HTML parseert. Zo is het ook geverifieerd, in plaats van door ernaar te kijken: de uitvoer parseert, en bevat 29 tabellen, 190 rijen, 19 code blocks en 46 koppen, met **geen enkele** tabel die een rij bevat die afwijkt van de breedte van de kop. Ook gecontroleerd: nergens in de weergegeven tekst is nog een `**`, backtick of `](` over, en de ✅/❌ en tekens met accenten overleven |
| Beide faalpaden van `-Check` doorlopen: een pagina die nog niet bestaat, en een markdown-bestand dat verder is gegaan — beide eindigen met `1` en de reden. De regel met de generatiedatum wordt buiten de vergelijking gehouden, zodat een ongewijzigd document geen verschil meldt |
| Toegevoegd als menutoets **M**, gedocumenteerd in [`scripts/Startup/readme.md`](scripts/Startup/readme.nl.md), en [`scripts/INDEX.md`](scripts/INDEX.md) opnieuw gegenereerd — het toevoegen van een script had hem verouderd gemaakt, wat `Update-ScriptIndex.ps1 -Check` meldde |

### 2026-09-25 (7)
| Wijziging |
|--------|
| De leesbare delen van een oudere IT Glue-versie van dezelfde procedure samengevoegd in [`Update-TeamsClient-ITGlue.md`](scripts/Device/Update-TeamsClient-ITGlue.md): de beschrijving in één zin van wat de procedure dekt, en de ✅/❌-vorm voor "past dit script bij dit ticket", inclusief de twee gebruikersklachten die die versie noemde en de onze niet — Teams die blijft hangen bij het opstarten en Teams die onverwacht afsluit |
| De twee versies waren het oneens over wie de update mag uitvoeren — de oudere legt het op niveau 1, de onze op niveau 2 — en daar heeft een servicedesk minder aan dan aan elk van beide antwoorden afzonderlijk. Het algemene niveau is vervangen door een "wie mag wat"-tabel die per actie een niveau toekent: controleren blijft niveau 1, de update en de reparaties zitten op niveau 2, en de drie switches die de handtekeningcontrole overslaan of de Windows Installer-database bewerken zitten op niveau 3. Het escalatiebeleid wijzigen is nu één tabel, niet het document opnieuw doorlezen |
| Bewust niet samengevoegd, gemeten tegen het script in plaats van op het oog beoordeeld: de parametertabel van die versie dekt 8 van de 16 parameters, stelt dat classic Teams nooit wordt aangeraakt (`-RemoveClassicTeams` doet precies dat), en toont twee voorbeeldregels uitvoer die het script niet produceert — `Found MSTeams ...` en `Teams installation completed` |
| Nummeringscorrectie: twee items hadden allebei het label `(4)`. De IT Glue-synchronisatie is nieuwer dan het scriptindex-item erboven, dus die is nu `(6)` en staat in de volgorde waarin het werk is gedaan |

### 2026-09-25 (6)
| Wijziging |
|--------|
| Het IT Glue-document is weer gelijkgetrokken met het script, gecontroleerd door de tekst te vergelijken met het parameterblok in plaats van door hem te lezen: `-BootstrapperUrl` en `-SkipSignatureCheck` ontbraken helemaal, en in de NinjaOne-variabelentabel ontbraken `removeWebRtcRedirector`, `clearOrphanedAddInRegistration`, `skipSignatureCheck` en `webRtcUrl`. Alle drie de documenten dekken nu alle 16 parameters, en de variabelentabel alle 16 omgevingsvariabelen |
| Diezelfde vergelijking vond een echt gat in het script: elk ander tekstveld kon via een NinjaOne-variabele worden ingesteld, behalve `bootstrapperUrl`, die simpelweg nooit werd gelezen. Een beheerder die hem instelde, zou hem stilzwijgend genegeerd zien worden. Hij wordt nu gelezen, samen met `webRtcUrl` |
| Twee uitspraken in het IT Glue-document klopten niet meer. "Het raakt classic Teams niet aan" klopt alleen zonder `-RemoveClassicTeams`, en de samenvatting in gewone taal beloofde nog dat bij een update elke kopie van de add-in wordt verwijderd - die sweep is nu afhankelijk van of er een vervanging kan worden geïnstalleerd |
| Een niveau 3-stappenplan toegevoegd voor de `1612` + `1638`-deadlock waar de productiehost tegenaan liep: wat elke code betekent, het alleen-lezen commando dat vertelt of Windows Installer zijn gecachte MSI nog heeft, welke van de twee uitkomsten `-ClearOrphanedAddInRegistration` nodig heeft, en de opmerking dat Teams starten en Outlook herstarten een gebruiker in de tussentijd de vergaderknop teruggeeft |

### 2026-09-25 (5)
| Wijziging |
|--------|
| Een script vinden op GitHub betekende raden onder welke van de 56 workload-mappen het stond en readmes openen tot het opdook. Er is nu één pagina die dat beantwoordt: [`scripts/INDEX.md`](scripts/INDEX.md) somt alle 176 scripts van A tot Z op met een link naar het bestand, een link naar de readme van de map, en wat het doet — Ctrl-F in plaats van zoeken |
| De pagina wordt **gegenereerd**, door het nieuwe [`scripts/Startup/Update-ScriptIndex.ps1`](scripts/Startup/Update-ScriptIndex.ps1), zodat hij niet kan afdrijven van de bestanden zoals een met de hand bijgehouden tabel dat doet. `-Check` meldt een verouderde index zonder te schrijven (exit `1`), en dat is wat een hook of pipeline zou aanroepen; een run die de pagina actueel aantreft schrijft helemaal niets |
| Beschrijvingen komen uit de scripts zelf: het `.SYNOPSIS`-blok, samengevoegd over de regels waarover het doorloopt in plaats van alleen de eerste regel te nemen, wat halve zinnen opleverde zoals "Grant Full Access and/or Send As delegate rights on one mailbox, a CSV list of" in de tabel. Waar een synopsis opent met een zin en daarna zijn gevallen opsomt, blijft de inleiding behouden en wordt de lijst er niet achteraan meegesleept |
| Voor de oudere scripts zonder `.SYNOPSIS` wordt in plaats daarvan een `#`-commentaarblok bovenaan gebruikt — maar alleen een echte header. Een enkele commentaarregel direct boven code beschrijft die regel, niet het script: `# URL van de theme` boven een `$ThemeUrl`-toewijzing werd als beschrijving gelezen, en dat is in een tabel erger dan een lege cel |
| De acht scripts die nog steeds niets hadden kregen een echte `.SYNOPSIS` in plaats van een lege cel: [`add-lock.ps1`](scripts/Intune/Desktop/Add%20Lockscreen%20to%20start%20and%20desktop/add-lock.ps1), [`add-shortcut-lock.ps1`](scripts/Intune/Desktop/Add%20Lockscreen%20to%20start%20and%20desktop/add-shortcut-lock.ps1), [`logic-permissies.ps1`](scripts/Graph/logic-permissies.ps1), [`Test-OpenVpnDiagnostics.ps1`](scripts/Device/Test-OpenVpnDiagnostics.ps1), [`Deploy-OfficeTheme.ps1`](scripts/Custom%20Scripts/Intune/Desktop/Deploy-OfficeTheme.ps1), [`Restart-Time-Sync.ps1`](scripts/Device/Time%20sync/Restart-Time-Sync.ps1), [`Test-PowerShellSyntax.ps1`](scripts/Startup/Test-PowerShellSyntax.ps1) en [`functies.ps1`](scripts/Startup/functies.ps1). Alle 176 scripts beschrijven zichzelf nu, dus de index heeft geen sectie "zonder beschrijving" meer |
| De twee scripts gedocumenteerd die in geen enkele readme werden genoemd: [`Phising-rollout.ps1`](scripts/Entra/Phising-rollout.ps1) in [`scripts/Entra/readme.md`](scripts/Entra/readme.nl.md) (de tweerichtingssynchronisatie tussen de uitrol van phishing-bestendige MFA en de groepen met registraties, wat als geregistreerd telt en waarom de standaard een AAGUID-filter is) en [`Get-FSlogix-errors.ps1`](scripts/RDS/Get-FSlogix-errors.ps1) in [`scripts/RDS/readme.md`](scripts/RDS/readme.nl.md) (wat de FSLogix-diagnose verzamelt en dat die op de sessiehost moet draaien). De header wees nog naar een bestandsnaam die niet meer bestaat en noemde een echte klant in het voorbeeld; beide gecorrigeerd |
| De `Menu`-tabel in de root was uit de pas gaan lopen met [`menu.ps1`](menu.ps1) — `I`, `T`, `S` en `P` ontbraken. Gesynchroniseerd, en `X` toegevoegd voor de indexgenerator, die ook in de Startup-readme en de repository-boom staat |
| Geverifieerd: alle 176 bestanden parseren; de generator is idempotent (een tweede run meldt "already up to date" en schrijft niets); `-Check` eindigt met `0` wanneer de index actueel is; elke markdown-link in de repository wordt opgelost, percent-encoded mapnamen inbegrepen; en [`f.ps1`](f.ps1) vindt zowel het nieuwe script als de nieuw beschreven scripts nog steeds |
| Nummeringscorrectie: twee items hieronder hadden allebei het label `(3)`. Hernummerd naar de volgorde waarin het werk werkelijk is gedaan |

### 2026-09-25 (4)
| Wijziging |
|--------|
| Correctie op het vorige item: de `1638` op de vergader-add-in werd **niet** veroorzaakt doordat `-Force` de client downgradede. Gemeten op de host zelf was de geregistreerde add-in `1.25.28902` en de MSI die werd geïnstalleerd `1.26.21803` - nieuwer, en toch geweigerd. Deze MSI weigert te installeren zolang er een andere kopie van de add-in geregistreerd is, welke versie dat ook is. De versievergelijking die in de vorige wijziging is toegevoegd zou de fout dus niet hebben voorkomen; de beveiliging vraagt nu of er een registratie de uninstall heeft overleefd, en dat is wat het werkelijk bepaalt |
| `-ClearOrphanedAddInRegistration` is de uitweg uit de toestand waarin die host verkeert. Een uninstall die `1612` antwoordt betekent dat Windows Installer de gecachte MSI kwijt is die het nodig heeft en het product met geen enkel ondersteund middel meer kan verwijderen, terwijl de registratie elke herinstallatie blijft weigeren. De switch laat de installer dat ene product vergeten: de sleutels onder `Installer\Products`, `Installer\Features` en `Installer\UserData\S-1-5-18\Products`, de vermelding onder de upgrade code, en de vermelding in Programma's en onderdelen. Wat MsiZap vroeger deed, beperkt tot één product, pas nadat msiexec heeft bewezen dat het niet kan, standaard uit, en elke sleutel via `ShouldProcess` |
| Om die sleutels te vinden is de ProductCode nodig als Windows Installer's "packed" GUID van 32 tekens. Die transformatie is gevalideerd voordat er iets mee naar sleutels werd gewezen om te verwijderen: van 57 uninstall-vermeldingen met een GUID als naam op een werkstation kwamen de 32 met machinebrede productgegevens allemaal uit op een bestaande packed sleutel met een identieke `DisplayName`, en de 25 die dat niet deden zijn installaties per gebruiker onder de eigen SID van de gebruiker |
| Alleen-lezen geverifieerd tegen drie echte producten: elk levert drie productsleutels op plus precies één upgrade code-vermelding, en het opgebouwde pad is leesbaar zoals het er staat. Een ongeldige productcode geeft niets terug en een onbekend product geeft geen sleutels, dus de opschoning kan niet in het wilde weg afgaan. **Niet getest:** de verwijdering zelf, en de herinstallatie die erop zou moeten volgen |

### 2026-09-25 (3)
| Wijziging |
|--------|
| [`scripts/Reporting/Get-SharePointPermissionsReport.ps1`](scripts/Reporting/Get-SharePointPermissionsReport.ps1) toegevoegd — een uitputtend, alleen-lezen rechtenrapport voor SharePoint Online: sitecollectiebeheerders, rol-toewijzingen op webs inclusief onderbrekingen van overerving, SharePoint-groepen met hun volledige lidmaatschap, rol-toewijzingen op lijsten en bibliotheken, elke map en elk item met een unieke scope, deellinks met hun soort, externe/gast-principals, `Everyone`-toekenningen, en toekenningen aan Entra-groepen uitgewerkt tot transitief lidmaatschap. Vier CSV's: detail, samenvatting per site, groepslidmaatschap, en — achter `-IncludeEffectiveAccess` — één regel per uitgewerkte gebruiker per scope met de groep waarlangs de toegang loopt |
| Overerving wordt gevolgd zoals SharePoint die modelleert: een item wordt alleen als eigen scope gerapporteerd wanneer `HasUniqueRoleAssignments` true is, dus de CSV is een kaart van de rechtenstructuur in plaats van een regel per bestand. Site-discovery is bewust redundant — Graph `getAllSites`, daarna subsites via zowel Graph als SharePoint REST (`/_api/web/webs`), ontdubbeld op URL — omdat Graph klassieke subwebs weglaat |
| Authenticatie moest app-only worden: rol-toewijzingen zijn via Graph helemaal niet leesbaar, en vallen ook niet onder de Read/Write/Manage-applicatierollen van SharePoint — alleen `Sites.FullControl.All` kan ze opsommen. Het script meldt zich één keer interactief aan, maakt een kortlevende App Registration met die rol plus Graph `Sites.Read.All` en `GroupMember.Read.All`, en verwijdert die bij het afsluiten weer. Ondanks de Full Control-rol doet het alleen `GET`: het schrijft nooit en wijzigt nooit een recht. `-ClientId`/`-TenantId` met een secret of certificaat slaat de tijdelijke app over |
| Hervatbaar zoals de andere lange SharePoint-scans: een checkpoint per voltooide lijst, met als sleutel een hash van de scanparameters, zodat een onderbroken tenant-run verdergaat in plaats van opnieuw te beginnen; `-Restart` gooit het weg. Checkpoint-bestanden worden pas opgeruimd zodra de definitieve CSV's zijn geschreven, dus hun aanwezigheid is zelf het signaal dat een run is onderbroken |
| Gedocumenteerd in [`scripts/Reporting/readme.md`](scripts/Reporting/readme.md) (dekking, authenticatie, de vier uitvoerbestanden, checkpoints, volledige parametertabel, voorbeelden), toegevoegd aan de repository-boom in de root en aan [`menu.ps1`](menu.ps1) onder Reporting als `P` — dat ook vraagt naar tenant of één site, scope, en of de effective-access-CSV moet worden geschreven |
| De repository-boom vermeldde ook dit script niet, en [`Remove-SharePointFileVersionsByDate.ps1`](scripts/Reporting/Remove-SharePointFileVersionsByDate.ps1) evenmin; beide staan er nu in |
| **Niet door mij getest**: dit script is in deze sessie niet tegen een live tenant uitgevoerd — alleen de syntax is gecontroleerd. Het pad met de tijdelijke App Registration, de throttling-retries en het hervatten via checkpoints zijn hier niet geverifieerd en moeten op een pilot-tenant worden doorlopen, te beginnen met `-SiteUrl` en `-Scope Site`, vóór een tenant-brede run |

### 2026-09-25 (2)
| Wijziging |
|--------|
| Een add-in die geregistreerd is maar waarvan de bestanden weg zijn, telt niet langer als geïnstalleerd. Dat is precies de toestand die de mislukte run hierboven achterliet, en het script zou daarop hebben geantwoord met "Teams is up to date - nothing to do": de beslissing om werk te doen keek alleen naar de vermelding in Programma's en onderdelen, terwijl de DLL-controle die dit opmerkt alleen rapporteerde |
| [`Update-TeamsClient.ps1`](scripts/Device/Update-TeamsClient.ps1) verwijdert een werkende vergader-add-in niet langer voordat het weet dat het een vervanging kan installeren. Een `-Force`-run in productie verwijderde in stap 6 elke kopie en faalde daarna in stap 8 met `1638`, waardoor de sessiehost helemaal geen add-in meer had. De sweep is verplaatst naar stap 8, achter de versievergelijking: een oudere MSI dan de geregistreerde add-in betekent nu dat de sweep en de installatie worden overgeslagen en dat de werkende add-in precies blijft zoals hij is |
| Daarvoor moesten drie dingen samenvallen, en alle drie worden nu afgehandeld. `-Force` op een host waarvan de build nieuwer is dan de gepubliceerde is een **downgrade**, en de versiecontrole waarschuwt daar nu met zoveel woorden voor. Een uninstall van de add-in die `1612` antwoordt betekent dat Windows Installer zijn bron kwijt is, dus wordt het opnieuw geprobeerd met de eigen gecachte MSI onder `C:\Windows\Installer` (via `Installer\UserData\S-1-5-18\Products\*\InstallProperties`, `LocalPackage`); als die ook weg is, meldt de run dat de registratie niet kan worden verwijderd en wat dat tot gevolg zal hebben. Een `1638` op de add-in is nu een waarschuwing in plaats van een afbreking, zodat de verificatie nog steeds draait en meldt waar Outlook werkelijk mee achterblijft |
| De preflight toont de versie van de geregistreerde add-in in plaats van alleen "is installed" - dat ene getal was de hele diagnose van de fout, en het was het enige dat niet op het scherm stond |
| De AppLocker-regel toont niet langer een lege samenvatting wanneer `SrpV2` bestaat zonder regelverzamelingen eronder (zoals op de productiehost): hij zegt "no rule collections configured, so it blocks nothing" |
| Geverifieerd: het opzoeken van het gecachte pakket tegen echte geïnstalleerde producten, en dat vragen naar een product dat deze machine niet heeft niets teruggeeft zonder een fout te gooien; de versiebeveiliging in alle vier combinaties (ouder, nieuwer, gelijk, onleesbaar); de AppLocker-regel bij een lege verzameling. **Niet getest:** de retry met `msiexec /x <cached msi>` en het waarschuwingspad bij `1638` op een live host |

### 2026-09-25
| Wijziging |
|--------|
| [`Update-TeamsClient.ps1`](scripts/Device/Update-TeamsClient.ps1) roept niet langer loos alarm over AppLocker. De controle op SlimCore-blokkades waarschuwde zodra `HKLM:\SOFTWARE\Policies\Microsoft\Windows\SrpV2` bestond — en dat is zo in elke vloot die ooit ook maar één Exe-regel heeft geschreven — dus de waarschuwing ging af op machines waar helemaal niets werd geblokkeerd. Een controle die altijd afgaat is een controle die niemand leest |
| Het beleid wordt nu gelezen in plaats van alleen gedetecteerd, op de drie punten die bepalen of het de MSIX kan tegenhouden: alleen de verzameling voor packaged apps (`Appx`) is van toepassing, omdat een MSIX nooit de `Exe`/`Msi`/`Script`/`Dll`-regels tegenkomt; een verzameling met regels waarvan de afdwinging *niet geconfigureerd* is, wordt volgens Microsoft toch afgedwongen, en alleen een expliciete `EnforcementMode = 0` laat alles door; en er wordt helemaal niets afgedwongen zolang de Application Identity-service (`AppIDSvc`) is gestopt, wat nu hardop wordt gezegd in plaats van het in de een of andere richting aan te nemen |
| Het rapport is iets waar een technicus mee aan de slag kan: het registerpad, de modus per verzameling, de status van de service en de eerste vijf `Appx`-regelnamen met hun actie. Een regel die de pakketten al op naam toestaat wordt gemeld als `[ OK ]`; een regel die alles toestaat wat is ondertekend door `O=MICROSOFT CORPORATION` wordt gemeld als waarschijnlijk voldoende, met de opmerking om te controleren dat hij niet is ingeperkt tot één productnaam |
| Een beleid dat op een sessiehost wordt gevonden, wordt nu benoemd als een `[SKIP]`-referentieregel in plaats van verborgen: het blokkeert daar niets, omdat het klaarzetten op het endpoint gebeurt, maar het is meestal hetzelfde GPO — dus wat de moeite van controleren waard is, is of het ook de endpoints bereikt |
| Elke tak doorlopen tegen een gestubde beleidsboom: een afgedwongen `Exe`-verzameling zonder `Appx`-verzameling levert geen blokkade op (het oude fout-positief, verdwenen); een afgedwongen `Appx`-verzameling zonder passende allow-regel waarschuwt met pad en aantal regels; allow-regels voor expliciet SlimCore en voor uitgever Microsoft leveren hun twee verschillende opmerkingen op; `EnforcementMode = 0` leest als alleen audit; afdwinging-niet-geconfigureerd-met-regels leest als afgedwongen; zeven regels tonen er vijf en `... and 2 more`; een ontbrekende `SrpV2`-sleutel levert niets op. Bevestigd dat het stil blijft op deze machine, die geen AppLocker-beleid heeft. **Niet getest** tegen een live afgedwongen AppLocker-beleid op een echt endpoint |
| Bekende beperking, gedocumenteerd in plaats van verborgen: de match op allow-regels is een tekstmatch op de XML van de regel, dus een brede regel die Microsoft noch de pakketten noemt (`PublisherName="*"`) zou SlimCore in werkelijkheid doorlaten, maar wordt toch als blokkade gemeld. De regelnamen die ernaast worden getoond zijn wat daarover de doorslag geeft |

### 2026-09-24
| Wijziging |
|--------|
| [`Update-TeamsClient.ps1`](scripts/Device/Update-TeamsClient.ps1) beantwoordt de vraag waar de inventarisatie geen antwoord op had: de preflight leest nu de `Microsoft Teams VDI`-events uit het Application-log op elke session host — niet alleen met `-AvdOptimizations` — en vertaalt de codes aan de hand van Microsofts tabel met verbindingsfouten, zodat een gewone `-CheckOnly` meldt of gebruikers daadwerkelijk geoptimaliseerd zijn in plaats van alleen of de onderdelen geïnstalleerd zijn |
| `24002`/`24010` betekenen dat de gebruiker op SlimCore zit, `16002` dat een endpoint nog steeds geen plugin heeft, `16389`/`10083`/`1951` dat beleid op het endpoint de MSIX blokkeert. Een `errc` van nul staat bewust niet in de tabel: die betekent dat die fase geen fout gaf, en "OK" tonen naast een echte fout in de andere fase zou een leugen zijn |
| De query gebruikt `-FilterXPath`, omdat `Get-WinEvent -FilterHashtable @{ ProviderName = ... }` een fout gooit als de provider nog nooit een event heeft geschreven — en dat is de normale situatie op een gezonde niet-VDI-machine. Gemeten: 357 ms en een zachte fout als hij ontbreekt, 104 ms als hij aanwezig is |
| Nieuwe `-RemoveWebRtcRedirector` verwijdert de oude optimalisatie, die op 1 oktober 2026 met pensioen gaat. Sluit `-AvdOptimizations` uit en wordt al vóór de UAC-prompt geweigerd, hergebruikt het `msiexec /x` + verouderde-`1605`-vermelding-pad dat al bewezen is voor classic Teams, en laat `IsWVDEnvironment` staan omdat SlimCore die vlag ook nodig heeft. Standaard uit: een endpoint dat geen SlimCore kan en de redirector niet meer vindt, valt stilletjes terug op het renderen van media op de session host |
| Beide documenten gecorrigeerd op de plekken waar ze een technicus nog vertelden SlimCore op de session host te zoeken |

### 2026-09-20 (8)
| Wijziging |
|--------|
| "De add-in laadt nog steeds niet" krijgt nu een antwoord in plaats van een status. Een registratie die aanwezig is maar niet laadt, wordt getoetst aan de drie oorzaken die in `LoadBehavior` zelf geen spoor achterlaten, elk gemeld als een `why:`-regel: een bitness-verschil tussen Outlook en de geregistreerde loader, Outlook dat de add-in in zijn resiliency-lijsten `DisabledItems`/`CrashedAddins` heeft geparkeerd, en een group policy die het laadgedrag van de gebruiker overschrijft |
| De resiliency-controle decodeert de binaire waarden in de hive van die gebruiker en matcht op het pad van de add-in, zodat hij de ene oorzaak meldt die een technicus uit `LoadBehavior` helemaal niet kan aflezen — Outlook schakelt een gecrashte add-in uit en houdt hem uitgeschakeld, en daarom blijft het vinkje terugzetten niet plakken |
| Als niets op de machine het blokkeert, zegt hij dat ook, en ook dat is een antwoord: wat overblijft is een volledige herstart van Outlook en een gebruiker die minstens één keer bij Teams heeft aangemeld |
| Beide detecties uitgeprobeerd: een x86-loaderpad tegenover deze x64-Office levert de bitness-reden op, en een geplante binaire `CrashedAddins`-waarde wordt gedecodeerd en gemeld. Een gezonde registratie levert geen `why:`-regel op |

### 2026-09-20 (7)
| Wijziging |
|--------|
| Een volledige herinstallatie verwijdert nu **elke** kopie van de meeting add-in voordat de nieuwe wordt geïnstalleerd, niet alleen de kopie die de MSI kent: de machinebrede map, de mappen per profiel onder `%LOCALAPPDATA%\Microsoft\TeamsMeetingAdd-in`, en de COM-registraties per gebruiker in elke geladen hive |
| Daarmee is de cirkel rond de `LoadBehavior 2` waar dit script al twee dagen achteraan zit gesloten. Een kopie die bij een herinstallatie achterblijft, is precies wat een registratie per gebruiker wordt die de verse machinebrede overschaduwt terwijl hij naar bestanden wijst die niet meer bestaan — zo is `admin` geregistreerd geraakt tegen add-in `1.24.19202` |
| `Get-TeamsAddInFolder` geverifieerd op dit apparaat: hij vindt de echte kopie per profiel. Het `-WhatIf`-plan toont dat de map en beide CLSID-weergaven vóór de herinstallatie worden verwijderd. Het verwijderen zelf hergebruikt mechanismen die al live bewezen zijn in de tests voor classic Teams en reparatie, maar de opruimronde als geheel draait voor het eerst op een productiehost |

### 2026-09-20 (6)
| Wijziging |
|--------|
| Een controle gecorrigeerd die op de verkeerde plek zocht: het script waarschuwde `SlimCore packages not found` op session hosts, maar Microsoft zet SlimCore klaar **op het endpoint**, niet op de VM — *"Step 3: SlimCore MSIX staging and registration on the endpoint ... the plugin silently executes this step, without user or admin intervention"*. De waarschuwing was ruis op elke session host, en een controle die op de verkeerde plek zoekt faalt niet, die liegt |
| Het rapport houdt nu rekening met de context. Op een session host bevestigt het de Teams-build tegen het gedocumenteerde minimum `24193.1805.3040.8975` en meldt het dat SlimCore op het endpoint hoort. Op een endpoint meldt het of de pakketten klaargezet zijn, en controleert het de drie beleidsregels die volgens Microsoft dat klaarzetten blokkeren, elk met de Teams-foutcode die erbij hoort: `BlockNonAdminUserInstall` (16389), `AllowAllTrustedApps` (15615) en AppLocker (10083) |
| Ook de versievraag van vorige week beslecht: Windows App for Windows `2.0.352.0` is het gedocumenteerde minimum op het endpoint, en de klassieke Remote Desktop-client wordt hiervoor helemaal niet meer ondersteund |
| Robuustheid: MSI-exitcode `1641` (geslaagd, herstart al gestart) telde als fout en brak de run af. Die telt nu als geslaagd met een gemarkeerde herstart, net als `3010` |
| Aan beide kanten geverifieerd: dit endpoint meldt `Microsoft.Teams.SlimCoreVdiHost.win-x64 2026.31.1.16`; met een nagebootste `RDInfraAgent` verschijnt in plaats daarvan de tekst voor de session host; de drie blokkades zijn uitgeprobeerd tegen gestubde registry-leesacties |

### 2026-09-20 (5)
| Wijziging |
|--------|
| Een schone productierun bevestigde drie eerdere fixes op een echte session host: de redirector ter plekke gerepareerd (`The download is the installed version (1.56.2603.20001)`, dus de vorige run heeft echt 1.54 → 1.56 geüpgraded), de add-in na het provisionen gevonden in het klaargezette pakket, en de hele flow eindigde met exit `0` |
| Hij bracht ook de ene resterende waarschuwing in kaart: `BAKKERPARTNERS\admin` heeft een registratie die wijst naar add-in `1.24.19202`, een kopie per gebruiker die allang weg is en een prima gezonde machinebrede `1.26.21803` overschaduwt. `-RepairOutlookAddIn` (Ninja-variabele `repairOutlookAddIn`) ruimt die verouderde `Classes\CLSID\{19A6E644-...}`-sleutel nu op en zet `LoadBehavior` terug op 3, zodat COM weer naar de machinebrede registratie verwijst |
| Hij grijpt alleen in als die machinebrede registratie gezond is — de schaduw weghalen zonder dat er iets achter zit, zou de gebruiker slechter af laten zijn — en hij staat standaard uit, omdat hij in de hive van een andere gebruiker schrijft. Het telt als werk, dus `-CheckOnly` meldt het en `-Quiet` laat het zien |
| Getest tegen geplante sleutels in beide registry-weergaven: `-WhatIf` plant beide acties, een toegepaste run ruimt de CLSID-sleutels op, zet `LoadBehavior` op 3 en eindigt met exit `0`. Niet getest: of Outlook de add-in daarna voor die gebruiker ook echt laadt — dat is de volgende productierun |

### 2026-09-20 (4)
| Wijziging |
|--------|
| "Ik zie hem nog niet op alle profielen geladen" was een zichtbaarheidsgat, niet alleen een Teams-probleem: een profiel waarvan de hive niet gemount is, kan helemaal niet gelezen worden, en het script liet het gewoon weg — waardoor een onleesbaar profiel en een gezond profiel er in de uitvoer identiek uitzagen. Het noemt die profielen nu bij naam, met wat het voor ze betekent: met een gezonde machinebrede registratie pakken ze de add-in op bij de eerste start van Outlook, zonder die is er niets om op terug te vallen |
| Het verdient het om het ronduit te zeggen, omdat het bepaalt of er iets te repareren valt: een profiel dat niet aangemeld is, is niet kapot. De machinebrede registratie dekt gebruikers zonder eigen staat per gebruiker; alleen een gebruiker die al een eigen registratie heeft (uitgeschakeld, of wijzend naar een verwijderde DLL) blijft hem overschaduwen |
| Beide meldingen geverifieerd tegen gestubde profiellijsten. Hier niet geverifieerd: het mounten van een niet-gemounte hive om een afgemeld profiel te inspecteren of te repareren — `reg load` vereist rechten die dit werkstation niet heeft, dus dat mechanisme is bewust niet gebouwd op een ongeteste aanname |

### 2026-09-20 (3)
| Wijziging |
|--------|
| Een vraag beantwoord waar het script geen antwoord op had: **waarom** een account `LoadBehavior 2` toont. Outlook vindt de add-in via `Classes\CLSID\{19A6E644-...}\InprocServer32`, en een registratie per gebruiker in `HKCU\SOFTWARE\Classes` gaat vóór de machinebrede — dus een gebruiker blijft de kopie uit zijn eigen profiel laden, zelfs nadat een `ALLUSERS=1`-installatie in `Program Files (x86)` terechtkomt. Gemeten op een apparaat: de class verwijst naar `%LOCALAPPDATA%\Microsoft\TeamsMeetingAdd-in\<version>\x64\Microsoft.Teams.AddinLoader.dll` |
| Het script bepaalt dat pad nu per aangemelde gebruiker en meldt de twee gevallen apart, omdat ze een andere fix nodig hebben: de add-in uitgeschakeld maar de DLL aanwezig (vinkje terugzetten) tegenover een registratie die naar een DLL wijst die weg is (het vinkje blijft niet staan — hij moet voor die gebruiker opnieuw geïnstalleerd worden). De gerichte opzoeking over de geladen hives kost ~100 ms |
| Getest met een geplante registratie die naar een ontbrekende DLL wijst, zonder de echte aan te raken |

### 2026-09-20 (2)
| Wijziging |
|--------|
| Derde productiefout op dezelfde session host, derde fix: `Uninstall of Teams Machine-Wide Installer failed (exit code 1605)`. 1605 betekent "deze actie is alleen geldig voor producten die momenteel geïnstalleerd zijn" — de vermelding in Programma's en onderdelen heeft het product overleefd, wat vaak gebeurt zodra de nieuwe Teams-bootstrapper over een machine is gegaan |
| In dat geval valt er niets te verwijderen, maar door de verouderde vermelding zou het script bij elke run classic Teams blijven melden, dus verwijdert het nu in plaats daarvan de registry-vermelding en gaat het verder. Live getest: een echte `msiexec /x` tegen een onbekende productcode geeft 1605, de run waarschuwt, verwijdert een geplante verouderde vermelding, verifieert schoon en eindigt met exit `0` |
| De objecten voor de uninstall-vermeldingen dragen nu hun `RegistryPath` en `UninstallString` mee, en dat maakt die opruiming mogelijk |

### 2026-09-20
| Wijziging |
|--------|
| De tweede productiefout op een session host opgelost: `WebRTC Redirector install failed (exit code 1638)`. Die MSI houdt over versies heen één ProductCode aan, dus `msiexec /i` over een bestaande installatie weigert met "er is al een andere versie van dit product geïnstalleerd" in plaats van te upgraden — en `-Force` loopt daar recht in op elke host die de redirector al heeft |
| Het script leest nu de ProductVersion van de download en beslist: dezelfde versie → ter plekke repareren (`REINSTALL=ALL REINSTALLMODE=vomus`), een andere versie → eerst de oude verwijderen, dan installeren. Een `1638` die er toch doorheen glipt, wordt gemeld als "de bestaande blijft staan" in plaats van de hele run te laten mislukken |
| Gemeten tijdens het fixen: `aka.ms/msrdcwebrtcsvc/msi` levert nu `1.56.2603.20001`, terwijl op die host `1.54.2408.19001` geïnstalleerd was — dit was dus een geweigerde upgrade, geen dubbele installatie. Beide paden worden onder `-WhatIf` correct gepland; geen van beide msiexec-aanroepen is al echt uitgevoerd, en dat staat met zoveel woorden in de documentatie |
| Ook expliciet vastgelegd: een geïnstalleerde redirector wordt door een normale run **niet** stilletjes geüpgraded. Alleen `-Force` vervangt hem. Nu WebRTC op 1 oktober 2026 zijn ondersteuning verliest, is dat bewust houden beter dan automatisch een onderdeel upgraden dat op zijn retour is |

### 2026-09-18 (4)
| Wijziging |
|--------|
| [`Get-DistributionGroupMembers.ps1`](scripts/Exchange/Get-DistributionGroupMembers.ps1) — `-Member "*.verizon.com"` matcht nu een domein **en al zijn subdomeinen** (`.verizon.com` en `*@*.verizon.com` zijn hetzelfde). Zonder de `*.` vooraan blijft het filter bij dat ene domein, dus `@be.verizon.com` reikt nog steeds bewust niet tot `@us.verizon.com` |
| De run zegt welke van de twee hij doet — *"scanning N list(s) for members on verizon.com and its subdomains"* — want een filter waarvan je de reikwijdte moet raden, is een filter dat je in een klantrapport niet kunt vertrouwen |
| Er wordt gematcht op het volledige domeinlabel, geverifieerd tegen `@notverizon.com` en de suffixtruc `@verizon.com.evil.test`; geen van beide matcht bij een `*.verizon.com`-run. Een wildcard ergens anders dan vooraan wordt ge-escaped in plaats van het filter stilletjes breder te maken |

### 2026-09-18 (3)
| Wijziging |
|--------|
| [`Get-DistributionGroupMembers.ps1`](scripts/Exchange/Get-DistributionGroupMembers.ps1) — **`-Recurse`**, na te hebben gecontroleerd of het rapport echt iedereen dekte: dat deed het niet. Exchange geeft alleen ooit *directe* leden terug, dus een lijst die een andere lijst bevat, meldde die lijst als één lid en nooit de mensen erin. Iemand die alleen via een geneste groep mail ontvangt, was onzichtbaar, en `-Member` meldde "geen treffers" bij een lijst die wel bij hem aflevert — een fout antwoord dat eruitziet als een zelfverzekerd antwoord |
| `Via groep` noemt de groep waarlangs iemand binnenkwam (leeg voor een direct lid), en iemand die via meerdere routes bereikbaar is, krijgt één rij met de routes samengevoegd in plaats van een rij per route |
| `Aantal leden` blijft directe leden tellen, omdat dat het getal is dat Exchange en het EAC tonen; de nieuwe `Aantal personen` telt de werkelijk bereikte ontvangers |
| Een groep die al uitgevouwen is, wordt niet nog eens uitgevouwen, en dat voorkomt ook dat een lidmaatschapslus (A bevat B, B bevat A) eindeloos recursief doorgaat. Geverifieerd tegen een bewust cyclisch paar testlijsten; nesting dieper dan 20 niveaus wordt gemeld en met rust gelaten |
| Vastgelegd wat het rapport nog steeds *niet* dekt: het leest groepslidmaatschap, dus een gebruiker die op geen enkele lijst staat, komt nergens voor |

### 2026-09-18 (2)
| Wijziging |
|--------|
| [`Get-DistributionGroupMembers.ps1`](scripts/Exchange/Get-DistributionGroupMembers.ps1) — `-Member` accepteert nu ook een **domein**: `-Member "@be.verizon.com"` meldt elke lijst die nog een adres op dat domein bevat (`be.verizon.com` en `*@be.verizon.com` betekenen hetzelfde). Een adres wordt door Exchange zelf gematcht; een domein kan dat niet, dus wordt elke lijst gelezen en daarna gefilterd — trager, en zo ook gedocumenteerd |
| Er wordt gematcht op het primaire adres, elke alias **en `ExternalEmailAddress`**. Daar draait het juist om bij een partnerdomein: zo'n lid is meestal een e-mailcontact met als primaire SMTP `...@contoso.onmicrosoft.com`, en het echte `@be.verizon.com` staat alleen in het externe adres. Matchen op het primaire adres had niets gevonden en met een stalen gezicht "geen" gemeld |
| Nieuwe kolom `Extern adres` in het werkblad `Leden`, zodat bij contacten het adres zichtbaar is dat de mail daadwerkelijk ontvangt, in plaats van alleen de interne placeholder |
| Met een actief filter: `Treffers` per lijst in `Overzicht`, en `Treffer op` per lid in `Leden`. `Treffer op` bevat het matchende **adres**, geen Ja/Nee — een treffer op een alias is anders onverklaarbaar in een rapport dat geen aliassen toont |
| Een domeinfilter dat niets matcht, zegt dat ook en schrijft geen bestand, in plaats van een lege werkmap af te leveren die leest als een mislukte export |

### 2026-09-18
| Wijziging |
|--------|
| [`Get-DistributionGroupMembers.ps1`](scripts/Exchange/Get-DistributionGroupMembers.ps1) toegevoegd — elke distributielijst met zijn leden in één Excel-werkmap: een werkblad `Overzicht` (één rij per lijst) en een werkblad `Leden` (één rij per lid), allebei filterbare tabellen met een vastgezette kopregel. Kolomkoppen en ontvangertypen staan in het Nederlands, omdat de klant de werkmap leest |
| `-Member user@domain` beantwoordt "op welke lijsten staat deze persoon?" server-side via `Get-Recipient -Filter "Members -eq '<DN>'"` in plaats van elke groep af te lopen, en exporteert de gevonden lijsten toch volledig, zodat de klant ziet wie er verder op staat |
| `-IncludeDynamic` en `-IncludeM365Groups` breiden het rapport uit voorbij gewone distributiegroepen; dynamische groepen worden live geëvalueerd, omdat ze geen lidmaatschap opslaan om op te vragen |
| Valt terug op twee CSV-bestanden als `ImportExcel` ontbreekt (en biedt eerst aan het te installeren), zodat een ontbrekende module je nooit het rapport kost. `ImportExcel` toegevoegd aan [`Install-Modules.ps1`](scripts/Startup/Install-Modules.ps1) — `vias_archiver.ps1` had het al nodig |
| Exchange-submenu: `K` Get-DLMembers |

### 2026-09-17 (3)
| Wijziging |
|--------|
| De bug opgelost die een productierun op een AVD-session host aan het licht bracht: `teamsbootstrapper.exe -p` **provisiont** het pakket voor toekomstige aanmeldingen, het installeert het niet voor degene die het script uitvoerde. De bootstrapper meldde succes en de add-in-stap strandde daarna op `New Teams package not found after install`, omdat `Get-AppxPackage -Name MSTeams` naar de huidige gebruiker vraagt en de admin die het script draaide geen Teams had |
| De add-in-MSI wordt nu gevonden door te globben op `%ProgramFiles%\WindowsApps\MSTeams_*_x64__8wekyb3d8bbwe\MicrosoftTeamsMeetingAddinInstaller.msi` en de nieuwste versie te nemen, zodat het werkt ongeacht of een gebruiker het pakket geïnstalleerd heeft. Opnieuw getest voor een installatie per gebruiker, een host met alleen provisioning en een `-Force`-run |
| Dezelfde blinde vlek per gebruiker in de SlimCore-controle, die "niet gevonden" meldde op een host die new Teams voor één profiel heeft: die vraagt nu eerst `-AllUsers`. En de twee machinebrede Outlook-registryweergaven krijgen apart het label 64-bit/32-bit, omdat die run twee identieke regels `all users (machine-wide)` toonde, wat als een bug leest |
| Die run bewees ook meteen het nut van de nieuwe controles: hij verwijderde een echte classic Teams `1.4.00.11161` per profiel, en vond `LoadBehavior 2` voor één account - Outlook had de add-in uitgeschakeld, en dat los je met geen enkele herinstallatie op |

### 2026-09-17 (2)
| Wijziging |
|--------|
| [`Update-TeamsClient.ps1`](scripts/Device/Update-TeamsClient.ps1) kan nu ook classic Teams verwijderen, achter `-RemoveClassicTeams` (Ninja-variabele `removeClassicTeams`). Standaard uit: een applicatie bij gebruikers weghalen is geen beslissing die een updatejob op eigen houtje hoort te nemen. Het verwijdert de *Teams Machine-Wide Installer* via msiexec — de installer die ertoe doet, want zolang die aanwezig is, zet Windows classic Teams in elk nieuw profiel klaar — en ruimt per profiel de installatiemap, de autostartvermelding `Run\com.squirrel.Teams.Teams` en de verouderde sleutel `Uninstall\Teams` op |
| De gedocumenteerde verwijdering per gebruiker (`Update.exe --uninstall -s`) moet als de eigenaar van het profiel draaien, en dat kan System niet, dus worden in plaats daarvan de bestanden verwijderd. Roaming-gegevens in `%APPDATA%\Microsoft\Teams` blijven ongemoeid |
| De foutafhandeling houdt de twee gevallen bewust uit elkaar: een machinebrede installer die de verwijdering overleeft, is een echte fout (exit 1), terwijl een map per profiel die het overleeft bijna altijd een bestandslock van een draaiende classic Teams is — een waarschuwing, die de volgende run oplost nadat de gebruiker zich heeft afgemeld |
| Getest met nagebootste detectie, omdat het testapparaat geen van beide varianten heeft: `-WhatIf` plant de msiexec-verwijdering en het verwijderen van de map en slaat stap 5-8 over, en een toegepaste run verwijderde een nagebootste profielmap waarbij de verificatie hem als schoon meldde. Het msiexec-pad zelf is **niet** uitgevoerd tegen een echte Machine-Wide Installer — dat staat in de documentatie in plaats van dat het wordt gesuggereerd |

### 2026-09-17
| Wijziging |
|--------|
| Een bug opgelost die een echte run op een session host blootlegde: `Get-AppxPackage -AllUsers` vindt niets als Teams alleen *geprovisiond* is en nog geen enkele gebruiker het heeft, dus had de versiecontrole niets om te vergelijken, verklaarde de host verouderd en installeerde bij elke geplande run ~275 MB opnieuw. De geïnstalleerde versie valt nu terug op de versie van het geprovisionde pakket. Geverifieerd tegen precies dat scenario: meldt `Provisioned MSTeams <version>`, vergelijkt en doet niets |
| [`Update-TeamsClient.ps1`](scripts/Device/Update-TeamsClient.ps1) controleert nu of **Outlook zelf** de meeting add-in ziet, niet alleen of de MSI geïnstalleerd is. Het leest `HKEY_USERS\<sid>\...\Outlook\Addins\TeamsAddin.FastConnect` per aangemelde gebruiker plus de machinebrede sleutel: `LoadBehavior 3` = geladen, `2`/`0` = Outlook heeft hem uitgeschakeld (het echte "de knop is weg"-geval). Gemeld in preflight en verificatie, nooit als fout — een profiel waarop niemand is aangemeld, kan niet gelezen worden |
| De preflight werd een volledige inventarisatie van overal waar Teams kan staan: AppX per gebruiker, het geprovisionde pakket, de classic *Teams Machine-Wide Installer*, classic installaties per profiel, de add-in in beide hives, de Outlook-registratie. Classic Teams wordt gemeld, niet verwijderd — het deelt de einddatum van ondersteuning in oktober 2026 en een achtergebleven machinebrede installer blijft het in nieuwe profielen opnieuw klaarzetten |
| Twee bugs gevonden door het uit te voeren in plaats van het te lezen. Profielen opsommen met een `S-1-5-21-*`-whitelist slaat **elke** gebruiker over op een Entra-joined apparaat, waar SID's `S-1-12-1-*` zijn — de controle beweerde dat niemand de add-in geregistreerd had terwijl `LoadBehavior=3` er gewoon stond. En `New-PSDrive` respecteert `ShouldProcess`, dus onder `-WhatIf` werd de `HKEY_USERS`-drive nooit aangemaakt en loog dezelfde alleen-lezen-controle; de hives worden nu aangesproken via `Registry::HKEY_USERS`, zonder drive om aan te maken |

### 2026-09-11 (5)
| Wijziging |
|--------|
| [`scripts/Exchange/Move-SharedCalendar.ps1`](scripts/Exchange/Move-SharedCalendar.ps1) toegevoegd — alles in één: `-Search balie` vindt de agenda, toont wie hem gebruikt, verplaatst hem met [`Convert-SharedCalendarToResource.ps1`](scripts/Exchange/Convert-SharedCalendarToResource.ps1) naar een resource-mailbox en somt op wie moet overstappen. Eén tijdelijke App Registration met de rechten van beide scripts, één keer aangemaakt en aan het eind verwijderd, dus één aanmelding in plaats van twee. Bij meerdere treffers kies je uit een lijst of beperk je met `-Owner`; een niet-interactieve run somt ze op en stopt in plaats van te gokken. De twee scripts worden aangeroepen, niet gekopieerd, dus er is van elke stap één implementatie |
| [`Convert-SharedCalendarToResource.ps1`](scripts/Exchange/Convert-SharedCalendarToResource.ps1) gerepareerd: in een niet-interactieve sessie werd de getypte bevestiging overgeslagen en de oorspronkelijke agenda zonder `-Force` verwijderd. Die blijft nu met een waarschuwing staan, tenzij `-Force` is opgegeven |
| Beide agendascripts: een expliciete `-ClientId` gaat nu vóór een bestaande app-only Graph-sessie, zodat de app van een aanroepend script echt gebruikt wordt. [`Convert-SharedCalendarToResource.ps1`](scripts/Exchange/Convert-SharedCalendarToResource.ps1) krijgt `-PassThru` (resultaatobject voor aanroepers) |
| Exchange-submenu (`C`) optie `J` toegevoegd |

### 2026-09-11 (4)
| Wijziging |
|--------|
| [`Get-CalendarMappings.ps1`](scripts/Exchange/Get-CalendarMappings.ps1) — de eerste echte run (een tenant waar "Balie planning" een secundaire agenda in een gearchiveerde mailbox bleek te zijn) bevestigde de Graph-aannames: app-only leesacties geven de agenda's terug die gebruikers hebben toegevoegd, en een gedeelde secundaire agenda verschijnt in hun lijst onder zijn eigen naam. Hij bracht ook een verkeerde hint aan het licht: een `NotMapped`-rij wees naar "Reservering vergaderzaal LBM" als "waarschijnlijk deze", terwijl dat een *tweede* agenda is die dezelfde eigenaar deelt. De hint slaat nu vermeldingen over die naar een andere agenda van de eigenaar zijn genoemd, en - bij een secundaire agenda - vermeldingen die naar de eigenaar zijn genoemd, want dat is diens hoofdagenda |

### 2026-09-11 (3)
| Wijziging |
|--------|
| [`scripts/Exchange/Convert-SharedCalendarToResource.ps1`](scripts/Exchange/Convert-SharedCalendarToResource.ps1) toegevoegd — verplaatst een gedeelde agenda (de "Balie"-agenda in de mailbox van één persoon) naar een eigen Room- of Equipment-mailbox, met elk item en elke machtiging, en verwijdert desgevraagd het origineel. Standaard een voorbeeldweergave; `-Apply` maakt aan en kopieert, `-RemoveSourceCalendar` verwijdert het origineel pas nadat elk item een geverifieerde kopie heeft en de naam van de agenda als bevestiging is getypt |
| Items worden getrouw gekopieerd in plaats van bij benadering: terugkerende reeksen blijven reeksen, met hun verplaatste en geannuleerde exemplaren toegepast (exemplaar voor exemplaar gematcht, en met een waarschuwing met rust gelaten als de twee reeksen niet overeenkomen), tijden worden teruggeschreven in de tijdzone waarin ze zijn aangemaakt zodat wekelijkse items een zomertijdwissel overleven, categorieën houden hun kleur, bijlagen tot 3 MB worden gekopieerd en grotere in de back-upmap opgeslagen. Deelnemers worden in de hoofdtekst vermeld in plaats van gekopieerd, zodat niemand een nieuwe uitnodiging ontvangt |
| Machtigingen behouden hun exacte Exchange-toegangsrechten, aangepaste rechten inbegrepen; `-SendSharingInvitation` stuurt gebruikers de standaarduitnodiging. Externe personen, verwijderde accounts en gemachtigde-vlaggen worden gemeld, niet stilletjes weggelaten |
| Elke kopie draagt het id van het bronitem in een verborgen eigenschap, zodat een run die halverwege stopt verdergaat waar hij gebleven was; een half afgemaakte reeks wordt opnieuw gedaan. Er wordt een JSON-back-up van alles wat gelezen is geschreven voordat er iets wordt aangemaakt |
| Exchange-submenu (`C`) optie `I` toegevoegd: altijd eerst een voorbeeldweergave, daarna een expliciete tweede stap |

### 2026-09-11 (2)
| Wijziging |
|--------|
| [`Get-CalendarMappings.ps1`](scripts/Exchange/Get-CalendarMappings.ps1) krijgt `-Search` (alias `-Keyword`): "waar staat de Balie-agenda?" in één run. Het trefwoord wordt vergeleken met de naam van de eigenaar en elk adres (een gedeelde mailbox `balie@`, een ruimte, een groep) en met agendanamen (een secundaire agenda *Balie* in iemands mailbox). Het rapport toont waar de agenda staat (nieuwe status `Source`), wie hem in de agendalijst heeft, en wie er rechten op heeft |
| Van een matchende **secundaire** agenda worden nu de eigen machtigingen gelezen, in plaats van dat hij met de hoofdagenda van de eigenaar wordt vergeleken en op `MappedWithoutRight` uitkomt. Een nieuwe kolom `Calendar` zegt over welke agenda van de eigenaar een rij gaat |
| Een vermelding in de agendalijst bevat geen verwijzing terug naar de map waar hij vandaan komt, dus een gedeelde secundaire agenda wordt op naam gematcht. Als een gebruiker hem onder een andere naam heeft, noemt de `NotMapped`-rij de vermelding die het waarschijnlijk is, in plaats van een stille fout-negatief achter te laten |
| Menuoptie `H` vraagt eerst om een trefwoord; leeg valt terug op het volledige rapport of het rapport per mailbox |

### 2026-09-11
| Wijziging |
|--------|
| [`scripts/Exchange/Get-CalendarMappings.ps1`](scripts/Exchange/Get-CalendarMappings.ps1) toegevoegd — toont waar elke agenda daadwerkelijk gekoppeld is: voor elke mailbox leest het de agendalijst in Outlook en de rechten op de eigen hoofdagenda, en voegt beide samen tot één rij per eigenaar + gebruiker met een status (`Mapped`, `MappedWithoutRight`, `NotMapped`, `MappedOwnerMissing`, `SharedExternally`, …). [`Test-CalendarPermissions.ps1`](scripts/Exchange/Test-CalendarPermissions.ps1) zegt wie een agenda *mag* openen; dit zegt waar hij *staat*, en waar die twee van elkaar afwijken |
| Graph in plaats van Exchange Online PowerShell, omdat de vermeldingen die een gebruiker aan zijn eigen agendalijst heeft toegevoegd voor geen enkele Exchange-cmdlet zichtbaar zijn. App-only toegang volgt dezelfde drie routes als [`Remove-PhishingMessage.ps1`](scripts/Exchange/Remove-PhishingMessage.ps1) (bestaande sessie, eigen app, of een tijdelijke app die in een `finally` wordt verwijderd), met alleen-lezen-rechten `Calendars.Read`, `User.Read.All` en `Group.Read.All`. Geen Exchange-verbinding, dus geen MSAL-conflict |
| Tenantbrede runs lopen via `$batch` (20 mailboxen per aanroep), waarbij gethrottelde items opnieuw worden geprobeerd. Een mailbox die niet gelezen kan worden, wordt als zodanig gemeld in plaats van als "niets gekoppeld" |
| Vastgelegd wat het rapport niet kan zien: Full Access met AutoMapping (een mailboxmachtiging — [`Test-MailboxPermissions.ps1`](scripts/Exchange/Test-MailboxPermissions.ps1)), agenda's die in classic Outlook zonder verbeteringen voor gedeelde agenda's zijn geopend, en secundaire agenda's, die als `MappedWithoutRight` verschijnen |
| Exchange-submenu (`C`) optie `H` toegevoegd |

### 2026-09-16 (5)
| Wijziging |
|--------|
| De uitlegpagina is nu stap 4 van de build in één commando, in plaats van een los script waar iemand een week later aan denkt. Een structuur waar niemand over is verteld, is een structuur die niemand gebruikt, en omdat de pagina uit dezelfde configuratie wordt gegenereerd, beschrijft ze precies wat de run zojuist heeft gemaakt |
| `-SkipHelpPage` laat haar weg, `-HelpContact` zegt bij wie mensen terechtkunnen. De installer geeft `-Force` mee, omdat die pagina van hem is: de build opnieuw draaien brengt de uitleg weer in lijn met wat de build heeft gemaakt |
| Verificatie en de deelstatus-audit zijn opgeschoven naar stap 5 en 6, en de verouderde waarschuwingen "stap 2 wijzigt rechten op een live team" noemen nu stap 3 |
### 2026-09-16 (4)
| Wijziging |
|--------|
| [`scripts/SharePoint/Provisioning/Add-SharePointHelpPage.ps1`](scripts/SharePoint/Provisioning/Add-SharePointHelpPage.ps1) toegevoegd — zet de uitleg voor eindgebruikers als SharePoint-pagina op de teamsite, gelinkt vanuit de navigatie links. Een handleiding in een repo leest niemand; dit zet haar waar de mensen die bestanden uploaden al zijn |
| De pagina wordt uit de configuratie gegenereerd in plaats van uitgetypt, zodat ze niet kan afwijken van wat de bibliotheken werkelijk doen: de kanalen die ze noemt zijn de kanalen die bestaan, de labels dragen dezelfde helptekst die onder elk veld in het uploadformulier verschijnt, en de verplichte velden per documenttype worden van de content types afgelezen |
| Geschreven voor wie een catalogus uploadt. Twee stukken van de configuratie blijven er bewust buiten: de `note` op een container, die security groups noemt, en de `description` op een view, die het over pijlers en gesynchroniseerde mappen heeft. Rechten blijven helemaal buiten beschouwing — wie wat mag zien is niet iets waar een gebruiker iets mee kan |
| Onderweg gerepareerd, gevonden door de pagina te renderen in plaats van de code te lezen: ze kondigde drie manieren aan om een bestand toe te voegen en noemde er twee, en de wizard schreef de teamnaam waar de bedrijfsnaam hoorde ("Intern blijft binnen Laseto-NewTeams") |
### 2026-09-16 (3)
| Wijziging |
|--------|
| [`scripts/SharePoint/Provisioning/Remove-SharePointStructure.ps1`](scripts/SharePoint/Provisioning/Remove-SharePointStructure.ps1) toegevoegd — haalt dezelfde configuratie weer uit elkaar, diepste eerst: tabs, kanalen, bibliotheken, content types (eerst losgekoppeld van hun lijsten), sitekolommen, term set, security groups en het team zelf |
| **Bewust de omgekeerde standaard van al het andere in de map: zonder `-Apply` verandert het niets.** `-WhatIf` vergeten bij een destructief script is de gevaarlijke kant, dus de veilige toestand is degene die je gratis krijgt |
| `-Scope All` omvat nooit het team. Het hele team van een klant verwijderen is niet iets wat iemand zou moeten krijgen door om "alles" te vragen — het moet benoemd worden, en daarna moet de naam van het team worden ingetypt ter bevestiging |
| Weigert standaard in plaats van achteraf vergeving te vragen: een bibliotheek of kanaalmap waar nog bestanden in staan wordt overgeslagen tenzij `-IncludeContent` (het aantal items wordt hoe dan ook gerapporteerd), het General-kanaal en de eigen Documents-bibliotheek van het team worden nooit verwijderd, en een content type dat nog in gebruik is wordt gerapporteerd in plaats van geforceerd |
| Met hun kosten gerapporteerd voordat ze draaien, omdat geen prullenbak ze terugbrengt: de term set verwijderen maakt de Leverancier-waarde wees op elk document dat er een had, en een kolom verwijderen neemt de data mee. Wat *wel* te herstellen is wordt ook gezegd — een verwijderde groep of team is 30 dagen soft-deleted, een kanaal heeft zijn eigen prullenbak van 30 dagen, en bestanden uit een verwijderde bibliotheek belanden in de prullenbak van de site |
| Menustap `6` draait het; het menu vraagt naar toepassen, naar bestanden en naar het team als drie aparte vragen in plaats van één |
### 2026-09-16 (2)
| Wijziging |
|--------|
| Een afgeschermde pijler kan nu worden vormgegeven als **een eigen bibliotheek achter een gewoon kanaal**, de enige opzet die een echte alleen-lezen-rol geeft en toch een kanaal in Teams zet. De wizard vraagt welke pijlers afgeschermd zijn en daarna in welke vorm - `bibliotheek` (de standaard) of `privekanaal` |
| De bibliotheekvorm verbreekt de overerving **zonder die te kopiëren**, en daar draait het om: kopiëren neemt elk teamlid mee als bewerker, precies de deur die deze vorm moet sluiten. Wat overblijft zijn de eigen owners van de site plus de twee groepen van de pijler - Contribute en Read |
| Een privékanaal biedt helemaal geen alleen-lezen-rol: owners en members, en members mogen posten, bewerken en verwijderen. Een pijler die "mag kijken" nodig heeft kan dus geen privékanaal zijn, en de wizard zegt dat nu op het moment dat de keuze wordt gemaakt |
| Het kanaal wordt zoals gewoonlijk aangemaakt maar krijgt geen map in de gedeelde bibliotheek, en de afgeschermde bibliotheek wordt als tab in dat kanaal getoond - het eigen Files-tabblad van een standaardkanaal wijst altijd naar de teambibliotheek en kan niet worden omgelegd, dus staat ze ernaast |
| In de readme gemarkeerd omdat het anders als bug gemeld wordt: dat ingebouwde Files-tabblad blijft staan en wijst naar een map die niemand gebruikt. Wijs mensen op de benoemde tab, of verwijder het Files-tabblad eenmalig met de hand uit het kanaal |
### 2026-09-16
| Wijziging |
|--------|
| [`scripts/SharePoint/Provisioning/Sync-SharePointChannelMember.ps1`](scripts/SharePoint/Provisioning/Sync-SharePointChannelMember.ps1) toegevoegd — maakt een Entra ID-security group de bron van waarheid voor wie er in een privé-Teams-kanaal zit. Een privékanaal kan helemaal geen rechten via een groep krijgen: Teams houdt de bezetting per persoon bij en Graph accepteert daar alleen individuele gebruikers, dus voedt de groep in plaats daarvan de bezetting |
| De voor de hand liggende workaround is een valkuil en is als zodanig gedocumenteerd: de groep toevoegen aan de SharePoint-rechten van de site van het privékanaal werkt tot Teams de bezetting er weer overheen synchroniseert, en intussen bereiken die mensen de bestanden terwijl het kanaal voor hen onzichtbaar blijft in Teams. Niet ondersteund door Microsoft |
| Geneste groepen worden gevolgd, niet-gebruikers vallen af, en iedereen wordt eerst aan het bovenliggende team toegevoegd — Teams weigert een lid van een privékanaal dat niet in het team zit, en de fout die het teruggeeft zegt dat niet. `-Prune` verwijdert ook mensen die de groepen niet meer noemen; kanaal-owners worden nooit verwijderd |
| Opgeschreven omdat het het ontwerp verandert, niet alleen het script: **een privékanaal heeft geen alleen-lezen-rol.** Owners en members, en members mogen posten, bewerken en verwijderen. Een groep met de naam `-RO` kan daar niet "mag kijken" betekenen, dus de run meldt per groep hoeveel mensen hij binnenbracht in plaats van dat ongemerkt voorbij te laten gaan. Waar alleen-lezen echt telt, is een documentbibliotheek met eigen rechten de juiste vorm |
| `-EnsureGroups` maakt nu elke groep in het model aan in plaats van alleen de groepen waaraan een bibliotheek rechten geeft. Een privékanaal geeft niets, dus het MGMT-paar stond in de configuratie en werd nooit aangemaakt — precies de pijler waarvan je de groepen als eerste gaat zoeken |
| De wizard schrijft voor privépijlers een `channelMembers`-sectie die de groepen noemt die de bezetting voeden; een configuratie die geschreven is voordat die sleutel bestond valt terug op de geconfigureerde groepen die naar de container zijn vernoemd, en meldt die terugval |
| Menustap `5` draait de sync; die meldt zich zelf aan bij Graph, dus vraagt niet om een PnP-app-registratie |
### 2026-09-15 (3)
| Wijziging |
|--------|
| `New-StructureConfig.ps1 -All` vraagt naar de namen die tot nu toe achter de rug van de operator werden afgeleid: per pijler de kanaalnaam, de map, het content type, beide groepsnamen en de titel van de view; plus de bibliotheek achter de kanalen, de kolom- en content-typegroepen, de term set, de URL van de teamsite en het label dat elke kolom voor de gebruiker draagt. Elk houdt zijn afleiding als suggestie, dus `-All` is nog steeds vooral Enters |
| Alleen de *interne* kolomnamen blijven vast. Ze worden aan niemand getoond, en er een wijzigen nadat documenten hem dragen kost de metadata op die documenten |
| Gerepareerd: een optionele vraag kon nooit worden afgeslagen, omdat Enter "neem de suggestie" betekent. Optionele vragen zeggen nu `(of "geen")` en accepteren geen/none/nee/- als een echt "geen" — hiervoor maakte niets antwoorden op "klantbibliotheek" nog steeds FUTECH aan |
| Gerepareerd dat een lijst met één item terugkwam als losse string: PowerShell rolt een array met één element uit bij het teruggeven, dus een klant met één merk liet de wizard crashen op `.Count`. Wordt nu met een voorloopkomma teruggegeven |
| Twee toewijzingen `$x = if (...) { @() }` gerepareerd die `$null` opleveren in plaats van een lege array — een configuratie zonder verkooppijler of zonder leveranciers liep vast bij de samenvatting |
| Alle drie de paden van begin tot eind geverifieerd tegen de configvalidator: de volledige standaard met zes pijlers, een `-All`-run met overal bewust andere namen, en een minimale tenant met twee pijlers zonder privékanaal, zonder leveranciers, zonder regio's en zonder klantbibliotheek |
### 2026-09-15 (2)
| Wijziging |
|--------|
| [`New-StructureConfig.ps1`](scripts/SharePoint/Provisioning/New-StructureConfig.ps1) vraagt hoe alles moet heten en schrijft de configuratie zelf — niemand zou een JSON-bestand moeten openen om een kanaal een naam te geven. Enter accepteert de suggestie tussen haakjes, dus een standaard build is vooral Enters plus de tenant en de team-owner |
| Al het andere wordt uit die antwoorden afgeleid: per pijler een kanaal, een content type, twee security groups en een gegroepeerde view; per merk een doorsnijdende view over elke pijlermap. Welke pijler leveranciers afhandelt en welke verkoop, bepaalt waar Leverancier en Regio verplichte velden worden |
| Twee van de antwoorden zijn degene die later iets kosten, dus die worden als laatste gevraagd en staan standaard op nee: het bijhouden van de deelstatuskolom (het enige nachtelijke script) en het afdwingen van rechten per pijler op mappen van standaardkanalen (het deel dat Microsoft niet ondersteunt) |
| [`New-SharePointTeam.ps1`](scripts/SharePoint/Provisioning/New-SharePointTeam.ps1) maakt het Microsoft 365-team en zijn kanalen aan, het privé-MGMT-kanaal inbegrepen, zodat de structuur vanaf een lege tenant kan worden opgebouwd. De sitecollectie van een privékanaal wordt asynchroon ingericht en de URL ervan is vooraf niet te kennen — het script pollt ernaar en schrijft haar terug in de configuratie, en dat is wat de volgende stappen ergens mee laat verbinden |
| Hernoemt of verwijdert nooit een kanaal: een kanaal waarvan de naam niet overeenkomt met de config wordt gemeld, niet gecorrigeerd, omdat hernoemen de map verplaatst en elke link breekt die iemand heeft gedeeld |
| [`Install-SharePointStructure.ps1`](scripts/SharePoint/Provisioning/Install-SharePointStructure.ps1) draait de wizard zelf wanneer het geen configuratie voor de tenant vindt, en de teamstap is nu stap 1 van zes. `-SkipTeam` voor een team dat al bestaat |
| Interne kolomnamen en content-type-ID's worden één keer gegenereerd en liggen daarna vast — SharePoint koppelt documentmetadata aan beide — en daarom weigert de wizard een bestaande configuratie te overschrijven zonder `-Force`. Weergavenamen, kanaalnamen en groepsnamen blijven wijzigbaar |
| De laatste hardgecodeerde kolomnamen verwijderd: de deelstatus-audit leest welke kolom welke is uit een nieuwe `fieldRoles`-sectie in plaats van `PsDeelstatus` en `PsVertrouwelijkheid` aan te nemen |
| De app-registratie geeft nu ook consent voor `Channel.Create`, `ChannelSettings.ReadWrite.All` en `Team.Create`, die de teamstap nodig heeft |
### 2026-09-15
| Wijziging |
|--------|
| [`scripts/SharePoint/Provisioning/Install-SharePointStructure.ps1`](scripts/SharePoint/Provisioning/Install-SharePointStructure.ps1) toegevoegd — bouwt de hele structuur in één run: registreert zelf de Entra-app en geeft admin consent voor de delegated scopes, dan metadata → bibliotheken/groepen/rechten → verificatie, optioneel de eerste deelstatus-audit. Elke stap blijft een eigen script, dus bij een fout draai je alleen die stap opnieuw in plaats van opnieuw te beginnen |
| `-TemporaryApp` verwijdert de app-registratie aan het eind weer, voor een eenmalige build op een tenant die je niet dagelijks beheert. Het verwijdert alleen ooit een app die **deze run heeft aangemaakt** — een app die al in de cache stond dateert van vóór de run en is aan iemand anders om te verwijderen, dus het script zegt dat in plaats van hem stilletjes te verwijderen. Zonder de switch blijft de app staan en wordt de client-ID gecachet in `pnp.appid.json`, gedeeld met de andere PnP-scripts in deze repo |
| In de docs gemarkeerd omdat het anders als bug gemeld wordt: een `-WhatIf`-run heeft een app nodig om mee aan te melden. Zonder gecachete app voor de tenant is er niets om als te verbinden, dus de proefdraai valideert de config en stopt daar — draai één keer echt, of geef `-ClientId` mee, om stap voor stap een proefdraai te doen |
| Het gat gedicht dat "merk als tag" maar half waar maakte: doorsnijdende views op de gedeelde bibliotheek met `Scope = RecursiveAll`, zodat *Alles - Butterstone* één platte lijst is over elke pijlermap, **inclusief alles wat met Beide getagd is** — één bestand, twee merken, geen kopieën die uit elkaar lopen. Plus *Nog te taggen* (wat drag-and-drop en OneDrive-sync achterlaten), *Extern gedeeld* en *Te archiveren*. Het filter is ruwe CAML in de config in plaats van een mini-querytaal die het script zelf heeft verzonnen |
| Groepeer een view nooit op `PsTaal`: SharePoint weigert te groeperen op een kolom met meerdere waarden. Erop filteren werkt prima, en geen enkele meegeleverde view groepeert erop |
| `Petsolutions-SharePoint-Handleiding.md` toegevoegd — documentatie voor eindgebruikers in het Nederlands om aan de klant te geven. Behandelt de drie manieren om een bestand toe te voegen en waarom ze zich anders gedragen, wat elk label betekent, en wat er gebeurt op het moment dat je iets tagt (het bestand verhuist niet, links blijven werken, `Beide` verschijnt in beide merkviews, zoeken loopt een paar minuten achter op de views) |
| Twee dingen die de handleiding hardop zegt omdat gebruikers het tegenovergestelde aannemen: **drag-and-drop en OneDrive-sync vragen niets** — verplichte kolommen worden afgedwongen door het uploadformulier, niet door de bibliotheek, dus in bulk gedropte bestanden komen binnen met lege labels en een melding "Required info" in plaats van geblokkeerd te worden; en **een label is geen slot** — Vertrouwelijkheid sluit niemand buiten, het is een afspraak plus het signaal dat de nachtelijke audit gebruikt om overmatig delen te markeren |
| Menu-item `S` kreeg stap `0` voor de alles-in-één-build; de opties per stap zijn ongewijzigd |

### 2026-09-10 (4)
| Wijziging |
|--------|
| [`scripts/SharePoint/Provisioning/`](scripts/SharePoint/Provisioning/readme.nl.md) toegevoegd — een hele SharePoint-structuur (metadatamodel, content types, bibliotheken, rechten via Entra ID-groepen) voor een MSP-klant inrichten en onderhouden vanuit één JSON-config, met een deel-audit en een alleen-lezen driftcontrole. Gebouwd voor Petsolutions NV (merken Butterstone/Laseto), maar niets in de scripts is klantspecifiek |
| Het model staat in `petsolutions.config.json` en wordt bij het laden gecontroleerd: een content type dat naar een niet-gedefinieerde kolom verwijst, of een container die rechten geeft aan een groep die niet in het model staat, faalt voordat er iets verbindt in plaats van halverwege het inrichten. De meegeleverde `CHANGEME`-tenant/site-URL's worden botweg geweigerd |
| Interne kolomnamen krijgen een `Ps`-prefix. "Contenttype" en "Status" zijn weergavenamen die SharePoint al voor iets anders gebruikt, en de prefix houdt ze eenduidig in CAML, in views en in de driftcontrole, terwijl gebruikers nog steeds gewone Nederlandse labels zien. Content-type-ID's liggen vast in plaats van gegenereerd te worden, zodat dezelfde structuur over tenants heen reproduceerbaar is |
| [`New-SharePointMetadata.ps1`](scripts/SharePoint/Provisioning/New-SharePointMetadata.ps1) draait tegen **elke** site in de config, niet alleen de teamsite: een privé-Teams-kanaal (hier MGMT) is een eigen sitecollectie en een sitekolom reikt daar niet overheen. Een kolom achteraf verplicht maken werkt — de `Required`-vlag op een bestaande field link wordt ter plekke bijgewerkt en doorgezet naar de lijsten die het content type al gebruiken |
| [`Set-SharePointLibraries.ps1`](scripts/SharePoint/Provisioning/Set-SharePointLibraries.ps1) stelt per map een volgorde van content types in, zodat het menu *Nieuw* in het Leveranciers-kanaal Leveranciersdocument aanbiedt en niet de vijf typen van de andere pijlers — de gedeelde bibliotheek moet ze allemaal dragen, de map hoeft ze niet te tonen. Geen enkele view wordt ooit de standaard gemaakt: de standaardview van een Teams-bibliotheek is wat elk lid van het kanaal ziet op het moment dat hij Files opent |
| Opgeschreven in plaats van verstopt: unieke rechten op een map van een **standaard**kanaal zijn wat dit model vraagt en wat Microsoft niet ondersteunt. Leden die toegang verliezen blijven het kanaal in Teams zien en krijgen een fout op het Files-tabblad in plaats van een dichte deur. Het script doet het, waarschuwt per map, en `-SkipChannelFolderPermissions` laat die mappen erven. Een privékanaal, een gedeeld kanaal of een eigen bibliotheek (wat FUTECH gebruikt) zijn de ondersteunde manieren om een pijler af te schermen |
| [`Update-SharePointShareStatus.ps1`](scripts/SharePoint/Provisioning/Update-SharePointShareStatus.ps1) leidt de Deelstatus-kolom af uit de rechten die werkelijk op elk bestand staan. Het stelt eerst de goedkope vraag — een bestand dat erft is niet gedeeld — dus één round trip per honderd items beslist vrijwel de hele bibliotheek; alleen bij bestanden die de overerving verbraken worden de roltoewijzingen gelezen, en daarvan hoeven alleen links voor specifieke personen te worden uitgeklapt (een Anyone- of Organization-link zegt in zijn naam al of er een gast achter kan zitten). Schrijft met `SystemUpdate` zodat Modified/Modified By blijven staan en er geen versie wordt aangemaakt |
| De audit trekt nooit een link in. Hij meldt bestanden getagd Intern of Vertrouwelijk die achter een externe link zitten en eindigt met `2`, zodat een geplande RMM-job precies naar boven komt wanneer er een beslissing voor een mens ligt. [`Test-SharePointStructure.ps1`](scripts/SharePoint/Provisioning/Test-SharePointStructure.ps1) doet hetzelfde voor structurele drift, ingedeeld als Missing / Different / Extra — "Extra" wordt nooit automatisch gerepareerd, omdat een extra kolom data bevat en een extra roltoewijzing meestal iemands bewuste uitzondering is |
| [`SharePointStructure.Common.ps1`](scripts/SharePoint/Provisioning/SharePointStructure.Common.ps1) wordt door alle vier gedot-sourcet — een bewuste uitzondering op de regel "elk script staat op zichzelf" elders in deze repo, omdat ze één config-schema delen en drie kopieën van de rechtencode binnen een maand uit elkaar zouden lopen |
| Menu-item `S` toegevoegd voor de set (kies een stap, `-WhatIf` tenzij je bevestigt; de driftcontrole slaat de vraag over omdat die nooit schrijft) |
### 2026-09-10 (4)
| Wijziging |
|--------|
| De vervaldatum gekoppeld aan de `-AvdOptimizations`-functie: Microsoft stopt met de op WebRTC gebaseerde AVD-mediaoptimalisatie op **1 oktober 2026** (einde ondersteuning) en **1 april 2027** (einde beschikbaarheid), en Teams toont gebruikers er al een banner over. De switch blijft de redirector installeren omdat Microsoft die nog als fallback aanraadt — met een notitie om er vóór april 2027 nog eens naar te kijken |
| De opvolger, SlimCore, heeft niets nodig op de session host: hij zit in de nieuwe Teams. Bevestigd op een apparaat met Teams `26225.1806.5074.1452`, dat `Microsoft.Teams.SlimCoreVdiHost.win-x64` `2026.31.1.16` plus meerdere frameworkpakketten bevat. Preflight meldt dat pakket nu onder `-AvdOptimizations` |
| Die melding is bewust informatief en maakt geen werkitem aan: welk mediapad wordt gebruikt hangt af van de versie van de Windows App op het endpoint waarvandaan de gebruiker verbindt, en dat kan een script op de session host niet zien. De versies van de clients op de endpoints auditen is het eigenlijke migratiewerk |
| Een servicedesksectie toegevoegd aan het IT Glue-document voor de banner die gebruikers melden: wat hij betekent (een aankondiging, geen storing), de twee datums, dat de oplossing op het lokale apparaat ligt en niet op de session host, hoe je de regel `AVD SlimCore Media Optimized` / `AVD Media Optimized` onder Teams > About leest, en kant-en-klare tekst voor de gebruiker |

### 2026-09-10 (3)
| Wijziging |
|--------|
| Een onjuiste bewering in de Teams-docs en in het scriptcommentaar gecorrigeerd: de uninstall-vermelding van de meeting add-in staat **niet** altijd in `WOW6432Node`. Gemeten op een Windows 11-endpoint registreert add-in `1.26.21803` zich in de **64-bit** hive, met `InstallSource` wijzend naar een MSI-cache per gebruiker. Beide hives scannen (wat het script al deed) is juist — de opgegeven reden was dat niet |
| Gedocumenteerd hoe de add-in werkelijk op een apparaat komt, gemeten in plaats van aangenomen: het script installeert hem machinebreed (`ALLUSERS=1`, `Program Files (x86)`) voor gedeelde machines en session hosts, terwijl op een gewoon endpoint de Teams-client hem **per gebruiker** installeert en bijwerkt vanuit `%LOCALAPPDATA%\Microsoft\TeamsMeetingAddinMsis` naar `%LOCALAPPDATA%\Microsoft\TeamsMeetingAdd-in`, en zich alleen registreert in `HKCU\...\Office\Outlook\Addins` |
| Er meteen bij opgeschreven: wat stap 8 werkelijk bewijst. Die leest de HKLM-uninstallsleutels, dus bevestigt dat de machinebrede installatie is gelukt — niet dat de Outlook van een bepaalde gebruiker de knop toont. Als System gedraaid kan het script de `HKCU` van een gebruiker helemaal niet zien |

### 2026-09-10 (2)
| Wijziging |
|--------|
| [`scripts/Device/Update-TeamsClient.ps1`](scripts/Device/Update-TeamsClient.ps1) neemt de AVD/VDI-onderdelen van de oudere aanvullende installer over achter `-AvdOptimizations`: de mediavlag `IsWVDEnvironment` (gezet in stap 3, voordat de client wordt geprovisioned, omdat Teams hem bij het opstarten leest om zijn mediapad te kiezen) en de Remote Desktop WebRTC Redirector Service van `aka.ms/msrdcwebrtcsvc/msi` |
| Bewust een switch en geen autodetectie: die vlag zetten op een normaal endpoint vertelt Teams media door te geven aan een redirector die er niet is. Zonder de switch *meldt* het script alleen dat een apparaat eruitziet als een session host (`HKLM:\SOFTWARE\Microsoft\RDInfraAgent`) |
| Beide onderdelen worden alleen geïnstalleerd als ze ontbreken (`-Force` installeert de redirector opnieuw), dus een geplande run op een geconfigureerde session host downloadt nog steeds niets en print niets onder `-Quiet`. Van begin tot eind geverifieerd, inclusief dat de redirector-MSI (1.7 MB, `1.54.2408.19001`) de Microsoft-handtekeningcontrole doorstaat |
| De add-in-stap slaat zichzelf nu ook over als de add-in aanwezig is en de client niet is vervangen — hiervoor installeerde hij de add-in opnieuw bij een run die er alleen was om de AVD-onderdelen te repareren |
| Download en handtekeningverificatie verhuisd naar één `Save-VerifiedDownload`-helper die de bootstrapper en de redirector delen: alleen https, minimale grootte, Authenticode `Valid` en ondertekend door `O=Microsoft Corporation`, anders volgt een throw |
| Gecorrigeerd in de docs: namen van Ninja-scriptvariabelen zijn **niet** hoofdlettergevoelig. Het opzoeken van omgevingsvariabelen in Windows is niet hoofdlettergevoelig, dus variabelen met de naam `Quiet` of `Force` werken precies zoals `quiet` en `force` |

### 2026-09-10
| Wijziging |
|--------|
| [`scripts/Device/Update-TeamsClient-ITGlue.md`](scripts/Device/Update-TeamsClient-ITGlue.md) kreeg een bijlage voor de NinjaOne-inrichting: welke waarden je per veld kiest bij het toevoegen van het script (PowerShell 5.1 in plaats van 7, 64-bit, Run As System), de namen van de scriptvariabelen met een manier om te verifiëren dat ze echt aankomen, de testrun op één apparaat, de geplande automation met `-Quiet -Confirm:$false`, en de optionele detectiejob |
| Expliciet opgeschreven omdat het anders als bug gemeld wordt: `-CheckOnly` eindigt met `2` als er een update beschikbaar is, en NinjaOne toont elke exitcode die niet nul is als mislukte job. Dat is de bedoeling — dat zijn de apparaten die aandacht nodig hebben — en daar kan een script result condition op sleutelen |
| Ook gemarkeerd: de Ninja-scripttimeout moet groter zijn dan `-TimeoutSeconds` (900 s) plus de download van ~275 MB, anders breekt Ninja de job halverwege de installatie af |

### 2026-09-08 (5)
| Wijziging |
|--------|
| [`scripts/Device/Update-TeamsClient-ITGlue.md`](scripts/Device/Update-TeamsClient-ITGlue.md) toegevoegd — de servicedeskversie van die documentatie, in het Nederlands, om in IT Glue te plakken. Gelaagd per supportniveau: L1 controleert met `-CheckOnly -Quiet` en leest de gelabelde output, L2 draait de update vanuit NinjaOne of met de hand en verifieert achteraf, L3 krijgt parameters, exitcodes, paden en de ingebouwde beveiligingen. Bevat een fouttabel met het escalatieniveau per melding, een FAQ en kant-en-klare tekst voor de eindgebruiker |
| Het opent met het punt waar mensen over struikelen: geen output betekent dat het apparaat al actueel is, en dat is een geslaagde run en geen fout. Het downloadvolume per apparaat (~275 MB: een bootstrapper van 1.9 MB die een pakket van ~273 MB binnenhaalt) is gemeten, niet geschat |

### 2026-09-08 (4)
| Wijziging |
|--------|
| [`scripts/Device/Update-TeamsClient.md`](scripts/Device/Update-TeamsClient.md) toegevoegd — een naslag voor dat script: de beslisboom (achter → volledige herinstallatie, actueel maar add-in ontbreekt → alleen add-in, actueel → helemaal niets), de zeven stappen, de versiecontrole via de configservice met een voorbeeldantwoord, outputmodi en exitcodes, de tabel met NinjaOne-scriptvariabelen, de ontwerpkeuzes achter de volgorde van handelingen, een troubleshootingtabel en wat er werkelijk getest is. Gelinkt vanuit de Device-readme |

### 2026-09-08 (3)
| Wijziging |
|--------|
| [`scripts/Device/Update-TeamsClient.ps1`](scripts/Device/Update-TeamsClient.ps1) herinstalleert niet langer onvoorwaardelijk: het vraagt de configservice van de Teams-client (`config.teams.microsoft.com/config/v1/MicrosoftTeams/...`, `BuildSettings.WebView2PreAuth.<arch>.latestVersion` — dezelfde feed die de client gebruikt om te bepalen dat hij verouderd is) welke build voor deze architectuur is gepubliceerd, en laat een actueel apparaat volledig met rust |
| Is de client actueel maar ontbreekt de meeting add-in? Dan wordt alleen de add-in geïnstalleerd — geen download, geen uninstall, geen herprovisioning |
| `-Quiet` houdt alle output achter tot er nieuws is, dus een geplande NinjaOne-run print niets op een actueel apparaat en verschijnt alleen in de activity feed als hij een nieuwere build vond of op een probleem stuitte. Geverifieerd: een actuele `-Quiet`-run levert nul bytes output op en exitcode 0 |
| `-CheckOnly` meldt zonder iets te wijzigen en eindigt met `2` als er een nieuwere build beschikbaar is, voor gebruik als Ninja-detectie/conditiejob. `-Ring` kiest een andere dan de standaard update-ring |
| Als de configservice niet bereikbaar is stopt de run in plaats van blind te herinstalleren; `-Force` betekent nu "herinstalleer ook al is hij actueel" en ook "ga door zonder Teams- of versie-informatie" |
| Er wordt alleen een transcript geschreven als de run daadwerkelijk iets verandert, dus een controle per uur laat geen logrommel achter in `C:\Temp` |

### 2026-09-08 (2)
| Wijziging |
|--------|
| [`scripts/Device/Update-TeamsClient.ps1`](scripts/Device/Update-TeamsClient.ps1) is nu veilig om onbeheerd vanuit een RMM (NinjaOne) *en* met de hand te draaien. Het herstart zichzelf 64-bit via `SysNative` als de agent PowerShell 32-bit start — anders worden de HKLM-leesacties omgeleid naar `WOW6432Node` en wijst `$env:ProgramFiles` naar de x86-map, zodat noch het AppX-pakket noch de add-in-MSI ooit wordt gevonden |
| NinjaOne-scriptvariabelen (`whatIf`, `force`, `skipMeetingAddIn`, `skipSignatureCheck`, `workingDir`, `logPath`) worden uit de omgeving gelezen als de bijbehorende parameter niet is meegegeven, zodat een previewrun een vinkje kan zijn in plaats van een parameterstring |
| Met de hand gestart zonder verhoogde rechten vraagt het nu om UAC en gaat het verder in een verhoogd venster, in plaats van te falen op een regel `#Requires -RunAsAdministrator`, en een interactieve apply-run vraagt één keer om bevestiging. `-Confirm:$false` maakt het onbeheerd; het menu geeft dat mee omdat het al gevraagd heeft |
| Herschikt zodat de bootstrapper gedownload **en** zijn Microsoft Authenticode-handtekening geverifieerd is vóór de eerste uninstall — een mislukte download of een geblokkeerde URL kan een apparaat niet langer zonder Teams-client achterlaten. TLS 1.2 wordt afgedwongen voor de download, en een niet-https `-BootstrapperUrl` wordt geweigerd |
| `msiexec` en de bootstrapper draaien nu via één helper met een timeout (`-TimeoutSeconds`, standaard 900, proces wordt bij verlopen gekild), een retry bij 1618 (een andere installatie bezig) en 3010 behandeld als succes met een notitie over een openstaande herstart, zodat een RMM-job de agent nooit kan laten hangen |
| Het AppX-pakket wordt ook gedeprovisioned (`Remove-AppxProvisionedPackage`), anders krijgen nieuwe gebruikersprofielen de oude versie uit de image klaargezet |
| De versie van de add-in-MSI komt nu uit de MSI-property-tabel via het COM-object `WindowsInstaller.Installer`. `Get-AppLockerFileInformation` — wat Microsofts eigen voorbeeld gebruikt — ontbreekt op sommige edities en sleept onder PowerShell 7 de Windows PowerShell-compatibiliteitslaag mee, die faalt en een `-WhatIf`-run overspoelt met niet-gerelateerde file-copy-output |
| Apply-runs schrijven een transcript naar `C:\Temp\Update-TeamsClient_<timestamp>.log`; onverwachte fouten breken af in plaats van halverwege door te gaan; exitcode is 0 bij succes (`-WhatIf` inbegrepen) en 1 bij falen |

### 2026-09-08
| Wijziging |
|--------|
| [`scripts/Device/Update-TeamsClient.ps1`](scripts/Device/Update-TeamsClient.ps1) toegevoegd — schone herinstallatie van de nieuwe Teams op een endpoint of AVD-session host: de Teams Meeting Add-in verwijderen, het `MSTeams`-AppX-pakket voor alle gebruikers verwijderen, `teamsbootstrapper.exe` downloaden, Teams provisionen (`-p`) en de meeting-add-in-MSI installeren die in het nieuwe Teams-pakket zit |
| Elke stap die de toestand wijzigt loopt via `ShouldProcess`, dus `-WhatIf` doorloopt de hele flow en print elke uninstall/download/install zonder de machine aan te raken; de stappen die pas na een echte installatie bestaan (nieuwe Teams-versie, pad van de add-in-MSI, eindverificatie) worden als zodanig gemeld in plaats van de run te laten falen |
| Het opzoeken van de add-in leest zowel de 64-bit als de `WOW6432Node`-uninstallhive — de add-in installeert 32-bit, dus de 64-bit hive alleen vindt hem nooit (uninstall en verificatie misten hem allebei voorheen) |
| Exitcodes en de exitcodes van msiexec/bootstrapper worden gecontroleerd in plaats van aangenomen; `-SkipMeetingAddIn` vervangt alleen de client, `-Force` installeert op een apparaat zonder enige Teams. Aangesloten op [`menu.ps1`](menu.ps1) (toets T), dat standaard een `-WhatIf`-preview doet |

### 2026-09-07 (2)
| Wijziging |
|--------|
| [`scripts/SharePoint/Search-SharePointContent.ps1`](scripts/SharePoint/Search-SharePointContent.ps1) toegevoegd — de Microsoft Graph-tegenhanger van [`Find-SiteContent.ps1`](scripts/SharePoint/Find-SiteContent.ps1): app-only, geen interactieve aanmelding, en het doorzoekt één site of **elke site en OneDrive in de tenant** |
| Content vinden gebeurt via `/drives/{id}/root/delta` (een hele bibliotheekboom in pagina's van duizend items, zodat `*contains*`-wildcards werken) of `/search/query` met `-Content` voor tekst in documenten; de filters zijn dezelfde als in het PnP-script |
| Rechten komen uit `/drives/{id}/items/{id}/permissions`, 20 per `/$batch`-aanroep. Eén aanroep levert de rollen, de identiteiten waaraan rechten zijn gegeven, de deellink met zijn bereik (anyone/organization/specific people), bewerken-of-bekijken, vervaldatum en URL, en `inheritedFrom` — dat bepaalt `PermissionSource = Item` (uniek) versus `Inherited`. "Iedereen met de link" krijgt een eigen teller omdat die helemaal geen aanmelding nodig hebben |
| Expliciet opgeschreven, in het script en de readme: Graph heeft geen API voor SharePoint-roltoewijzingen, dus rechten op site- en lijstniveau en items in gewone lijsten (geen bibliotheken) blijven het domein van [`Find-SiteContent.ps1`](scripts/SharePoint/Find-SiteContent.ps1). De readme heeft een vergelijkingstabel om tussen de twee te kiezen |
| Aanmelden is app-only: de eerste run registreert een app, geeft consent voor de application role `Sites.Read.All`, maakt een self-signed certificaat aan in `CurrentUser\My` en uploadt de publieke sleutel — geen secret op schijf — en cachet client-ID plus thumbprint per tenant in `graph.appid.json` (toegevoegd aan [`.gitignore`](.gitignore)). Latere runs verbinden zonder prompt, dus het werkt ook vanuit een geplande taak. Throttling (429) wordt opnieuw geprobeerd met inachtneming van `Retry-After`, zowel voor losse aanroepen als voor batch-subrequests |

### 2026-09-07
| Wijziging |
|--------|
| [`scripts/SharePoint/Find-SiteContent.ps1`](scripts/SharePoint/Find-SiteContent.ps1) toegevoegd — doorzoek een hele SharePoint-site of OneDrive op content en rapporteer welke rechten op elke treffer van toepassing zijn. Alleen-lezen |
| Twee engines: een crawl over elke lijst en bibliotheek (ziet alles, `-IncludeSubsites` voor de subsites) en een KQL-query tegen de zoekindex (`-Content`) die ook tekst *in* documenten vindt. Beide delen de filters `-Name`, `-Path`, `-Extension`, `-ItemType`, `-ListName`, `-ModifiedBy`, `-ModifiedAfter`/`-ModifiedBefore` en `-MinSizeMB` |
| Per treffer bepaalt het script waar de rechten vandaan komen — het item zelf (verbroken overerving), zijn lijst of de site — en vlakt de roltoewijzingen af tot één CSV-rij per principal met type, login, e-mail en rolnamen. `Limited Access` wordt eruit gefilterd tenzij `-IncludeLimitedAccess` |
| Deellinks (de `SharingLinks.*`-groepen achter "Link kopiëren") worden altijd uitgeklapt naar de mensen erin en gelabeld als Anyone/Organization/Specific people; externe gasten (`#ext#`) en "Everyone (except external users)" worden apart gemarkeerd in de samenvatting en de CSV |
| Site- en lijstrechten worden één keer gelezen en gecachet, en itemrechten alleen voor items die de overerving verbraken, dus de kosten schalen met het aantal treffers, niet met de grootte van de site; `-Permissions Unique` rapporteert alleen wat anders gedeeld is, `-Permissions None` slaat rechten over, en `-MaxPermissionLookups` begrenst een te brede zoekopdracht |
| Hergebruikt de app-registratieflow en de `pnp.appid.json`-cache per tenant van [`Restore-RecycleBinItems.ps1`](scripts/SharePoint/Restore-RecycleBinItems.ps1), en kan zichzelf tijdelijk sitecollectiebeheerder maken (`-GrantSiteAdmin`) om een site of OneDrive te doorzoeken waar het geen rechten op heeft |

### 2026-08-28
| Wijziging |
|--------|
| [`scripts/SharePoint/`](scripts/SharePoint/readme.nl.md) toegevoegd met [`Restore-RecycleBinItems.ps1`](scripts/SharePoint/Restore-RecycleBinItems.ps1) — herstelt verwijderde bestanden/mappen uit de prullenbak van een SharePoint-site of OneDrive, standaard als proefdraai, met filters op naam, oorspronkelijke map, wie het verwijderd heeft en een tijdvenster voor de verwijdering |
| Twee scopes: `-SiteUrl` voor één sitecollectie (OneDrive inbegrepen), of `-AllSites -TenantUrl` om elke SharePoint-site in de tenant af te lopen. De tenantbrede sweep slaat persoonlijke OneDrive-sites, de My Site-host, redirect-sites en vergrendelde sites over, ondersteunt `-SiteFilter`/`-MaxSites`, en gaat door wanneer één site een fout geeft — de resultaten per site komen in een samenvattingstabel en in een `Site`-kolom in de CSV |
| Herstellen gebeurt in batches van maximaal 200 items via `Restore-PnPRecycleBinItem -IdList` (één serveraanroep per batch) in plaats van één aanroep per item; mappen en bestanden zitten nooit in dezelfde batch, en een batch die als geheel mislukt wordt item voor item opnieuw geprobeerd, zodat fouten per item toch gerapporteerd worden. Parallelle runspaces zijn bewust niet gebruikt — PnP PowerShell is niet thread-safe en gelijktijdige aanroepen op één sitecollectie lopen tegen SharePoint-throttling aan |
| Het script rapporteert bij elke stap hoe lang het duurt — hoe lang het uitlezen van de prullenbak duurde, vooraf een schatting van het herstel, een voortgangsbalk met een live ETA op basis van de gemeten snelheid, de werkelijke duur in de samenvatting, en een `DurationSeconds`-kolom per item in de CSV |
| Het script registreert bij de eerste run tegen een tenant zijn eigen Entra-app (public client, gedelegeerd `AllSites.FullControl`, met admin consent) omdat PnP PowerShell geen gedeelde multi-tenant-app meer meelevert; de client-ID wordt per tenant gecachet in `pnp.appid.json` (toegevoegd aan [`.gitignore`](.gitignore)) |

### 2026-07-24 (3)
| Wijziging |
|--------|
| Een niet langer onderhouden interne PowerShell-repo (`Windows-Powershell`, laatste commit maart 2023) uitgefaseerd door elk script erin te beoordelen en alles wat nog waarde had te moderniseren naar deze repo — niets is letterlijk gekopieerd; alles is herschreven tegen Microsoft Graph / Exchange Online (de op `MSOnline`/`AzureAD` gebaseerde scripts uit de bronrepo werken helemaal niet meer sinds Microsoft die endpoints heeft uitgefaseerd) |
| [`scripts/TenantOnboarding/`](scripts/TenantOnboarding/readme.nl.md) toegevoegd (24 scripts verdeeld over Provisioning/MultiTenant/AppDeployment/DeviceConfig/OneDriveManagement/UserManagement) — gemoderniseerd uit de tenant-setup-/onboardingscripts van de bronrepo |
| [`scripts/Office365Toolkit/`](scripts/Office365Toolkit/readme.nl.md) toegevoegd (9 scripts verdeeld over Security/Exchange/Intune) — gemoderniseerd uit een geforkte kopie van het uitgefaseerde GitHub-project `directorcia/Office365` (CIAOPS) dat in de bronrepo stond; per functionaliteit beoordeeld en samengevoegd, niet 1-op-1 overgezet |
| [`scripts/PatronToolkit/`](scripts/PatronToolkit/readme.nl.md) toegevoegd (13 scripts verdeeld over Entra/Security/Exchange/Intune/SharePoint/Teams) — gemoderniseerd uit een geforkte kopie van het uitgefaseerde GitHub-project `directorcia/patron` dat in de bronrepo stond, met dezelfde aanpak van samenvoegen per functionaliteit |
| [`scripts/LegacyUtilities/`](scripts/LegacyUtilities/readme.nl.md) toegevoegd (17 scripts verdeeld over Exchange/Entra/Teams/Network/Device/Workspace365) — gemoderniseerd uit diverse kleine tools in de bronrepo die hierboven niet aan bod kwamen |
| Overal is een grens voor gegevensverwerking aangehouden: de mappen `Klanten`, `created-users`, `csv files` en `Archief` uit de bronrepo (echte klantnamen/tenantdomeinen/gegenereerde wachtwoorden) zijn nooit gelezen of overgezet; elk ander script dat echte klant-/tenant-identifiers of secrets hardcodeerde, is in plaats daarvan omgezet naar parameters, of helemaal overgeslagen — zie de readme van elke nieuwe map voor de specifieke lijst van overgeslagen scripts |
| Geen van de ~63 nieuwe scripts is aan [`menu.ps1`](menu.ps1) gekoppeld — het zijn audit-/rapportage-/setupscripts die bedoeld zijn om direct uit te voeren, in lijn met het bestaande patroon voor [`scripts/RDS/`](scripts/RDS/readme.nl.md), [`scripts/Azure/`](scripts/Azure/readme.nl.md) en [`scripts/Network/UniFi/`](scripts/Network/UniFi/readme.nl.md) |

### 2026-07-24 (2)
| Wijziging |
|--------|
| Opgelost dat [`scripts/Reporting/Get-SharePointStorageReport.ps1`](scripts/Reporting/Get-SharePointStorageReport.ps1) op zeer grote bibliotheken stilletjes stopte met het opzoeken van versiegeschiedenis: het plafond voor retry-passes van `Invoke-GraphBatchGet` stond hardcoded op 8, maar de throttle per app-activiteit van SharePoint Online staat slechts ~1500-2500 opgeloste versie-lookups per pass toe voordat een afkoelperiode van ~60-90s zich herhaalt — op een tenant met 200k bestanden betekende dit dat ~90% van de bestanden als "gave up" werd gemarkeerd voordat de scan echt klaar was |
| Dezelfde fix toegepast op de eigen kopie van dezelfde batch-retryfunctie (`Get-FileVersionsBatch`) in [`scripts/Reporting/Remove-SharePointFileVersionsByDate.ps1`](scripts/Reporting/Remove-SharePointFileVersionsByDate.ps1), die hetzelfde hardcoded plafond van 8 passes had |
| Parameter `-MaxVersionRetryPasses` aan beide scripts toegevoegd (standaard `0` = schaalt het pass-plafond automatisch mee met het aantal requests, begrensd op 500 passes); er wordt nu een duidelijke `Write-Warning` gegeven die precies aangeeft hoeveel bestanden zijn opgegeven en de parameter voorstelt als het plafond toch nog bereikt wordt |
| [`scripts/Reporting/readme.md`](scripts/Reporting/readme.md) bijgewerkt om `-VersionBatchConcurrency` en `-MaxVersionRetryPasses` voor beide scripts te documenteren |

### 2026-07-24 (1)
| Wijziging |
|--------|
| [`scripts/Azure/VM/Azure-NVMe-Conversion.ps1`](scripts/Azure/VM/Azure-NVMe-Conversion.ps1) gedocumenteerd (stond eerder in geen enkele readme/structuurboom): [`scripts/Azure/readme.md`](scripts/Azure/readme.md) en [`scripts/Azure/VM/readme.md`](scripts/Azure/VM/readme.md) toegevoegd, plus een nieuwe categorie "Azure Infrastructure" in deze readme |
| 5 scripts die volledig gedocumenteerd waren maar nog geen menu-ingang hadden, aan [`menu.ps1`](menu.ps1) gekoppeld: [`Move-InboxToArchive.ps1`](scripts/Exchange/Move-InboxToArchive.ps1) en [`Set-Distributionlist-dynamic-static.ps1`](scripts/Exchange/Set-Distributionlist-dynamic-static.ps1) (Exchange-submenu, toetsen E/F), [`Get-M365UserLicenses.ps1`](scripts/Entra/Get-M365UserLicenses.ps1), [`Import-ConditionalAccessBaseline.ps1`](scripts/Entra/Import-ConditionalAccessBaseline.ps1), [`Set-UserManager.ps1`](scripts/Entra/Set-UserManager.ps1) (Entra-submenu, toetsen G/H/I) — en ze toegevoegd aan de Menu-tabellen in deze readme |
| [`scripts/Device/Remove-OemBloatware.ps1`](scripts/Device/Remove-OemBloatware.ps1) toegevoegd — detecteert HP/Lenovo/Dell en verwijdert OEM-bloatware via winget plus generieke Microsoft Store-rommel via AppX; standaard een proefdraai; gekoppeld aan [`menu.ps1`](menu.ps1) (toets I) |
| [`scripts/Device/DriveMapping/New-CloudDriveMapping.ps1`](scripts/Device/DriveMapping/New-CloudDriveMapping.ps1) toegevoegd — koppelt SharePoint-/OneDrive-documentbibliotheken via WebDAV aan stationsletters, voor gebruik als aanmeldscript; standaard een proefdraai |
| [`scripts/Network/UniFi/`](scripts/Network/UniFi/readme.nl.md) toegevoegd — [`UnifiApi.ps1`](scripts/Network/UniFi/UnifiApi.ps1) als gedeelde inloghelper (klassieke controller + automatische detectie van UniFi OS), [`Get-UnifiNetworkReport.ps1`](scripts/Network/UniFi/Get-UnifiNetworkReport.ps1) (HTML-documentatierapport), [`Update-UnifiFirmware.ps1`](scripts/Network/UniFi/Update-UnifiFirmware.ps1) (tooling voor firmware-upgrades met proefdraai); inloggegevens altijd via `Get-Credential`, nooit hardcoded |
| [`scripts/Intune/Compare-IntuneConfig.ps1`](scripts/Intune/Compare-IntuneConfig.ps1) toegevoegd — detectie van afwijkingen in de Intune-configuratie tussen een klanttenant en een MSP-baselineback-up, via de module `IntuneBackupAndRestore`; alleen-lezen |

### 2026-07-22 (6)
| Wijziging |
|--------|
| [`scripts/Reporting/Get-SharePointStorageReport.ps1`](scripts/Reporting/Get-SharePointStorageReport.ps1) bijgewerkt om scans van alle sites GDAP-bestendig te maken door één effectieve tenantcontext te bepalen en vast te zetten (`-TenantId`, of de GDAP-klantcontext uit `$global:cid`) voor de Graph-aanmelding, het aanmaken van de tijdelijke app en het uitgeven van app-only-tokens |
| Vangrails toegevoegd voor GDAP-/app-only-flows: duidelijkere foutmeldingen wanneer de tenantcontext van de klant ontbreekt (voer eerst `Connect-Tenant` uit of geef `-TenantId` mee) en wanneer `-ClientId` wordt opgegeven zonder een tenant-ID die te bepalen is |
| De invoer voor de checkpointsignatuur in [`Get-SharePointStorageReport.ps1`](scripts/Reporting/Get-SharePointStorageReport.ps1) bijgewerkt zodat die ook `-ForceAppOnlySingleSite` en de bepaalde tenantcontext bevat, wat botsingen voorkomt bij het hervatten vanuit een andere context |
| [`scripts/Reporting/readme.md`](scripts/Reporting/readme.md) bijgewerkt om het gedrag van de GDAP-tenantbinding bij scans van alle sites te documenteren |

### 2026-07-22 (5)
| Wijziging |
|--------|
| [`scripts/Reporting/Get-SharePointStorageReport.ps1`](scripts/Reporting/Get-SharePointStorageReport.ps1) bijgewerkt om scans van één site GDAP-bestendig te maken: wanneer `authMode=GDAP` wordt gedetecteerd, gebruikt het script voor `-SiteUrl`-scans nu automatisch het bootstrappad met tijdelijke app/app-only, om hiaten in gedelegeerde rechten te vermijden |
| Parameter `-ForceAppOnlySingleSite` toegevoegd om de app-only-bootstrap voor scans van één site expliciet af te dwingen, los van de gedetecteerde authenticatiemodus |
| [`scripts/Reporting/readme.md`](scripts/Reporting/readme.md) bijgewerkt om het nieuwe GDAP-gedrag en de parameter `-ForceAppOnlySingleSite` te documenteren |

### 2026-07-22 (4)
| Wijziging |
|--------|
| Het gedelegeerde pad van [`scripts/Reporting/Get-SharePointStorageReport.ps1`](scripts/Reporting/Get-SharePointStorageReport.ps1) robuuster gemaakt door de afhankelijkheid van ontbrekende Graph-cmdlets weg te nemen: het gebruik van `Get-MgDriveItemChild` vervangen door Graph REST-paginering via `Invoke-MgGraphRequest` voor het doorlopen van de onderliggende items van een drive |
| De fallbacks voor het opsommen van site-drives in [`Get-SharePointStorageReport.ps1`](scripts/Reporting/Get-SharePointStorageReport.ps1) bijgewerkt zodat ze in gedelegeerde/niet-app-only-takken Graph REST (`/sites/{id}/drives`) gebruiken in plaats van `Get-MgSiteDrive` |
| Het ophalen van de prullenbak in [`Get-SharePointStorageReport.ps1`](scripts/Reporting/Get-SharePointStorageReport.ps1) bijgewerkt zodat Graph REST-paginering (`/sites/{id}/recycleBin/items`) als fallback/primair gedelegeerd pad wordt gebruikt in plaats van de afhankelijkheid van de cmdlet `Get-MgSiteRecycleBinItem` |
| Niet-fatale ruis van MSAL-authority-waarschuwingen bij het verbreken van de verbinding onderdrukt door `Disconnect-MgGraph` in de opruimfase tijdelijk met waarschuwingsonderdrukking te omhullen |

### 2026-07-22 (3)
| Wijziging |
|--------|
| De afhandeling van de scanmodus in [`scripts/Reporting/Get-SharePointStorageReport.ps1`](scripts/Reporting/Get-SharePointStorageReport.ps1) bijgewerkt zodat runs voor één site (`-SiteUrl` met `/sites/...` of `/teams/...`) niet langer een tijdelijke app-registratie + app-only-bootstrap starten; de app-only-setup wordt nu alleen nog gebruikt voor tenantbrede opsomming |
| De prestaties en betrouwbaarheid van het opzoeken van één site verbeterd door de exacte site direct via het Graph-URL-pad (`/sites/{hostname}:{path}`) op te lossen in plaats van via een zoek-/filterflow |
| De prestatienotities in [`scripts/Reporting/readme.md`](scripts/Reporting/readme.md) bijgewerkt om het geoptimaliseerde pad voor één site en de verwachte opstartsnelheid te documenteren |

### 2026-07-22 (2)
| Wijziging |
|--------|
| Afhankelijkheidsprobleem in het SharePoint-rapport opgelost dat `Get-MgSite`-fouten van het type command-not-found veroorzaakte: [`load.ps1`](load.ps1), [`scripts/Startup/Install-Modules.ps1`](scripts/Startup/Install-Modules.ps1) en [`scripts/Startup/Update-Modules.ps1`](scripts/Startup/Update-Modules.ps1) bijgewerkt zodat ze `Microsoft.Graph.Sites` bevatten |
| [`scripts/Reporting/Get-SharePointStorageReport.ps1`](scripts/Reporting/Get-SharePointStorageReport.ps1) bijgewerkt met een expliciete voorafgaande modulecontrole voor `Microsoft.Graph.Authentication` en `Microsoft.Graph.Sites`, inclusief een duidelijke installatiehint wanneer modules ontbreken |
| De documentatie van moduleafhankelijkheden in [`scripts/Startup/readme.md`](scripts/Startup/readme.md) bijgewerkt zodat `Microsoft.Graph.Sites` bij de installatie-/updatevereisten staat |

### 2026-07-22 (1)
| Wijziging |
|--------|
| [`load.ps1`](load.ps1) bijgewerkt — switches `-SetupStartup` / `-RemoveStartup` voor de opstartlauncher toegevoegd; de configuratie bij de eerste run slaat nu standaardwaarden voor gedelegeerde authenticatie (`authMode`, optioneel `defaultCustomerDomain`, `useDeviceCodeAuth`) op in `load.config.ps1` |
| [`menu.ps1`](menu.ps1) bijgewerkt — Startup-acties `F` (Enable-LauncherStartup) en `G` (Disable-LauncherStartup) toegevoegd; M365-actie `H` (Test-GdapConnection) toegevoegd; het Entra-submenu bevat nu acties voor tijdelijke CA en TAP (`D`/`E`/`F`) |
| [`scripts/Startup/functies.ps1`](scripts/Startup/functies.ps1) bijgewerkt — de Graph-verbinding bij het opstarten ondersteunt nu een voorkeur voor gedelegeerde device-auth + de vereiste scopes voor de GDAP-flow; helper `Test-GdapConnection` toegevoegd voor controles van het gedelegeerde contract en de connectiviteit |
| Onderhoud van de opstartmodules bijgewerkt: [`scripts/Startup/Install-Modules.ps1`](scripts/Startup/Install-Modules.ps1) en [`scripts/Startup/Update-Modules.ps1`](scripts/Startup/Update-Modules.ps1) bevatten nu `Microsoft.Graph.Identity.DirectoryManagement` |
| [`scripts/Entra/New-TemporaryConditionalAccessPolicy.ps1`](scripts/Entra/New-TemporaryConditionalAccessPolicy.ps1) toegevoegd — maakt een tijdelijk CA-beleid voor een gebruiker/groep aan, met een venster op basis van een duur of een exacte lokale start-/einddatum en -tijd; optioneel automatisch opruimen op de eindtijd binnen dezelfde sessie |
| [`scripts/Entra/Remove-TemporaryConditionalAccessPolicies.ps1`](scripts/Entra/Remove-TemporaryConditionalAccessPolicies.ps1) toegevoegd — verwijdert één of meer tijdelijke CA-beleidsregels (`TEMP-CA -`), inclusief modi voor alleen verlopen of alles verwijderen |
| [`scripts/Entra/New-UserTemporaryAccessPass.ps1`](scripts/Entra/New-UserTemporaryAccessPass.ps1) toegevoegd — maakt een Temporary Access Pass (TAP) voor een gebruiker aan met instelbare geldigheidsduur en een optie voor eenmalig gebruik |
| De documentatie voor het bovenstaande bijgewerkt in [`readme.md`](readme.md), [`scripts/readme.md`](scripts/readme.md), [`scripts/Startup/readme.md`](scripts/Startup/readme.md) en [`scripts/Entra/readme.md`](scripts/Entra/readme.md); verduidelijkt dat het automatisch opruimen van tijdelijke CA in de huidige sessie gebeurt (er wordt geen Scheduled Task aangemaakt) |

### 2026-07-09 (8)
| Wijziging |
|--------|
| [`scripts/Reporting/Get-SharePointStorageReport.ps1`](scripts/Reporting/Get-SharePointStorageReport.ps1) — een fase "totalen per sitecollectie" toegevoegd (alleen `-Apply`, fase 2c): subsites/Teams-kanalen en de prullenbak worden nu automatisch per root-sitecollectie opgeteld in `SharePoint_SiteCollectionTotals_<timestamp>.csv`, zodat het eindtotaal direct te vergelijken is met het ene cijfer "storage used" dat het SharePoint-beheercentrum per site toont |
| De nieuwe uitvoer en de meest waarschijnlijke oorzaken van een resterend verschil met het cijfer in de beheerportal (vertraging in de timing, mappen die bij rechtenfouten stilletjes worden overgeslagen, mislukte versie-lookups) gedocumenteerd in [`scripts/Reporting/readme.md`](scripts/Reporting/readme.md) |

### 2026-07-09 (7)
| Wijziging |
|--------|
| [`scripts/Reporting/Get-SharePointStorageReport.ps1`](scripts/Reporting/Get-SharePointStorageReport.ps1) — de prullenbak-lookups (fase 2b van `-Apply` en `-RecycleBinOnly`) kort uitgebreid naar ook persoonlijke OneDrive-sites, en dat op verzoek dezelfde dag weer teruggedraaid — de prullenbakscope blijft beperkt tot SharePoint-sitecollecties, OneDrive blijft volledig uitgesloten (zowel de opslagscan als de prullenbak) |
| Een sectie "Prullenbak (recycle bin)" toegevoegd aan [`scripts/Reporting/readme.md`](scripts/Reporting/readme.md) die de (alleen-SharePoint) prullenbakscope documenteert |

### 2026-07-09 (6)
| Wijziging |
|--------|
| De omhullende map `Testing Scripts/` volledig verwijderd — de submappen dupliceerden bestaande categorienamen op het hoogste niveau op basis van werkwoord (prefix `Test-`/`Get-`) in plaats van op domein. De inhoud is samengevoegd in de bijbehorende domeinmap: `Testing Scripts/Entra/Test-M365GroupMembership.ps1` → [`Entra/`](scripts/Entra/readme.nl.md), `Testing Scripts/Exchange/*` (6 scripts) → [`Exchange/`](scripts/Exchange/readme.nl.md), `Testing Scripts/Device/Test-OpenVpnDiagnostics.ps1` → [`Device/`](scripts/Device/readme.nl.md). [`Network/`](scripts/Network/readme.nl.md), [`RDS/`](scripts/RDS/readme.nl.md) en [`SMTP/`](scripts/SMTP/readme.nl.md) (zonder bestaande tegenhanger op het hoogste niveau) zijn in plaats daarvan gepromoveerd tot eigen categoriemappen op het hoogste niveau |
| De bijbehorende readmes samengevoegd in de bestaande readme.md van elke doelmap in plaats van aparte "Testing —"-documenten te behouden |
| 10 scriptpaden in [`menu.ps1`](menu.ps1) (Exchange-auditsubmenu, Entra-auditsubmenu, Test-Ports, SMTP-tests) bijgewerkt naar de nieuwe locaties |

### 2026-07-09 (5)
| Wijziging |
|--------|
| `Testing Scripts/` en de root van de repo opgeruimd: `vias_archiver.ps1` uit `Testing Scripts/Device/` verplaatst naar een nieuwe categorie [`scripts/Teams/`](scripts/Teams/readme.nl.md) — het is een export- en archiveringstool voor Teams/SharePoint, geen diagnosescript, dus het hoorde niet onder "Testing" |
| [`Update-modules.ps1`](scripts/Startup/Update-Modules.ps1) uit de root verplaatst naar [`scripts/Startup/`](scripts/Startup/readme.nl.md) (hernoemd naar [`Update-Modules.ps1`](scripts/Startup/Update-Modules.ps1) voor consistente naamgeving) — het is een script voor moduleonderhoud zoals [`Install-Modules.ps1`](scripts/Startup/Install-Modules.ps1), geen startpunt van de repo zoals [`load.ps1`](load.ps1)/[`menu.ps1`](menu.ps1) |
| De map `Testing Scripts/SharePoint/` verwijderd (die bevatte alleen een verwijzende readme, geen script) — die verwijzing staat nu direct in `Testing Scripts/readme.md` |
| [`Test-PowerShellSyntax.ps1`](scripts/Startup/Test-PowerShellSyntax.ps1) gedocumenteerd in [`scripts/Startup/readme.md`](scripts/Startup/readme.md); daar was nog geen documentatie voor |

### 2026-07-09 (4)
| Wijziging |
|--------|
| De versiegeschiedenis-lookups van [`scripts/Reporting/Get-SharePointStorageReport.ps1`](scripts/Reporting/Get-SharePointStorageReport.ps1) geoptimaliseerd; die waren de hoofdoorzaak dat het script op grote bibliotheken leek te hangen (één sequentiële Graph-aanroep per bestand, elk met tot 6 retries en een backoff tot ~2 minuten bij throttling): (1) de lookup helemaal overslaan wanneer met zekerheid bekend is dat versiebeheer op een bibliotheek uitstaat, (2) tot 20 versie-lookups van bestanden per HTTP-aanroep bundelen via het `$batch`-endpoint van Graph in plaats van één aanroep per bestand, (3) voor deze specifieke aanroepen een korte, goedkope retry met 3 pogingen gebruiken in plaats van het hoofdbeleid voor retry/backoff, omdat een mislukte lookup veilig terugvalt op "0 versies" |
| De niet meer gebruikte functie `Get-VersionSize` verwijderd, vervangen door `Invoke-GraphBatchGet` + gebundelde resolutie in `Get-AllDriveItems` |
| [`scripts/Reporting/readme.md`](scripts/Reporting/readme.md) bijgewerkt met een sectie "Performance" die het bovenstaande documenteert |

### 2026-07-09 (3)
| Wijziging |
|--------|
| [`Deploy-OfficeTheme.ps1`](scripts/Custom%20Scripts/Intune/Desktop/Deploy-OfficeTheme.ps1), [`Deploy-Officecolors.ps1`](scripts/Custom%20Scripts/Intune/Desktop/Office%20Themes/Deploy-Officecolors.ps1) en hun thema-assets (`2026 Vias institute colours (2).thmx`, `Office Themes/`) teruggezet naar [`Custom Scripts/Intune/Desktop/`](scripts/Custom%20Scripts/Intune/Desktop/readme.nl.md) — beide scripts hebben hun download-URL hardcoded naar precies dat repopad, dus zo blijft de URL geldig zonder dat een scriptupdate + Intune-herimplementatie nodig is. [`Custom Scripts/`](scripts/Custom%20Scripts/readme.nl.md) en [`Custom Scripts/Intune/`](scripts/Custom%20Scripts/Intune/readme.nl.md) opnieuw aangemaakt als minimale mappen die alleen dienen om het pad vast te houden (alleen dit ene item) in plaats van de volledige vroegere categorie |
| [`scripts/Intune/Desktop/`](scripts/Intune/Desktop/readme.nl.md) bevat nu alleen nog de uitrol van achtergrond/vergrendelscherm/taakbalksnelkoppelingen; zowel `Intune/readme.md` als `Intune/Desktop/readme.md` verwijzen voor de Office-themascripts naar [`Custom Scripts/Intune/Desktop/`](scripts/Custom%20Scripts/Intune/Desktop/readme.nl.md) |

### 2026-07-09 (2)
| Wijziging |
|--------|
| De omhullende map [`Custom Scripts/`](scripts/Custom%20Scripts/readme.nl.md) verwijderd — die mengde generieke tooling met klantspecifieke scripts onder één verwarrend label en dupliceerde de categorie [`Intune/`](scripts/Intune/readme.nl.md). De inhoud is herverdeeld over de juiste categorieën op het hoogste niveau: `Custom Scripts/device/` → [`Device/`](scripts/Device/readme.nl.md), `Custom Scripts/DNS/` → [`DNS/`](scripts/DNS/readme.nl.md), `Custom Scripts/Save install time/` → [`Deployment/`](scripts/Deployment/readme.nl.md) (hernoemd), [`Custom Scripts/Intune/Desktop/`](scripts/Custom%20Scripts/Intune/Desktop/readme.nl.md) → samengevoegd in [`Intune/Desktop/`](scripts/Intune/Desktop/readme.nl.md) |
| De scriptpaden in [`menu.ps1`](menu.ps1) voor [`Restart-Time-Sync.ps1`](scripts/Device/Time%20sync/Restart-Time-Sync.ps1), [`detect-audiodevices.ps1`](scripts/Device/audio/detect-audiodevices.ps1) en [`Disable-internalmic.ps1`](scripts/Device/audio/Disable-internalmic.ps1) bijgewerkt naar hun nieuwe locatie in [`scripts/Device/`](scripts/Device/readme.nl.md) |
| Kruisverwijzingen in [`scripts/Intune/readme.md`](scripts/Intune/readme.md), [`scripts/Intune/Get-Autopilot/readme.md`](scripts/Intune/Get-Autopilot/readme.md) en [`scripts/readme.md`](scripts/readme.md) bijgewerkt naar de nieuwe maplocaties |
| ~~**Bekend probleem (bewust):** [`Deploy-OfficeTheme.ps1`](scripts/Custom%20Scripts/Intune/Desktop/Deploy-OfficeTheme.ps1) en [`Deploy-Officecolors.ps1`](scripts/Custom%20Scripts/Intune/Desktop/Office%20Themes/Deploy-Officecolors.ps1) hebben hun download-URL nog steeds hardcoded naar het oude pad — op verzoek ongewijzigd gelaten.~~ **Hierboven opgelost** — de scripts zijn in plaats daarvan teruggezet zodat ze weer overeenkomen met hun hardcoded URL. |

### 2026-07-09
| Wijziging |
|--------|
| Een [`readme.md`](readme.md) toegevoegd aan elke map die er nog geen had: [`scripts/`](scripts/readme.nl.md), [`scripts/Custom Scripts/`](scripts/Custom%20Scripts/readme.nl.md), [`scripts/Custom Scripts/Intune/`](scripts/Custom%20Scripts/Intune/readme.nl.md) (+ `Desktop/`, `Office Themes/`, `Add Lockscreen to start and desktop/`, `Background/`), `scripts/Custom Scripts/device/Time sync/`, [`scripts/Graph/`](scripts/Graph/readme.nl.md), [`scripts/Intune/`](scripts/Intune/readme.nl.md) (+ `Get-Autopilot/`), `scripts/Testing Scripts/`, `scripts/Testing Scripts/Network/`, `scripts/Testing Scripts/RDS/` — elk met een bestandslijst en documentatie van parameters/gebruik |
| `scripts/Custom Scripts/device/audio/Rollback-InternalMic` gecorrigeerd — het bestand miste de extensie `.ps1` |
| `scripts/Entra/remove-m365users.ps1` hernoemd naar [`Remove-M365Users.ps1`](scripts/Entra/Remove-M365Users.ps1) voor consistente naamgeving (menu.ps1 en de readmes verwezen al naar de PascalCase-vorm) |
| [`scripts/Entra/readme.md`](scripts/Entra/readme.md) gecorrigeerd — een verouderde vermelding `Distributionlist.ps1` verwijderd die in werkelijkheid [`scripts/Exchange/Set-Distributionlist-dynamic-static.ps1`](scripts/Exchange/Set-Distributionlist-dynamic-static.ps1) documenteerde; de juiste documentatie verplaatst naar [`scripts/Exchange/readme.md`](scripts/Exchange/readme.md); ontbrekende documentatie voor [`Set-UserManager.ps1`](scripts/Entra/Set-UserManager.ps1) toegevoegd |
| `scripts/Testing Scripts/SharePoint/readme.md` gecorrigeerd — dit was een verouderd duplicaat van de documentatie van [`Get-SharePointStorageReport.ps1`](scripts/Reporting/Get-SharePointStorageReport.ps1) (het script staat niet in deze map); vervangen door een verwijzing naar [`scripts/Reporting/readme.md`](scripts/Reporting/readme.md), dat nu de volledige huidige parameterset van het script documenteert (`-ClientId`, `-ClientSecret`, `-CertificateThumbprint`, `-RecycleBinOnly`, `-GraphTimeoutSec`, `-MaxGraphRetry` waren eerder niet gedocumenteerd) |
| `scripts/Custom Scripts/device/audio/readme.md` gecorrigeerd — het hoofdlettergebruik van de scriptnamen afgestemd op de werkelijke bestanden op schijf |
| Getrackte `.DS_Store`-bestanden uit git verwijderd en `.DS_Store` toegevoegd aan [`.gitignore`](.gitignore) |

### 2026-04-17
| Wijziging |
|--------|
| `scripts/Custom Scripts/Save install time/start.bat` bijgewerkt — optie `D` (installatiescripts van klanten uit de lokale map `Install`) en optie `E` (installatiescripts van klanten uit een netwerkshare) toegevoegd; voordat de uitrol begint, wordt de lokale admin `LocalAdmin` (`<wachtwoord weggelaten>`) aangemaakt/bijgewerkt, aan `Administrators` toegevoegd en worden de OOBE-skipvlaggen gezet |
| `scripts/Custom Scripts/Save install time/Browse-InstallScripts.ps1` toegevoegd — een browser die bij de klant begint, klantmappen als menu-items toont en `.ps1`-, `.bat`- en `.cmd`-scripts start |
| `scripts/Custom Scripts/Save install time/readme.md` bijgewerkt — de nieuwe menuopties `D`/`E` gedocumenteerd, inclusief dat je voor optie `D` zowel [`Browse-InstallScripts.ps1`](scripts/Deployment/Browse-InstallScripts.ps1) als de volledige map `Install` moet kopiëren, en dat de uitrolopties voor klanten `LocalAdmin` plus de OOBE-skipvlaggen voorbereiden |

### 2026-04-16
| Wijziging |
|--------|
| `scripts/Custom Scripts/Intune/Desktop/Background/Lockscreen/Make-lockscreen.ps1` bijgewerkt naar v2.0 — de bron van het vergrendelscherm afgestemd op de configuratie van de bedrijfsachtergrond (`$ImageUrl`, `$ClientName`), de directe `WebClient` vervangen door een gevalideerde internetdownloadflow (`Invoke-WebRequest`), normalisatie van GitHub-blob-/raw-URL's toegevoegd, controles op de afbeeldingssignatuur (`jpg/png/bmp`), een beveiliging tegen HTML-responses, gestructureerde Intune-logging en een veiligere afhandeling van tijdelijke downloads |
| `scripts/Custom Scripts/Intune/Desktop/Background/Lockscreen/readme.md` toegevoegd — documentatie voor configuratie, uitrol, logging, workflow en een versiegeschiedenis specifiek voor het vergrendelscherm |
| Root-[`readme.md`](readme.md) bijgewerkt — de documentatie van Intune Desktop/Background en de repositorystructuur uitgebreid met het vergrendelschermscript en de bijbehorende documentatie |

### 2026-04-13
| Wijziging |
|--------|
| `scripts/Testing Scripts/Device/vias_archiver.ps1` bijgewerkt naar v8.11 — stap 10 ondersteunt nu een niet-interactieve modus via `-Step10Only -Step10Action undo|archive|skip`; een expliciete waarschuwing toegevoegd dat archiveren/dearchiveren in Teams een actie op teamniveau is (niet per kanaal) |
| `scripts/Testing Scripts/Device/vias_archiver.ps1` bijgewerkt naar v8.12 — een soft-archive-modus per kanaal toegevoegd in stap 10 (hernoemen met een markering, met undo), inclusief de parameters voor de snelle modus `-Step10Only -ChannelAction archive|undo` en optioneel `-ChannelArchiveTag` |
| `scripts/Testing Scripts/Device/vias_archiver.ps1` bijgewerkt naar v8.13 — de flow per kanaal overgezet op de echte Graph-API voor het archiveren/dearchiveren van kanalen, de kanaalscope `ChannelSettings.ReadWrite.All` toegevoegd en een optionele fallback naar hernoemen via `-ChannelFallbackToRename` |
| `scripts/Testing Scripts/Device/vias_archiver.ps1` bijgewerkt naar v8.14 — een `-DryRun`-modus toegevoegd voor stap 10, zodat archiveren/dearchiveren van teams/kanalen (en de optionele fallback naar hernoemen) gesimuleerd kan worden zonder wijzigingen aan te brengen |
| `scripts/Testing Scripts/Device/vias_archiver.ps1` bijgewerkt naar v8.15 — `-DryRun` uitgebreid naar gedrag voor het hele script: slaat wijzigende setup-/export-/rapport-/opruimacties over, terwijl de verificatie en de gesimuleerde uitvoer van stap 10 behouden blijven |
| `scripts/Testing Scripts/Device/vias_archiver.ps1` bijgewerkt naar v8.16 — `-DryRun` laat het aanmaken van de tijdelijke app, de bootstrap van de rechten, de volledige aanmelding en de export-/rapportflow nu actief; alleen de archiveer-/dearchiveerwijzigingen van stap 10 blijven gesimuleerd |
| `scripts/Testing Scripts/Device/vias_archiver.ps1` bijgewerkt naar v8.17 — `-DryRun` voor stap 6-9 verfijnd zodat bestaan/aantallen (Teams/SharePoint/Graph) worden gevalideerd zonder exports te schrijven; het rapport van stap 11 gebruikt nu deze gepeilde aantallen |
| `scripts/Testing Scripts/Device/vias_archiver.ps1` bijgewerkt naar v8.18 — de betrouwbaarheid van het opzoeken van kanalen verbeterd (Team-/Channel-waarden uit Excel getrimd en de gecachete Graph-fallback voor kanaalresolutie hergebruikt in stap 9) om onterechte "Kanaal niet gevonden"-meldingen in de proefdraai te verminderen |
| `scripts/Testing Scripts/Device/vias_archiver.ps1` bijgewerkt naar v8.19 — genormaliseerde matching van kanaalnamen (trim/witruimte/hoofdletters) toegevoegd in de kanaalcache + de Graph-fallbacklookup, om subtiele naamverschillen tijdens een proefdraai beter af te handelen |

### 2026-04-09
| Wijziging |
|--------|
| `scripts/Custom Scripts/Intune/Desktop/Background/Desktop/Set-CorporateWallpaper.ps1` v2.1 bijgewerkt — `Set-ExecutionPolicy Bypass -Scope Process` bovenaan toegevoegd om exitcode 3 te voorkomen wanneer de execution policy van Intune het script blokkeert |

### 2026-04-08
| Wijziging |
|--------|
| [`scripts/Reporting/Licensing/genereer_licentie_overzicht.py`](scripts/Reporting/Licensing/genereer_licentie_overzicht.py) bijgewerkt — wanneer hetzelfde product met meerdere factuurperiodes op één factuur staat (Pax8 en Ingram), wordt elke periode nu als aparte rij getoond met de periode in de kolom Category/Detail, in plaats van dat ze onjuist worden opgeteld |
| [`scripts/Reporting/Licensing/genereer_rapport.ps1`](scripts/Reporting/Licensing/genereer_rapport.ps1) bijgewerkt — het CMD-venster sluit nu automatisch wanneer het als geplande taak draait; `Read-Host`-pauzes worden overgeslagen wanneer `[Environment]::UserInteractive` false is |
| [`scripts/Reporting/Licensing/genereer_rapport.bat`](scripts/Reporting/Licensing/genereer_rapport.bat) bijgewerkt — stdin wordt vanuit `NUL` doorgesluisd, zodat de interactieve pauze van Python nooit wordt geactiveerd wanneer het als geplande taak draait |

### 2026-04-01
| Wijziging |
|--------|
| [`scripts/Exchange/Migrate-Calendar.ps1`](scripts/Exchange/Migrate-Calendar.ps1) bijgewerkt — boekingsproblemen met Room Mailboxes opgelost: de wachttijd voor provisioning verhoogd van 15s naar 60s; een retrylus (5×30s) toegevoegd voor `Set-CalendarProcessing` met foutafhandeling en fallback-instructies; `BookingWindowInDays 0` gewijzigd in `1825` en `EnforceSchedulingHorizon $false` toegevoegd om stille afwijzingen van boekingen te voorkomen |

### 2026-03-30
| Wijziging |
|--------|
| `scripts/Custom Scripts/Intune/Desktop/Background/Desktop/Set-CorporateWallpaper.ps1` bijgewerkt — een idempotentiecontrole toegevoegd: downloadt de afbeelding naar temp en vergelijkt de SHA256-hash met het bestaande bestand; slaat over als de hash overeenkomt en PersonalizationCSP correct is; past toe (zonder tweede download) als de afbeelding nieuw of gewijzigd is |
| Readme bijgewerkt — sectie Intune & Autopilot: de documentatie van [`Set-CorporateWallpaper.ps1`](scripts/Intune/Desktop/Background/Desktop/Set-CorporateWallpaper.ps1) uitgebreid met een configuratietabel, uitrolstappen, het logpad en uitrolinstructies voor NinjaOne/Intune |

### 2026-03-27
| Wijziging |
|--------|
| [`scripts/Reporting/Get-ComputerLastLogon.ps1`](scripts/Reporting/Get-ComputerLastLogon.ps1) toegevoegd — rapport van de laatste aanmelding voor computers in één of meer OU's; modus `LastLogonTimestamp` (snel) of `-AllDCs` (nauwkeurig); markeert Active/Stale/Never/Disabled; exporteert een CSV met tijdstempel naar `C:\Temp\`; parameters `-InactiveDays`, `-IncludeDisabled`, `-ExportPath` |
| [`scripts/Reporting/readme.md`](scripts/Reporting/readme.md) toegevoegd — documenteert [`Get-ComputerLastLogon.ps1`](scripts/Reporting/Get-ComputerLastLogon.ps1) met een parametertabel, een overzicht van de CSV-kolommen en gebruiksvoorbeelden |
| [`scripts/Reporting/Get-ComputerLastLogon.ps1`](scripts/Reporting/Get-ComputerLastLogon.ps1) bijgewerkt — kolommen `PasswordLastSet` / `DaysSincePasswordSet` toegevoegd; nieuwe status `Active (pwd recent)` voor apparaten die onterecht als stale werden gemarkeerd door de replicatievertraging van 14 dagen van `LastLogonTimestamp` |

### 2026-03-26
| Wijziging |
|--------|
| `scripts/Custom Scripts/device/audio/Disable-internalmic.ps1` bijgewerkt — de patronen voor interne microfoons uitgebreid: Conexant-taalvarianten (EN/FR/NL), Synaptics EN, Intel SST, IDT, Cirrus Logic-drivers en meertalige namen voor microfoonarrays (FR/DE/ES/PT/IT) toegevoegd |
| Readme bijgewerkt — sectie Audio Management: een uitroltabel voor NinjaOne toegevoegd (Run as SYSTEM, geen parameters, custom field `AudioDeviceInventory`, exitcodes) voor alle drie de audioscripts |
| Readme bijgewerkt — [`Invoke-WindowsActivation.ps1`](scripts/Device/Invoke-WindowsActivation.ps1): een uitroltabel voor NinjaOne toegevoegd met Run as Administrator, exitcodes en parametervoorbeelden per scenario; een waarschuwing toegevoegd dat `-RemoveKey`/`-ReArm` `-Force` vereisen |
| `scripts/Testing Scripts/RDS/Watch-RDSLive.ps1` toegevoegd — realtime RDS-monitor: pollt elke 20s sessie-events (20/21/22/23/24/25/40), mislukte RDP-aanmeldingen (4625), lockouts (4740) en licentie-events; heartbeat per poll met het aantal sessies; draai het direct op elke RDS-server |

### 2026-03-25
| Wijziging |
|--------|
| `scripts/Testing Scripts/Network/Test-FileIODiagnostics.ps1` bijgewerkt — realtime monitor samengevoegd: FileSystemWatcher, verschil in NTFS-rechten ten opzichte van een baseline, automatische download van Sysinternals Handle.exe, verschil tussen procesmomentopnames, Kerberos-tickets op het moment van de fout, Security-auditevents (4625/4740/4656/4663/4670); stopt na 3 fouten |
| `scripts/Testing Scripts/Network/Test-FileIODiagnostics.ps1` toegevoegd — bestands-I/O-stresstest op elk pad (lokaal of UNC/gekoppelde schijf); deelt fouten in als AUTH / NETWORK / TIMEOUT / DISK / PATH; verzamelt bij de eerste fout automatisch Kerberos-tickets, net use, een SMB-poortcontrole en het Security-eventlog; parameters `-Iterations`, `-StopOnFirstError`, `-DelayMs` |
| `scripts/Testing Scripts/RDS/Test-RDSDiagnostics.ps1` bijgewerkt — analyse van RDWeb in Event Viewer toegevoegd: TerminalServices-WebAccess/Admin+Operational, TerminalServices-Gateway/Admin+Operational, IIS-/ASP.NET-fouten uit het Application-log; geactiveerd door -IncludeEventLogs |
| `scripts/Testing Scripts/RDS/Test-RDSDiagnostics.ps1` toegevoegd — diagnosticeert mislukte RDP-/RDWeb-aanmeldingen: services, register, NLA, sessielimieten, licenties, firewall, HTTPS-certificaat, IIS-app-pool, gebruikersaccount (ingeschakeld/vergrendeld/verlopen/groep), eventlogs (4625/4740/4771/20/40); log met tijdstempel naar C:\Temp\ |
| `scripts/Custom Scripts/device/Invoke-WindowsActivation.ps1` toegevoegd — Windows activeren, productcode installeren, KMS-server/-poort configureren, code verwijderen, respijtperiode resetten met ReArm; veilig als proefdraai met bevestigingsvragen; -Force om die over te slaan |
| `scripts/Custom Scripts/device/Invoke-WindowsCleanup.ps1` bijgewerkt — dynamische scan van logmappen toegevoegd (sectie 13): doorzoekt recursief de hele C:\-schijf (maximale diepte 7) naar mappen met de naam logs/log/logging/diagnostics; slaat Windows-systeemmappen en ontwikkelartefacten (node_modules, .git, venv) over; vaste paden voor Windows-systeemlogs (gearchiveerde CBS-.cab, DISM, WU, Panther, IIS); nieuwe parameter `-SkipAppLogs` |
| `scripts/Custom Scripts/device/Invoke-WindowsCleanup.ps1` bijgewerkt — scant alle gebruikersprofielen in C:\Users\ op temp, WER, thumbnail-/shadercache en browsercaches (Edge met meerdere profielen, Chrome met meerdere profielen, Firefox); de samenvatting toont de terug te winnen ruimte per categorie |
| `scripts/Custom Scripts/device/Invoke-WindowsCleanup.ps1` gecorrigeerd — waarschuwingen van de PS-analyzer opgelost: `$profile` hernoemd naar `$ffProfile`, de ongebruikte toewijzing `$dismResult` geschrapt |
| `scripts/Custom Scripts/device/Invoke-WindowsCleanup.ps1` gecorrigeerd — de null-coalescing-operator `??` vervangen door `-as [int64]` voor compatibiliteit met PowerShell 5.1 |
| `scripts/Custom Scripts/device/Invoke-WindowsCleanup.ps1` toegevoegd — uitgebreide opschoning van de Windows-schijf: tijdelijke bestanden, WU-cache, Delivery Optimization, Prefetch, geheugendumps, WER, thumbnail-/shadercache, Prullenbak, browsercaches, eventlogs, DISM-componentstore; standaard een proefdraai, `-Apply` om uit te voeren |
| [`Get-SharePointStorageReport.ps1`](scripts/Reporting/Get-SharePointStorageReport.ps1) bijgewerkt — aanpak in twee fasen (eerst alle sites/bibliotheken opsommen, daarna de opslaggegevens ophalen); syntaxfout in een inline `if` opgelost |
| [`Test-AuthNetworkDiagnostics.ps1`](scripts/Network/Test-AuthNetworkDiagnostics.ps1) toegevoegd — diagnose van authenticatie en netwerk: Event Viewer (4625/4771/4776/4740/5719), tijdsynchronisatie, Kerberos-cache, DNS, TCP, UNC-shares, optionele logscan |

### 2026-03-24
| Wijziging |
|--------|
| [`scripts/Intune/iOS-Compliance-Updater/`](scripts/Intune/iOS-Compliance-Updater/readme.nl.md) toegevoegd — werkt de minimale iOS-versie in een Intune-compliancebeleid automatisch bij via de Graph API; wekelijkse geplande taak, ondersteuning voor proefdraai, eenmalige Setup.ps1 |
| [`Get-SharePointStorageReport.ps1`](scripts/Reporting/Get-SharePointStorageReport.ps1) toegevoegd — tenantbreed SharePoint-opslagrapport met versiegeschiedenis per bestand; snelle modus (quota) en volledige recursieve scan |
| [`Test-OpenVpnDiagnostics.ps1`](scripts/Device/Test-OpenVpnDiagnostics.ps1) toegevoegd — diagnose van OpenVPN Connect: PnP-adapters, services, routes, DNS, Event Log, conflicterende VPN-software; txt-export naar `C:\Temp\` |

### 2026-03-23
| Wijziging |
|--------|
| Alle CSV-exports gaan nu naar `C:\Temp\` (Windows) of `~/Downloads/` (macOS/Linux) |
| [`Import-DnsRecords.ps1`](scripts/DNS/Import-DnsRecords.ps1) toegevoegd — lost publieke DNS op via dig (Google 8.8.8.8) en importeert A-/CNAME-records in AD DNS, standaard een proefdraai |
| [`New-M365User.ps1`](scripts/Entra/New-M365User.ps1) toegevoegd — maakt één M365-gebruiker aan via Graph, met automatisch gegenereerd wachtwoord en optionele licentie |
| [`Import-M365Users.ps1`](scripts/Entra/Import-M365Users.ps1) toegevoegd — bulksgewijs gebruikers aanmaken vanuit CSV via Graph, standaard een proefdraai, wachtwoorden in de CSV-uitvoer |
| [`Remove-M365Users.ps1`](scripts/Entra/Remove-M365Users.ps1) toegevoegd — bulksgewijs Entra ID-gebruikers verwijderen, standaard een proefdraai, CSV-rapport |
| [`Get-ExternalForwards.ps1`](scripts/Exchange/Get-ExternalForwards.ps1) toegevoegd — audit van externe doorstuurregels over alle mailboxen, CSV-export |
| [`Get-MailboxSizes.ps1`](scripts/Exchange/Get-MailboxSizes.ps1) toegevoegd — rapport van mailboxgrootte + aantal items, gesorteerd op opslag, CSV-export |
| [`Test-DkimConfig.ps1`](scripts/Exchange/Test-DkimConfig.ps1) toegevoegd — DKIM-ondertekeningsconfiguratie + validatie van DNS-CNAME/TXT, met uitvoer van de vereiste acties |
| [`Test-M365GroupMembership.ps1`](scripts/Entra/Test-M365GroupMembership.ps1) toegevoegd — audit van eigenaren en leden van M365-groepen / Teams via Graph, CSV-export |
| [`Test-DistributionGroupPermissions.ps1`](scripts/Exchange/Test-DistributionGroupPermissions.ps1) toegevoegd — beheerders van distributiegroepen, Send As, Send on Behalf, aantallen leden, CSV-export |
| [`Test-CalendarPermissions.ps1`](scripts/Exchange/Test-CalendarPermissions.ps1) toegevoegd — taalonafhankelijke audit van agendarechten, CSV-export |
| [`Test-MailboxPermissions.ps1`](scripts/Exchange/Test-MailboxPermissions.ps1) toegevoegd — audit van Full Access / Send As / Send on Behalf, CSV-export |
| Exchange-submenu (`C`) en Entra-submenu (`D`): tools voor rechtenaudits toegevoegd |
| [`Test-Ports.ps1`](scripts/Network/Test-Ports.ps1) verplaatst naar `scripts/Testing Scripts/Network/` |
| [`load.ps1`](load.ps1) — importeert modules automatisch bij het opstarten; detecteert ontbrekende modules en biedt aan ze te installeren |
| [`load.ps1`](load.ps1) toegevoegd — setup bij de eerste run (UPN + naam), slaat op in het door git genegeerde `load.config.ps1`, start het menu |
| [`menu.ps1`](menu.ps1) uitgebreid met een M365-sectie (B–E): submenu's voor Exchange, Entra ID en MSP Admin |
| [`menu.ps1`](menu.ps1) toegevoegd — interactieve launcher, met één toetsaanslag, cijfers + F-toetsen, cross-platform |
| [`scripts/Network/Test-Ports.ps1`](scripts/Network/Test-Ports.ps1) toegevoegd — TCP-poortcontrole, syntaxis voor bereiken/lijsten, meerdere doelen |
| Licentiescripts: vertaald naar het Engels, generiek gemaakt, exportmap instelbaar |
| [`create_scheduled_task.ps1`](scripts/Reporting/Licensing/create_scheduled_task.ps1) herschreven — controle op adminrechten, Python automatisch detecteren, dynamische startdatum van de trigger |
| [`scripts/Reporting/Licensing/`](scripts/Reporting/Licensing/readme.nl.md) toegevoegd — toolkit voor Pax8 + Ingram → Excel-rapport |

### 2026-03-20
| Wijziging |
|--------|
| [`start.bat`](scripts/Deployment/start.bat) v2.8 — Do it all gesplitst: A = Intune, C = AD; apparaat hernoemen (B) en AD-join (8) toegevoegd |
| [`Migrate-Calendar.ps1`](scripts/Exchange/Migrate-Calendar.ps1) v2.0 herschreven — Engels, generiek, verplichte parameters |
| SMTP-testscripts toegevoegd; `Test-SmtpRelay` toegevoegd aan [`functies.ps1`](scripts/Startup/functies.ps1) |
| [`functies.ps1`](scripts/Startup/functies.ps1) herschreven — MSOnline/AzureAD vervangen door Microsoft Graph, cross-platform |
| [`Set-CorporateWallpaper.ps1`](scripts/Intune/Desktop/Background/Desktop/Set-CorporateWallpaper.ps1), [`Set-Calendar-rights.ps1`](scripts/Exchange/Set-Calendar-rights.ps1), [`Restart-Time-Sync.ps1`](scripts/Device/Time%20sync/Restart-Time-Sync.ps1) toegevoegd |
| Alle bedrijfsspecifieke verwijzingen verwijderd; alle readmes naar het Engels vertaald |

### 2026-03-19
| Wijziging |
|--------|
| Eerste upload van de repository |

---

## Beheerder

**Sjoerd Kanon** — Securitybewust | Team- & projectgericht | Microsoft 365 & infrastructuur
