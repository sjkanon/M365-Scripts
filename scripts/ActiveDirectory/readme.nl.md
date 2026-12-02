[English](readme.md) · **Nederlands** · [Français](readme.fr.md)

[M365-Scripts](../../readme.nl.md) › [scripts](../readme.nl.md) › **ActiveDirectory**

# ActiveDirectory

Monitoring van on-prem Active Directory Domain Services — in tegenstelling tot [`Entra/`](../Entra/readme.nl.md), dat zich via Microsoft Graph op de clouddirectory richt.

---

## Scripts

| Script | Omschrijving |
|--------|-------------|
| [`Export-GPOInventory.ps1`](Export-GPOInventory.ps1) ([docs](#export-gpoinventoryps1)) | Exporteert elke GPO: koppelingen, status, datums en de instellingen erin (Beheersjablonen, GPP-register, andere extensies) naar CSV + HTML, optioneel RSoP voor één gebruiker op één server |
| [`Watch-ADAccountLockouts.ps1`](Watch-ADAccountLockouts.ps1) ([docs](#watch-adaccountlockoutsps1)) | AD elke 20 minuten controleren op vergrendelde gebruikersaccounts en alleen nieuwe vergrendelingen loggen |

---

### Export-GPOInventory.ps1

Exporteert elke GPO in het domein, alleen lezen. Draai het op een DC of een machine met RSAT Groepsbeleid (GPMC).

Schrijft naar één map: `GPO-Overview.csv` (één regel per GPO: status, aangemaakt/gewijzigd, WMI-filter, koppelingen met uitgeschakeld/afgedwongen, niet-gekoppeld, beschrijving), `GPO-Settings.csv` (één regel per instelling: beleid uit Beheersjablonen met status en categorie, GPP-registeritem met actie/key/waarde/data, en voor elke andere extensie de namen van de items erin), `AllGPOs.html`, en een GPMC-rapport per GPO in `Reports\`. Met `-RsopComputer` en `-RsopUser` ook het resulterende beleid (RSoP) van die gebruiker op die server, loopback inbegrepen.

**Parameters**

| Parameter | Beschrijving |
|-----------|-------------|
| `-OutputPath` | Exportmap. Standaard `.\GPOInventory_<domein>_<tijdstempel>` |
| `-Search` | Tekst om in elk GPO-rapport te zoeken, bv. de naam van een registerwaarde; toont de GPO's waarin die staat |
| `-RsopComputer` | Server waarvoor de RSoP gemaakt wordt (met `-RsopUser`) |
| `-RsopUser` | `DOMEIN\gebruiker` die minstens één keer op die server aangemeld is geweest |

**Voorbeelden**

```powershell
.\Export-GPOInventory.ps1
.\Export-GPOInventory.ps1 -Search 'ExcludeExplicitO365Endpoint'
.\Export-GPOInventory.ps1 -RsopComputer RDS01 -RsopUser 'CONTOSO\jdoe'
```

**Opmerkingen**

- De CSV's gebruiken `;` als scheidingsteken, zodat ze direct opengaan in een Nederlandse/Belgische Excel.
- `GPO-Overview.csv` gesorteerd op `Modified` laat zien wat er rond een incident veranderd is.

---

### Watch-ADAccountLockouts.ps1

Vraagt de **PDC Emulator** van het domein om de gebruikersaccounts die op dat moment vergrendeld zijn — bewust niet een willekeurige/lokale DC, want vergrendelingstellers en `lockoutTime` worden per DC bijgehouden en zijn alleen op de PDC Emulator gegarandeerd gezaghebbend totdat de replicatie elders is bijgewerkt.

Houdt een klein statusbestand bij (`state.json`, naast het log) zodat alleen een echt **nieuwe** vergrendeling — voor het eerst gezien, of hetzelfde account dat ontgrendeld en opnieuw vergrendeld is — in het log komt. Een account dat over vele runs vergrendeld blijft, wordt niet bij elke run opnieuw gelogd.

**Parameters**

| Parameter | Omschrijving |
|-----------|-------------|
| `-SearchBase` | Optioneel. Beperk tot één OU (distinguished name). Standaard: het hele domein |
| `-LogPath` | Ander logbestand gebruiken (standaard: `C:\ProgramData\ADLockoutMonitor\lockouts.log`) |
| `-RegisterTask` | Dit script registreren als terugkerende geplande taak in plaats van één controle uit te voeren |
| `-TaskIntervalMinutes` | Herhalingsinterval voor `-RegisterTask` (standaard: `20`) |

**Voorbeelden**

```powershell
# Eenmalige controle — hetzelfde wat de geplande taak elke 20 minuten uitvoert
.\Watch-ADAccountLockouts.ps1

# De terugkerende taak één keer registreren, op de DC/fileserver (draait als SYSTEM)
.\Watch-ADAccountLockouts.ps1 -RegisterTask

# Slechts één OU monitoren en in plaats daarvan elke 5 minuten controleren
.\Watch-ADAccountLockouts.ps1 -RegisterTask -TaskIntervalMinutes 5 -SearchBase "OU=Sales,DC=contoso,DC=com"
```

**Opmerkingen**
- Geen meldingen via e-mail/Teams — dit schrijft alleen naar het logbestand. Richt je monitoring-/RMM-tool op `lockouts.log`, of volg het met tail, om gewaarschuwd te worden.
- Voer `-RegisterTask` **één keer** uit — het registreert een geplande taak met de naam `AD Account Lockout Monitor` die daarna ditzelfde script (met jouw `-LogPath`/`-SearchBase`) elke `-TaskIntervalMinutes` opnieuw aanroept, als SYSTEM.
- Vereist de PowerShell-module `ActiveDirectory` (aanwezig op domeincontrollers; installeer op een fileserver de RSAT-feature `RSAT-AD-PowerShell` — `Install-WindowsFeature RSAT-AD-PowerShell`).
