[English](readme.md) · **Nederlands** · [Français](readme.fr.md)

[M365-Scripts](../../../../readme.nl.md) › [scripts](../../../readme.nl.md) › [Intune](../../readme.nl.md) › [Desktop](../readme.nl.md) › **RustDesk**

# RustDesk

Reserve voor hulp op afstand: rolt [RustDesk](https://rustdesk.com) met **je eigen server** uit via Intune. Elk apparaat krijgt een eigen willekeurig wachtwoord en levert zijn RustDesk-ID en wachtwoord versleuteld af op een adres dat je zelf kiest.

---

## Hoe het werkt

1. `Deploy-RustDeskIntune.ps1` haalt de MSI van GitHub, controleert SHA-256 en handtekening, bouwt de `.intunewin` en maakt of werkt de Intune-app bij.
2. Op het apparaat installeert `Install-RustDesk-Intune.ps1` (als SYSTEM) RustDesk, stelt je server en sleutel in, staat alleen het vaste wachtwoord toe en zet een nieuw willekeurig wachtwoord van 24 tekens.
3. ID en wachtwoord worden op het apparaat versleuteld met jouw publieke RSA-sleutel en via https verstuurd. De ontvanger hoeft ze alleen te bewaren; alleen wie de privésleutel heeft kan ze lezen.
4. De detectie meldt pas "geïnstalleerd" als het afleveren gelukt is. Lukt dat niet, dan probeert Intune het later opnieuw.

## Scripts

| Script | Omschrijving |
|--------|-------------|
| [`Deploy-RustDeskIntune.ps1`](Deploy-RustDeskIntune.ps1) ([docs](#deploy-rustdeskintuneps1)) | Het script dat je uitvoert (PowerShell 7, op Windows) |
| [`Install-RustDesk-Intune.ps1`](Install-RustDesk-Intune.ps1) | Installatieopdracht van de Win32-app |
| [`Uninstall-RustDesk-Intune.ps1`](Uninstall-RustDesk-Intune.ps1) | Verwijderopdracht: MSI, instellingen van de service en markering |
| [`Detect-RustDesk-Intune.ps1`](Detect-RustDesk-Intune.ps1) | Detectiescript (64-bit) |
| [`Test-RustDeskInstall.ps1`](Test-RustDeskInstall.ps1) | Test op een wegwerp-Windows in GitHub Actions |

## Configuratiebestand

Een JSON-bestand dat je meegeeft met `-ConfigPath`. Er staat een token in: **nooit in git zetten**. Het gaat mee in het pakket, dus een lokale beheerder kan het lezen; met het token kun je alleen afleveren, niet opvragen.

| Veld | Betekenis |
|---|---|
| `Server` | Hostnaam van de RustDesk-server |
| `ServerKey` | Publieke sleutel van de server (`id_ed25519.pub`) |
| `ReportUrl` | https-adres dat de POST ontvangt |
| `ReportToken` | Token dat de klant aanwijst |
| `ReportKeyModulus` | Publieke RSA-sleutel (4096 bit, base64), modulus |
| `ReportKeyExponent` | Dezelfde sleutel, exponent (meestal `AQAB`) |

Het apparaat stuurt `{"token", "pc", "data"}`; `data` is base64 van RSA-OAEP (SHA-1) over `{"id", "ww"}` (`ww` = wachtwoord).

### Deploy-RustDeskIntune.ps1

**Parameters**

| Parameter | Standaard | Omschrijving |
|---|---|---|
| `-AssignmentGroupName` | *(verplicht)* | Entra-groep die als Required wordt toegewezen; alleen bij het aanmaken. Niet nodig met `-PackageOnly` |
| `-ConfigPath` | *(verplicht)* | Configuratiebestand, zie hierboven |
| `-RustDeskVersion` | nieuwste | Versie van RustDesk |
| `-WorkingDirectory` | `C:\Temp\RustDeskDeploy` | Werkmap; het token wordt er na afloop uit verwijderd |
| `-AppDisplayName` | `RustDesk (backup remote support)` | Naam waarmee de app wordt teruggevonden |
| `-PackageOnly` | uit | Alleen de `.intunewin` bouwen |
| `-Force` | uit | Sla de bevestiging over |
| `-TenantId`, `-ClientId`, `-CertificateThumbprint`, `-AppOnly`, `-IntuneWinAppUtilPath`, `-MinimumSupportedWindowsRelease` | — | Gelijk aan [ClaudeDesktop](../ClaudeDesktop/readme.nl.md) |

**Voorbeelden**

```powershell
.\Deploy-RustDeskIntune.ps1 -AssignmentGroupName "SG-Apps-RustDesk-Pilot" -ConfigPath C:\Beheer\rustdesk.config.json
.\Deploy-RustDeskIntune.ps1 -ConfigPath C:\Beheer\rustdesk.config.json -PackageOnly
```

**Opmerkingen**

- Begin met een proefgroep. Wijs je alle apparaten toe, dan heeft wie de wachtwoorden heeft onbemand toegang tot allemaal.
- Elke update van de app zet een nieuw wachtwoord en levert dat af.
- RustDesk neemt het wachtwoord alleen aan als opdrachtregelargument; het is dus even zichtbaar voor beheerders en in procesauditing die opdrachtregels vastlegt.
- Logs zonder wachtwoord: `%ProgramData%\RustDeskDeploy\install.log` en `msi.log`.
- Installeren, afleveren, detecteren en verwijderen zijn getest op Windows in GitHub Actions. Niet getest: een uitrol via Intune zelf.
