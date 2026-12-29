**English** · [Nederlands](readme.nl.md) · [Français](readme.fr.md)

[M365-Scripts](../../../../readme.md) › [scripts](../../../readme.md) › [Intune](../../readme.md) › [Desktop](../readme.md) › **RustDesk**

# RustDesk

Backup remote support: rolls out [RustDesk](https://rustdesk.com) with **your own server** through Intune. Every device gets its own random password and delivers its RustDesk ID and password, encrypted, to an address you choose.

---

## How it works

1. `Deploy-RustDeskIntune.ps1` downloads the MSI from GitHub, checks SHA-256 and signature, builds the `.intunewin` and creates or updates the Intune app.
2. On the device, `Install-RustDesk-Intune.ps1` (as SYSTEM) installs RustDesk, sets your server and key, allows only the permanent password, and sets a new random 24-character password.
3. ID and password are encrypted on the device with your RSA public key and sent over https. The receiver only needs to store them; only the holder of the private key can read them.
4. Detection reports "installed" only after delivery succeeded. If delivery fails, Intune retries later.

## Scripts

| Script | Description |
|--------|-------------|
| [`Deploy-RustDeskIntune.ps1`](Deploy-RustDeskIntune.ps1) ([docs](#deploy-rustdeskintuneps1)) | The script you run (PowerShell 7, on Windows) |
| [`Install-RustDesk-Intune.ps1`](Install-RustDesk-Intune.ps1) | Install command of the Win32 app |
| [`Uninstall-RustDesk-Intune.ps1`](Uninstall-RustDesk-Intune.ps1) | Uninstall command: MSI, service settings and marker |
| [`Detect-RustDesk-Intune.ps1`](Detect-RustDesk-Intune.ps1) | Detection script (64-bit) |
| [`Test-RustDeskInstall.ps1`](Test-RustDeskInstall.ps1) | Test on a throwaway Windows machine in GitHub Actions |

## Configuration file

A JSON file you pass with `-ConfigPath`. It contains a token: **never commit it**. It is part of the package, so a local administrator can read it; the token only allows delivering, not reading.

| Field | Meaning |
|---|---|
| `Server` | Host name of the RustDesk server |
| `ServerKey` | Public key of the server (`id_ed25519.pub`) |
| `ReportUrl` | https address that receives the POST |
| `ReportToken` | Token that identifies the customer |
| `ReportKeyModulus` | RSA public key (4096-bit, base64), modulus |
| `ReportKeyExponent` | Same key, exponent (usually `AQAB`) |

The device sends `{"token", "pc", "data"}`; `data` is base64 of RSA-OAEP (SHA-1) over `{"id", "ww"}` (`ww` = password).

### Deploy-RustDeskIntune.ps1

**Parameters**

| Parameter | Default | Description |
|---|---|---|
| `-AssignmentGroupName` | *(required)* | Entra group assigned as Required; only used on creation. Not needed with `-PackageOnly` |
| `-ConfigPath` | *(required)* | Configuration file, see above |
| `-RustDeskVersion` | latest | RustDesk version |
| `-WorkingDirectory` | `C:\Temp\RustDeskDeploy` | Work folder; the token is removed from it afterwards |
| `-AppDisplayName` | `RustDesk (backup remote support)` | Name used to find the app again |
| `-PackageOnly` | off | Only build the `.intunewin` |
| `-Force` | off | Skip the confirmation |
| `-TenantId`, `-ClientId`, `-CertificateThumbprint`, `-AppOnly`, `-IntuneWinAppUtilPath`, `-MinimumSupportedWindowsRelease` | — | Same as in [ClaudeDesktop](../ClaudeDesktop/readme.md) |

**Examples**

```powershell
.\Deploy-RustDeskIntune.ps1 -AssignmentGroupName "SG-Apps-RustDesk-Pilot" -ConfigPath C:\Beheer\rustdesk.config.json
.\Deploy-RustDeskIntune.ps1 -ConfigPath C:\Beheer\rustdesk.config.json -PackageOnly
```

**Notes**

- Start with a pilot group. Assigning to all devices gives whoever holds the passwords unattended access to all of them.
- Every update of the app sets and delivers a new password.
- RustDesk only accepts the password as a command-line argument, so it is briefly visible to administrators and in process auditing that records command lines.
- Logs without the password: `%ProgramData%\RustDeskDeploy\install.log` and `msi.log`.
- Installing, delivering, detecting and uninstalling are tested on Windows in GitHub Actions. Not tested: a rollout through Intune itself.
