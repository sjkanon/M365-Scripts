**English** · [Nederlands](readme.nl.md) · [Français](readme.fr.md)

[M365-Scripts](../../readme.md) › [scripts](../readme.md) › **ActiveDirectory**

# ActiveDirectory

On-prem Active Directory Domain Services monitoring — as opposed to [`Entra/`](../Entra/readme.md), which targets the cloud directory via Microsoft Graph.

---

## Scripts

| Script | Description |
|--------|-------------|
| [`Export-GPOInventory.ps1`](Export-GPOInventory.ps1) ([docs](#export-gpoinventoryps1)) | Export every GPO: links, status, dates and the settings inside (Administrative Templates, GPP registry, other extensions) to CSV + HTML, optional RSoP for one user on one server |
| [`Watch-ADAccountLockouts.ps1`](Watch-ADAccountLockouts.ps1) ([docs](#watch-adaccountlockoutsps1)) | Monitor AD for locked-out user accounts, log only new lockouts, every 20 minutes |

---

### Export-GPOInventory.ps1

Exports every GPO in the domain, read only. Run on a DC or a machine with RSAT Group Policy (GPMC).

Writes to one folder: `GPO-Overview.csv` (one row per GPO: status, created/modified, WMI filter, links with disabled/enforced, unlinked flag, description), `GPO-Settings.csv` (one row per setting: Administrative Templates policy with state and category, Group Policy Preferences registry item with action/key/value/data, and for every other extension the item names it contains), `AllGPOs.html`, and a GPMC report per GPO under `Reports\`. With `-RsopComputer` and `-RsopUser` it also writes the resultant set of policy for that user on that server, loopback included.

**Parameters**

| Parameter | Description |
|-----------|-------------|
| `-OutputPath` | Export folder. Default `.\GPOInventory_<domain>_<timestamp>` |
| `-Search` | Text to look for in every GPO report, e.g. a registry value name; lists the GPOs that contain it |
| `-RsopComputer` | Server to build the RSoP for (with `-RsopUser`) |
| `-RsopUser` | `DOMAIN\user` who has signed in on that server at least once |

**Examples**

```powershell
.\Export-GPOInventory.ps1
.\Export-GPOInventory.ps1 -Search 'ExcludeExplicitO365Endpoint'
.\Export-GPOInventory.ps1 -RsopComputer RDS01 -RsopUser 'CONTOSO\jdoe'
```

**Notes**

- The CSVs use `;` as delimiter so they open straight in a Dutch/Belgian Excel.
- `GPO-Overview.csv` sorted on `Modified` shows what changed around an incident.

---

### Watch-ADAccountLockouts.ps1

Queries the domain's **PDC Emulator** for currently locked-out user accounts — deliberately not a random/local DC, since lockout counters and `lockoutTime` are tracked per-DC and only guaranteed authoritative on the PDC Emulator until replication catches up elsewhere.

Keeps a small state file (`state.json`, next to the log) so only a genuinely **new** lockout — first time seen, or an unlock-then-relock of the same account — gets written to the log. An account that stays locked across many runs is not re-logged every run.

**Parameters**

| Parameter | Description |
|-----------|-------------|
| `-SearchBase` | Optional. Limit to one OU (distinguished name). Default: whole domain |
| `-LogPath` | Override the log file (default: `C:\ProgramData\ADLockoutMonitor\lockouts.log`) |
| `-RegisterTask` | Register this script as a recurring Scheduled Task instead of running a single check |
| `-TaskIntervalMinutes` | Repetition interval for `-RegisterTask` (default: `20`) |

**Examples**

```powershell
# One-off check — same thing the scheduled task runs every 20 minutes
.\Watch-ADAccountLockouts.ps1

# Register the recurring task once, on the DC/file server (runs as SYSTEM)
.\Watch-ADAccountLockouts.ps1 -RegisterTask

# Only monitor one OU, check every 5 minutes instead
.\Watch-ADAccountLockouts.ps1 -RegisterTask -TaskIntervalMinutes 5 -SearchBase "OU=Sales,DC=contoso,DC=com"
```

**Notes**
- No email/Teams alerting — this only writes to the log file. Point your monitoring/RMM tool at `lockouts.log`, or tail it, to get alerted.
- Run `-RegisterTask` **once** — it registers a Scheduled Task named `AD Account Lockout Monitor` that then re-invokes this same script (with your `-LogPath`/`-SearchBase`) every `-TaskIntervalMinutes`, as SYSTEM.
- Requires the `ActiveDirectory` PowerShell module (present on Domain Controllers; on a file server, install the RSAT `RSAT-AD-PowerShell` feature — `Install-WindowsFeature RSAT-AD-PowerShell`).
