**English** · [Nederlands](readme.nl.md) · [Français](readme.fr.md)

[M365-Scripts](../../readme.md) › [scripts](../readme.md) › **Exchange**

# Exchange Scripts

Scripts for Exchange Online calendar, mailbox, and distribution group management.

---

## Sign-in

Every script signs in through [`Connect-M365.ps1`](../Startup/readme.md#connect-m365ps1): **delegated by default** — you sign in as yourself, with a device code when `load.config.ps1` sets `useDeviceCodeAuth`, and under GDAP the customer tenant is reached with `-DelegatedOrganization` (`-Organization` only applies to app-only sign-in). App-only on request with `-ClientId` + `-CertificateThumbprint`, or `-AppOnly` to take both from `graph.appid.json`. An existing session for the same tenant is reused, and a script only disconnects what it opened itself. All scripts here need PowerShell 7.

Graph is the standard. Where a script still uses Exchange Online PowerShell, or still defaults to app-only, this is why:

| Script | Uses | Default sign-in | Why |
|--------|------|-----------------|-----|
| `Test-MailboxPermissions`, `Test-DistributionGroupPermissions`, `Set-Distributionlist-dynamic-static` | Exchange Online | Delegated | Graph has no API for Full Access, Send As, Send on Behalf, `ManagedBy` or dynamic distribution groups |
| `Get-DistributionGroupMembers` | Exchange Online | Delegated | Graph lists group members, but not dynamic distribution groups, `ManagedBy` owners or mail contacts the way the report shows them |
| `Test-CalendarPermissions`, `Set-Calendar-rights` | Exchange Online | Delegated | Graph's `calendarPermissions` reaches another user's calendar only app-only or when you already have rights on it, and has no roles like `PublishingEditor`; Exchange accepts your admin role for every mailbox |
| `Get-ExternalForwards`, `Test-DkimConfig`, `Get-MessageTraceReport` | Exchange Online | Delegated | No Graph API for mailbox forwarding, DKIM or message trace |
| `Get-MailboxSizes` | Exchange Online | Delegated | Graph's `getMailboxUsageDetail` report is aggregated, a day or more behind, and shows concealed names when the tenant hides user details |
| `Move-InboxToArchive`, `Restore-MailboxMessages`, `Remove-PhishingMessage` (Graph engine) | Graph (+ Exchange) | **App-only** (temporary app) | A delegated token reaches another user's mailbox only with Full Access on it (`Mail.ReadWrite.Shared`). `-Delegated` takes that route when you have (or, in `Move-InboxToArchive`, are given) Full Access — not under GDAP |
| `Get-CalendarMappings`, `Convert-SharedCalendarToResource`, `Move-SharedCalendar` | Graph (+ Exchange) | **App-only** (temporary app) | Cannot be otherwise: they read every user's calendar list or write into a resource mailbox, which no delegated token reaches. No `-Delegated` |
| `Send-MailboxForward` | Exchange + Graph | Delegated for the rule, **app-only** (temporary app) for the backfill | No Graph API for mailbox forwarding; forwarding another user's mail over Graph needs `Mail.Send` app-only, or Full Access plus Send As delegated (`-Delegated`) — not under GDAP |
| `Migrate-Calendar` | Graph + Exchange | Delegated to read, **app-only** to write | Graph reads group calendars only delegated, and writes into the new mailbox only app-only |

The temporary app is created with a delegated sign-in (Global Administrator or Privileged Role Administrator) and removed again when the run ends. In `Get-CalendarMappings`, `Convert-SharedCalendarToResource`, `Move-SharedCalendar`, `Remove-PhishingMessage`, `Restore-MailboxMessages` and `Send-MailboxForward` that sign-in is always a **device code over plain REST**, whatever `load.config.ps1` says: those scripts also talk to Exchange Online, whose MSAL clashes with the Graph SDK's, so they never load the SDK for it. `Move-InboxToArchive` and `Migrate-Calendar` use `Connect-M365Graph` for it and follow `load.config.ps1`.

---

## Scripts

| Script | Description |
|--------|-------------|
| [`Migrate-Calendar.ps1`](Migrate-Calendar.ps1) ([docs](#migrate-calendarps1)) | Migrate a shared M365 Group calendar to a Room Mailbox |
| [`Move-SharedCalendar.ps1`](Move-SharedCalendar.ps1) ([docs](#move-sharedcalendarps1)) | **All in one**: find a calendar by keyword, move it into a resource mailbox, list who has to switch — one sign-in |
| [`Convert-SharedCalendarToResource.ps1`](Convert-SharedCalendarToResource.ps1) ([docs](#convert-sharedcalendartoresourceps1)) | Move a shared calendar out of a user's mailbox into its own room/equipment mailbox — items, series, attachments and rights included |
| [`Set-Calendar-rights.ps1`](Set-Calendar-rights.ps1) ([docs](#set-calendar-rightsps1)) | Grant calendar folder permissions to a user |
| [`Set-Distributionlist-dynamic-static.ps1`](Set-Distributionlist-dynamic-static.ps1) ([docs](#set-distributionlist-dynamic-staticps1)) | Resolve a dynamic distribution group's members into a regular (static) group |
| [`Move-InboxToArchive.ps1`](Move-InboxToArchive.ps1) ([docs](#move-inboxtoarchiveps1)) | Move all (or date-filtered) Inbox messages of a mailbox to its Archive folder |
| [`Send-MailboxForward.ps1`](Send-MailboxForward.ps1) ([docs](#send-mailboxforwardps1)) | Forward all mail of a mailbox to another address: a forwarding rule for new mail, plus the mail of the last N days — temporary app registration, preview by default |
| [`Test-CalendarPermissions.ps1`](Test-CalendarPermissions.ps1) ([docs](#test-calendarpermissionsps1)) | Audit calendar folder permissions |
| [`Get-CalendarMappings.ps1`](Get-CalendarMappings.ps1) ([docs](#get-calendarmappingsps1)) | Where each calendar is actually mapped in Outlook, next to the rights behind it — or find one calendar by keyword (`-Search balie`) |
| [`Test-MailboxPermissions.ps1`](Test-MailboxPermissions.ps1) ([docs](#test-mailboxpermissionsps1)) | Audit Full Access, Send As, Send on Behalf delegation |
| [`Test-DistributionGroupPermissions.ps1`](Test-DistributionGroupPermissions.ps1) ([docs](#test-distributiongrouppermissionsps1)) | Audit DG managers, Send As, Send on Behalf, member counts |
| [`Test-DkimConfig.ps1`](Test-DkimConfig.ps1) ([docs](#test-dkimconfigps1)) | Validate DKIM signing config and DNS records |
| [`Get-ExternalForwards.ps1`](Get-ExternalForwards.ps1) ([docs](#get-externalforwardsps1)) | Audit mailboxes with external forwarding |
| [`Get-MailboxSizes.ps1`](Get-MailboxSizes.ps1) ([docs](#get-mailboxsizesps1)) | Report mailbox sizes and item counts |
| [`Get-DistributionGroupMembers.ps1`](Get-DistributionGroupMembers.ps1) ([docs](#get-distributiongroupmembersps1)) | Who is on which distribution list, as an Excel workbook the customer can read — or only the lists holding one address (`-Member jan@contoso.com`) or a whole domain (`-Member @be.verizon.com`) |
| [`Get-MessageTraceReport.ps1`](Get-MessageTraceReport.ps1) ([docs](#get-messagetracereportps1)) | Trace who received what, at what exact time, and where it was forwarded to |
| [`Remove-PhishingMessage.ps1`](Remove-PhishingMessage.ps1) ([docs](#remove-phishingmessageps1)) | Delete a phishing message from one, several, or all mailboxes — dry-run by default |
| [`Restore-MailboxMessages.ps1`](Restore-MailboxMessages.ps1) ([docs](#restore-mailboxmessagesps1)) | Put messages that were moved or deleted on a given day back in their original folder, and report **who** moved or deleted them — preview by default |

---

### Migrate-Calendar.ps1

Migrates a shared M365 Group calendar to a Room Mailbox. Solves the problem of group members receiving email notifications for every calendar event — a Room Mailbox uses the same booking mechanism as a meeting room: no notifications, auto-accept, visible to everyone.

**How it works**

1. Signs in to Graph as yourself (delegated) and to Exchange Online
2. Reads the events from the M365 Group calendar — delegated, the only way Graph allows
3. Creates a **temporary** App Registration with `Calendars.ReadWrite` (plus `Group.ReadWrite.All` with `-DeleteSourceGroup`), or uses your own app
4. Creates a Room Mailbox as the destination calendar, configures AutoAccept and sets Default permissions to Reviewer
5. Copies the events to the Room Mailbox with the app-only token
6. Optionally deletes the source M365 Group
7. Removes the temporary App Registration — also when the run fails

> Two kinds of access because Microsoft decides so: group calendars can only be read delegated, and a mailbox that is not yours can only be written app-only.

The temporary app's secret lives two hours, is never shown, and the app is deleted at the end. (Before October 2026 the script created a permanent `HolidaysCalendarMigration` app and printed its secret.) The delegated sign-in follows `load.config.ps1`: device code with `useDeviceCodeAuth`, the GDAP customer under GDAP.

**Parameters**

| Parameter | Required | Default | Description |
|-----------|----------|---------|-------------|
| `-TenantId` | No | GDAP customer / your sign-in | Tenant ID or domain |
| `-AdminUPN` | No | — | Admin who runs it (must be a member of the source group). Only used to warn when you signed in with another account |
| `-ClientId` | No | — | Your own App Registration for writing, with `-ClientSecret` or `-CertificateThumbprint`. If omitted, a temporary one is created and removed |
| `-ClientSecret` | No | — | Client secret for `-ClientId` |
| `-CertificateThumbprint` | No | — | Certificate thumbprint for `-ClientId` |
| `-AppOnly` | No | off | Your own app with `ClientId` and `CertificateThumbprint` from `graph.appid.json` |
| `-AppName` | No | `CalendarMigration-Temp` | Name prefix of the temporary App Registration |
| `-SourceGroupMail` | No | — | Email address of the source M365 Group |
| `-SourceGroupDisplayName` | No | — | Display name of the source group (used as fallback lookup) |
| `-DestinationType` | No | `Room` | Destination mailbox type: `Room` or `Shared` |
| `-DestinationDisplayName` | No | `Holidays Calendar` | Display name of the destination mailbox |
| `-DestinationAlias` | No | `holidays-calendar` | Alias of the destination mailbox |
| `-DestinationEmail` | No | — | SMTP address of the destination mailbox |
| `-DaysBack` | No | `365` | Days back for event retrieval |
| `-DaysForward` | No | `730` | Days forward for event retrieval |
| `-DeleteSourceGroup` | No | `$false` | Delete the M365 Group after migration |

**Examples**

```powershell
# Temporary App Registration, removed again at the end
.\Migrate-Calendar.ps1 `
    -TenantId     "contoso.onmicrosoft.com" `
    -AdminUPN     "admin@contoso.com" `
    -SourceGroupMail "holidays@contoso.com"

# Your own App Registration (Calendars.ReadWrite application permission)
.\Migrate-Calendar.ps1 `
    -TenantId     "contoso.onmicrosoft.com" `
    -AppOnly `
    -SourceGroupMail "holidays@contoso.com"

# Dry run — no changes
.\Migrate-Calendar.ps1 `
    -TenantId     "xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx" `
    -AdminUPN     "admin@contoso.com" `
    -SourceGroupMail "holidays@contoso.com" `
    -WhatIf
```

**Required permissions**

| Permission | Purpose |
|-----------|---------|
| Exchange Admin or Global Admin | Create Room Mailbox |
| Global Administrator or Privileged Role Administrator | Create the temporary App Registration and grant it its permission (not needed with your own app) |
| Member of the source M365 Group | Read group calendar via delegated access |

**Required modules:** `ExchangeOnlineManagement`, `Microsoft.Graph.Authentication`, `.Applications`, `.Calendar`, `.Groups` — installed by `scripts\Startup\Install-Modules.ps1`.

---

### Set-Calendar-rights.ps1

Grants a user access rights on another user's calendar in Exchange Online, or changes the rights the user already has there. The calendar is found by folder type, so the mailbox language does not matter (`\Agenda`, `\Calendrier`, `\Calendar`, ...). Connects to Exchange Online itself (delegated by default).

Stays on Exchange Online: Graph's `calendarPermissions` can only change another user's calendar app-only or when you already have rights on it, and has no roles like `PublishingEditor` or `Contributor`. The default domain is still read with `Get-AcceptedDomain` — the Exchange session is open anyway, so a Graph sign-in just for `/domains` would add nothing.

**Parameters**

| Parameter | Required | Description |
|-----------|----------|-------------|
| `-User` | Yes | User receiving the rights: UPN, or name without domain (the default domain is appended) |
| `-TargetMailbox` | Yes | Mailbox whose calendar is shared: UPN, or name without domain |
| `-AccessRights` | Yes | Access level (see table below) |
| `-TenantId` | No | Tenant ID or domain. Default: the GDAP customer (`authMode = 'GDAP'` in `load.config.ps1`), otherwise your own tenant |
| `-ClientId` / `-CertificateThumbprint` | No | App-only sign-in with your own app (needs `Exchange.ManageAsApp` and an Exchange role). Without them: delegated, as yourself |
| `-AppOnly` | No | App-only with the tenant's `ClientId` and `CertificateThumbprint` from `graph.appid.json` |

**Access levels**

| Value | Description |
|-------|-------------|
| `Owner` | Full control including deletion and folder management |
| `PublishingEditor` | Read, create, modify, delete and create subfolders |
| `Editor` | Read, create, modify and delete |
| `Author` | Read and create, modify/delete own items |
| `Reviewer` | Read-only |
| `AvailabilityOnly` | Free/busy only |
| `LimitedDetails` | Free/busy with limited details |

**Examples**

```powershell
# Grant Reviewer rights
.\Set-Calendar-rights.ps1 -User j.doe -TargetMailbox a.smith -AccessRights Reviewer

# Dry run, with full addresses
.\Set-Calendar-rights.ps1 -User j.doe@contoso.com -TargetMailbox a.smith@contoso.com -AccessRights Editor -WhatIf
```

---

### Set-Distributionlist-dynamic-static.ps1

Resolves the members currently matching a Dynamic Distribution Group's filter and copies them into a regular (static) distribution group — creating the target group if it doesn't exist. Also exports the resolved member list to CSV. Connects to Exchange Online itself (delegated by default); an existing session for the same tenant is reused.

**Parameters**

| Parameter | Required | Description |
|-----------|----------|-------------|
| `-DynamicGroupIdentity` | Yes | Source dynamic distribution group (name, alias, DN, or SMTP address) |
| `-TargetGroupIdentity` | Yes | Target regular distribution group — created if it doesn't exist |
| `-TargetDisplayName` | No | Display name for a new target group (default: `<DynamicDisplayName> Static`) |
| `-TargetAlias` | No | Alias for a new target group (default: `<DynamicAlias>-static`) |
| `-TargetPrimarySmtpAddress` | No | SMTP address for a new target group (default: dynamic group's current primary SMTP) |
| `-CopyManagersFromDynamic` | No | Copy `ManagedBy` owners from the dynamic group to the target group (default: on) |
| `-DisableCopyManagersFromDynamic` | No | Disable copying `ManagedBy` owners |
| `-MakeDynamicAddressTemporary` | No | Give the dynamic group a temporary primary SMTP first, freeing its address for the target group (default: on) |
| `-DisableMakeDynamicAddressTemporary` | No | Disable the automatic temporary SMTP change |
| `-ClearTargetMembers` | No | Remove existing target members before adding the resolved dynamic members |
| `-ExportCsvPath` | No | CSV export path for resolved members (default: `C:\Temp\DynamicGroupMembers_<timestamp>.csv` on Windows, `~/Downloads` on Linux/macOS) |
| `-SkipMemberAdd` | No | Only resolve and export members, do not modify the target group |
| `-RenameDynamicGroupTo` | No | Rename the source dynamic distribution group after processing |
| `-TenantId` | No | Tenant ID or domain. Default: the GDAP customer (`authMode = 'GDAP'` in `load.config.ps1`), otherwise your own tenant |
| `-ClientId` / `-CertificateThumbprint` | No | App-only sign-in with your own app (needs `Exchange.ManageAsApp` and an Exchange role). Without them: delegated, as yourself |
| `-AppOnly` | No | App-only with the tenant's `ClientId` and `CertificateThumbprint` from `graph.appid.json` |

**Examples**

```powershell
# Resolve dynamic group and populate regular group
.\Set-Distributionlist-dynamic-static.ps1 -DynamicGroupIdentity "All Sales" -TargetGroupIdentity "All Sales Static"

# Full refresh of target group members
.\Set-Distributionlist-dynamic-static.ps1 -DynamicGroupIdentity sales@contoso.com -TargetGroupIdentity sales-static@contoso.com -ClearTargetMembers

# Dry run
.\Set-Distributionlist-dynamic-static.ps1 -DynamicGroupIdentity "All Staff" -TargetGroupIdentity "All Staff Static" -WhatIf

# Convert and rename the original dynamic group
.\Set-Distributionlist-dynamic-static.ps1 -DynamicGroupIdentity "All Sales" -TargetGroupIdentity "All Sales Static" -RenameDynamicGroupTo "All Sales (Legacy Dynamic)"

# Free up the dynamic group's SMTP address for the new static group
.\Set-Distributionlist-dynamic-static.ps1 -DynamicGroupIdentity "All Sales" -TargetGroupIdentity "All Sales Static" -MakeDynamicAddressTemporary
```

**Notes**
- Requires the ExchangeOnlineManagement module; the script connects itself
- Dynamic Distribution Groups are Exchange objects with no Graph API; this script uses Exchange cmdlets, not Graph

---

### Move-InboxToArchive.ps1

Moves every message in a mailbox's Inbox to its Archive folder — the same folder Outlook's "Archive" button targets. Optionally restrict the scope to a date range (`-After` / `-Before`). Uses Microsoft Graph's `$batch` endpoint to move messages in batches of 20, with retry/backoff on throttling (429/503). Default behavior is safe preview mode — pass `-Apply` to actually move messages.

**Authentication (default: automatic, no Full Access needed)**

App-only is the default here because a delegated Graph token reaches another user's mailbox only with Full Access on it, which an Exchange admin role does not give.

By default the script archives any mailbox in the tenant without requiring Full Access on it. It connects delegated through `Connect-M365Graph` (`Application.ReadWrite.All` + `AppRoleAssignment.ReadWrite.All`; device code and GDAP customer per `load.config.ps1`, an existing session with those scopes is reused), creates a short-lived temporary App Registration, self-grants it `Mail.ReadWrite` application permission (no separate admin-consent screen — the delegated role does that), uses it for the mailbox operations, and removes it again when the script finishes. This mirrors the temporary-app pattern in `Get-SharePointStorageReport.ps1` / `Remove-SharePointFileVersionsByDate.ps1`. Requires Global Administrator or Privileged Role Administrator for that one-time setup, and the `Microsoft.Graph.Applications` module.

- `-Delegated` skips all of that and uses a plain delegated `Mail.ReadWrite` + `Mail.ReadWrite.Shared` session instead (`Mail.ReadWrite.Shared` is what reaches another user's mailbox) — needs Exchange Admin, not Entra app-creation rights. **Not under GDAP**: a partner account is not in the customer's directory, so it cannot be given Full Access; the script stops with that message. For a mailbox other than the signed-in user's own, the script connects to Exchange Online (`Connect-M365Exchange`), grants that account temporary Full Access, polls `Get-MailboxPermission` until it's actually visible (up to ~3 minutes — Exchange Online permission changes don't propagate instantly), archives, then removes the grant again (with a few retries, since the removal can likewise hit a domain controller that hasn't caught up yet).
  > **Known limitation:** `Get-MailboxPermission` reflects Exchange's own state almost immediately, but Microsoft Graph's authorization cache for delegate mailbox access can lag up to **~60 minutes** behind that — this is a Microsoft-side limitation. If the actual Inbox read still 403s after the Full Access poll, the script keeps retrying it (60s apart) against a **`-MaxWaitMinutes`** deadline (default 65, covering Microsoft's documented worst case) — the Full Access grant stays in place for the whole wait, since revoking and re-granting between attempts would reset the propagation clock. Raise `-MaxWaitMinutes` if 65 isn't enough, or drop `-Delegated` to use the default app-only mode, which has no such delay.
- `-ClientId` + `-ClientSecret`/`-CertificateThumbprint`, or `-AppOnly` (from `graph.appid.json`), reuses your own existing App Registration instead of creating a temporary one — that app must already have `Mail.ReadWrite` application permission (admin consent granted).

**Parameters**

| Parameter | Required | Description |
|-----------|----------|--------------|
| `-Mailbox` | Yes | UPN or object ID of the mailbox whose Inbox to archive |
| `-After` | No | Only archive messages received on or after this date |
| `-Before` | No | Only archive messages received before this date |
| `-TenantId` | No | Entra ID tenant ID (GUID) **or** a verified domain of the tenant (e.g. `contoso.com`) — either works. Optional if already connected or resolvable from a GDAP customer tenant context; required for app-only auth if not resolvable |
| `-ClientId` | No | Existing App Registration client ID for app-only auth — skips the automatic temporary app. Use with `-TenantId` and `-ClientSecret` or `-CertificateThumbprint` |
| `-ClientSecret` | No | Client secret for the app registration in `-ClientId` |
| `-CertificateThumbprint` | No | Certificate thumbprint for the app registration in `-ClientId` |
| `-AppOnly` | No | Your own app with `ClientId` and `CertificateThumbprint` from `graph.appid.json` |
| `-Delegated` | No | Skip the automatic temporary app-only setup; connect delegated (`Mail.ReadWrite` + `Mail.ReadWrite.Shared`) instead. For other mailboxes, auto-grants + polls + revokes temporary Full Access via Exchange Online (needs Exchange Admin). Not under GDAP |
| `-MaxWaitMinutes` | No | `-Delegated` only. How long to keep retrying while waiting for Graph to honor the Full Access grant, before giving up and revoking it. Default `65` |
| `-Apply` | No | Actually move the messages. Without it, the script only reports how many messages would be archived |

**Examples**

```powershell
# Preview — auto app-only setup, reports the count, makes no changes
.\Move-InboxToArchive.ps1 -Mailbox "user@contoso.com"

# Archive everything in the Inbox
.\Move-InboxToArchive.ps1 -Mailbox "user@contoso.com" -Apply

# Only messages received before 2025
.\Move-InboxToArchive.ps1 -Mailbox "user@contoso.com" -Before (Get-Date "2025-01-01") -Apply

# Only messages received in 2024
.\Move-InboxToArchive.ps1 -Mailbox "user@contoso.com" -After (Get-Date "2024-01-01") -Before (Get-Date "2025-01-01") -Apply

# Delegated — auto-grants + polls + revokes temporary Full Access via Exchange Online
# instead of the Entra app-only setup (needs Exchange Admin, not Global Admin)
.\Move-InboxToArchive.ps1 -Mailbox "user@contoso.com" -Delegated -Apply

# Delegated, willing to wait out Microsoft's full ~90-minute worst case for Graph
# to honor the Full Access grant, instead of the 65-minute default
.\Move-InboxToArchive.ps1 -Mailbox "user@contoso.com" -Delegated -MaxWaitMinutes 90 -Apply

# Reuse an existing App Registration instead of creating a temporary one.
# -TenantId accepts the tenant's domain instead of its GUID.
.\Move-InboxToArchive.ps1 -Mailbox "user@contoso.com" -TenantId "contoso.com" `
    -ClientId "yyyyyyyy-yyyy-yyyy-yyyy-yyyyyyyyyyyy" -ClientSecret "your-client-secret" -Apply
```

**Notes**
- Mailbox reads/moves always go through Microsoft Graph, not Exchange Online cmdlets — requires `Microsoft.Graph.Authentication` (and `Microsoft.Graph.Applications` for the default automatic temporary-app mode, or `ExchangeOnlineManagement` for `-Delegated`'s temporary Full Access grant). Only sessions the script opened itself are disconnected at the end
- Prints timestamped progress while paginating Inbox messages, while moving batches (`[HH:mm:ss] N / total moved (...%)`), and while polling for Full Access propagation in `-Delegated` mode
- GDAP-aware: under a GDAP session (`$global:authMode -eq 'GDAP'`, set via `Connect-Tenant` / `load.ps1`), `-TenantId` is resolved automatically from the selected customer tenant (`$global:cid`) if omitted — through `Resolve-M365TenantId` in `Connect-M365.ps1`. `$env:M365_CUSTOMER_TENANTID` / `$env:M365_AUTH_MODE` are honored too

**Required modules:** `Microsoft.Graph.Authentication`, `Microsoft.Graph.Applications`, `ExchangeOnlineManagement` — installed by `scripts\Startup\Install-Modules.ps1`.

---

### Send-MailboxForward.ps1

Forwards all mail of a mailbox to another address — for example when an employee leaves and a colleague or a shared address has to receive their mail. Two parts, each of which can be skipped:

1. **Forwarding rule** (Exchange Online) — mailbox forwarding on `-Mailbox`, so every new message also goes to `-ForwardTo`, with a copy kept in the mailbox (`-NoKeepCopy` to drop it). An internal target is set as `ForwardingAddress`, which the outbound auto-forward policy does not block; an external one as `ForwardingSmtpAddress`, which needs auto-forwarding allowed in the outbound spam policy — the script warns when the default policy blocks it.
2. **Backfill** (Microsoft Graph) — forwards every message received in the last `-Days` days (or since `-After`), oldest first, so the target also gets what arrived before the rule existed. Sent Items, Drafts, Deleted Items, Junk Email and Outbox are skipped. The window ends at the start of the run, so running both parts together never forwards a message twice.

Preview by default: shows the current forwarding and how many messages would go, changes nothing. `-Apply` sets the rule and sends.

**Authentication (backfill)**

- **Temporary app (default)** — device code sign-in (Global Administrator or Privileged Role Administrator), a short-lived App Registration with the application permissions `Mail.Read` + `Mail.Send`, used app-only and removed again when the run ends, also when it fails.
- **Your own app** — `-ClientId` with `-ClientSecret` or `-CertificateThumbprint`, or `-AppOnly` (from `graph.appid.json`). That app needs `Mail.Read` + `Mail.Send` (application, admin-consented). Limit it to the mailbox with an Application Access Policy or RBAC for Applications if you keep it around.
- **`-Delegated`** — Graph as yourself (`Mail.Read.Shared` + `Mail.Send.Shared`); needs Full Access and Send As on the mailbox. Not under GDAP.

All Graph calls are plain REST — device code, client secret, or a signed client assertion for the certificate — so the Graph SDK is never loaded and cannot clash with the MSAL of `ExchangeOnlineManagement`. The forwarding rule connects delegated through `Connect-M365Exchange`.

**Parameters**

| Parameter | Required | Description |
|-----------|----------|-------------|
| `-Mailbox` | Yes | UPN or primary SMTP address of the mailbox whose mail is forwarded |
| `-ForwardTo` | Yes | Address that receives the mail, internal or external |
| `-Days` | No | Backfill window in days, counted back from the start of the run. Default `30` |
| `-After` | No | Backfill everything received from this date on, instead of `-Days` |
| `-NoKeepCopy` | No | Forwarding rule without a copy in the mailbox |
| `-Comment` | No | Text above each backfilled message. Default `Automatically forwarded from <Mailbox>` |
| `-SkipForwardingRule` | No | Only the backfill |
| `-SkipBackfill` | No | Only the forwarding rule; no Graph sign-in |
| `-Apply` | No | Set the rule and forward. Without it: preview only |
| `-DelaySeconds` | No | Pause between two forwards. Default `2.1`, just under Exchange's 30 messages per minute |
| `-LogPath` | No | CSV with one row per backfilled message. Default `C:\Temp\MailboxForward_<mailbox>_<timestamp>.csv` |
| `-TenantId` | No | Tenant ID or verified domain. Needed for the temporary app and `-ClientId` unless resolvable from a GDAP customer tenant |
| `-ClientId` | No | Your own App Registration (`Mail.Read` + `Mail.Send` application) |
| `-ClientSecret` | No | Client secret for `-ClientId` |
| `-CertificateThumbprint` | No | Certificate for `-ClientId`, from `Cert:\CurrentUser\My` or `Cert:\LocalMachine\My` |
| `-AppOnly` | No | `ClientId` and `CertificateThumbprint` from `graph.appid.json` |
| `-Delegated` | No | Graph as yourself; needs Full Access and Send As on the mailbox |

**Examples**

```powershell
# Preview: current forwarding and how many messages of the last 30 days would go
.\Send-MailboxForward.ps1 -Mailbox "jan@contoso.com" -ForwardTo "sales@fabrikam.com"

# Rule plus 30 days of history, with a temporary app registration
.\Send-MailboxForward.ps1 -Mailbox "jan@contoso.com" -ForwardTo "sales@fabrikam.com" -TenantId contoso.com -Apply

# Only history since 1 September, with your own app (certificate)
.\Send-MailboxForward.ps1 -Mailbox "jan@contoso.com" -ForwardTo "sales@fabrikam.com" `
    -After 2026-09-01 -SkipForwardingRule -TenantId contoso.com `
    -ClientId "00000000-0000-0000-0000-000000000000" -CertificateThumbprint "ABC123..." -Apply

# Only the forwarding rule, no copy in the mailbox
.\Send-MailboxForward.ps1 -Mailbox "jan@contoso.com" -ForwardTo "piet@contoso.com" -SkipBackfill -NoKeepCopy -Apply
```

**Notes**
- Each backfilled message is an ordinary forward: not subject to the auto-forward policy, and a copy lands in the mailbox's Sent Items.
- Exchange Online allows 30 messages per minute and 10,000 recipients per day per mailbox. `-DelaySeconds` keeps the run under the first (about 28 per minute); above 9,000 messages the script warns — split the run with `-After`.
- Run it again with the same window and the target gets everything again: use `-SkipForwardingRule -After <date>` to send only what is missing. The CSV log shows what went.
- Removing the forward later: `Set-Mailbox <mailbox> -ForwardingAddress $null -ForwardingSmtpAddress $null`.
- GDAP-aware: `-TenantId` is resolved from the selected customer tenant, and Exchange connects to that customer.

**Required modules:** `ExchangeOnlineManagement` (forwarding rule only) — installed by `scripts\Startup\Install-Modules.ps1`. The backfill needs no module.

---

### Move-SharedCalendar.ps1

**All in one:** from "where is the Balie calendar?" to "it has its own resource mailbox" in one run, with one sign-in. It chains [`Get-CalendarMappings.ps1`](Get-CalendarMappings.ps1) ([docs](#get-calendarmappingsps1)) and [`Convert-SharedCalendarToResource.ps1`](Convert-SharedCalendarToResource.ps1) ([docs](#convert-sharedcalendartoresourceps1)) — both have to sit in the same folder.

| Step | |
|------|--|
| 1. Find | `Get-CalendarMappings.ps1 -Search <keyword>`: where the calendar lives, who has it in Outlook, who has rights on it |
| 2. Pick | The matching calendar that can be moved. Several matches: pick one from a numbered list, or narrow it down with `-Owner`. A non-interactive run never guesses — it lists the candidates and stops |
| 3. Move | `Convert-SharedCalendarToResource.ps1`: preview, then three questions — go ahead? send invitations? remove the original? `-Apply` skips the preview round |
| 4. Tell | Who had the old calendar in Outlook and who only had rights: the people who have to switch |

**One sign-in.** A temporary App Registration with everything both scripts need (`Calendars.ReadWrite`, `User.Read.All`, `Group.Read.All`, `MailboxSettings.ReadWrite`) is created once, handed to both, and removed at the end — also when something fails. Exchange Online is connected once too — delegated through `Connect-M365Exchange` (device code and GDAP customer per `load.config.ps1`), and both scripts reuse that session. An existing app-only Graph session or `-ClientId` / `-ClientSecret` is used instead when given.

App-only Graph is the default because it cannot be otherwise: finding the calendar reads every mailbox's calendar list and the move writes into a new resource mailbox, which no delegated token reaches. The temporary app's sign-in is always a device code over plain REST, because Exchange is already connected by then and the Graph SDK's MSAL clashes with Exchange's — for the same reason your own app works here with `-ClientSecret` only, not with a certificate or `-AppOnly`.

A mailbox whose **main** calendar matches (a `balie@` account that is itself the shared calendar) cannot be moved out; the script says so and names the in-place alternative, `Set-Mailbox -Type Room`.

A run that changes something is logged to `SharedCalendarMove_<timestamp>.log`, next to the mapping report and the backup.

**Parameters**

| Parameter | Required | Description |
|-----------|----------|-------------|
| `-Search` | Yes | Keyword: owner name/address or calendar name. Alias `-Keyword` |
| `-Owner` | No | Narrows several matches down to one owner (part of the name or address) |
| `-ResourceType` | No | `Room` (default) or `Equipment` |
| `-ResourceName` / `-ResourceAddress` | No | Name and address of the new mailbox (default: the calendar's name, at the owner's domain) |
| `-SourceOwnerRights` | No | Rights for the original owner: `Owner` (default) … `None` — use `None` for an archived mailbox |
| `-SendSharingInvitation` | No | Invite users to the new calendar (asked when not given) |
| `-Apply` | No | Go ahead without the preview round |
| `-RemoveSourceCalendar` | No | Remove the original after a clean verification (asked when not given) |
| `-Force` | No | Skip the typed confirmation — required to remove unattended |
| `-OutputPath` | No | Folder for report, backup and log (default `C:\Temp`) |
| `-TenantId` / `-ClientId` / `-ClientSecret` | No | Tenant, or your own App Registration instead of a temporary one |

**Examples**

```powershell
# Find, preview, answer the questions
.\Move-SharedCalendar.ps1 -Search balie

# "Balie planning" in an archived mailbox: Equipment mailbox, users invited, original kept for now
.\Move-SharedCalendar.ps1 -Search "balie planning" -ResourceType Equipment -SourceOwnerRights None `
    -SendSharingInvitation -Apply

# Once everyone has switched: the same command removes the original
.\Move-SharedCalendar.ps1 -Search "balie planning" -ResourceType Equipment -SourceOwnerRights None `
    -Apply -RemoveSourceCalendar
```

The second run skips every item that is already copied, copies what was added in the meantime, and only then removes the original.

---

### Convert-SharedCalendarToResource.ps1

Moves a shared calendar out of a user's mailbox into a **resource mailbox of its own** (Room or Equipment), with every item and every permission, and then — on request — removes the original. Built for the typical "Balie" calendar: an extra calendar in one person's mailbox that the whole front desk uses, and that leaves with that person.

**Preview by default.** Without `-Apply` the script only reads and reports: how many items, series and exceptions, which permissions it would carry over, and which mailbox it would create. The original is only removed with `-RemoveSourceCalendar`, only after every item has a verified copy, and only after you type the calendar's name (skip with `-Force`).

**What happens on `-Apply`**

| Step | |
|------|--|
| Backup | Every item (bodies included), every series occurrence and every permission to `calendar-backup.json`, before anything is created |
| Mailbox | Room (default) or Equipment mailbox with the source mailbox's language and time zone. Calendar processing for a shared calendar: auto-accept, overlapping items allowed, nothing in an item rewritten, booking window 1080 days (the service maximum) |
| Rights | Every permission with its **exact** Exchange access rights (custom rights too), `Default` and `Anonymous` as they were, the original owner as `-SourceOwnerRights` (default `Owner`). `-SendSharingInvitation` sends the usual "shared a calendar with you" mail |
| Categories | The categories in use are created in the new mailbox with their colour |
| Items | Every item copied — see below |
| Verify | Every source item must have a complete copy |
| Remove | Only with `-RemoveSourceCalendar` and a clean verification |

**How items are copied**

- **Series stay series.** Moved or edited occurrences are applied to the copy and cancelled occurrences are cancelled in it, by matching both series occurrence by occurrence. For a series without an end date that is done up to `-SeriesHorizonDays` (1095) ahead. If the two series do not line up, the script leaves that series alone and says so rather than cancelling the wrong occurrences
- **Times keep their time zone.** Graph returns UTC; each item is written back in the zone it was created in, so a weekly 9:00 item is still 9:00 after the daylight saving switch
- **Nobody is invited.** Copying a meeting with its attendees would send every attendee a new invitation from the resource mailbox. Organizer and attendees are listed at the bottom of the body instead; the resource mailbox is the organizer of every copy
- **Attachments** up to 3 MB are copied, inline images included. Larger files and attached Outlook items are saved to the backup folder and listed at the end
- **Rerunnable.** Every copy carries its source item's id in a hidden property. A run that stops halfway is continued by running the same command: complete copies are skipped, a half-finished series is removed and copied again

**Not carried over, and reported:** delegate flags (a resource mailbox has no delegates), people outside the tenant (re-share by hand), permissions of deleted accounts, attachments on individual series exceptions. A published calendar (`Anonymous`) gets a new link.

> **The main calendar cannot be converted this way.** If the whole mailbox *is* the shared calendar (a `balie@` user account), convert it in place instead — that keeps everything: `Set-Mailbox balie@contoso.com -Type Room`. The script refuses the main calendar and points at that.

**Parameters**

| Parameter | Required | Description |
|-----------|----------|-------------|
| `-Mailbox` | Yes | User mailbox that holds the calendar |
| `-Calendar` | Yes | Calendar name as shown in Outlook (e.g. `Balie`). Must be owned by that user and not their main calendar |
| `-ResourceName` | No | Display name of the new mailbox (default: the calendar's name) |
| `-ResourceAddress` | No | SMTP address (default: the name as alias at the user's domain). An existing room/equipment mailbox at this address is reused |
| `-ResourceType` | No | `Room` (default) or `Equipment` |
| `-SourceOwnerRights` | No | Rights for the original owner: `Owner` (default), `PublishingEditor`, `Editor`, `Reviewer`, `None` |
| `-SendSharingInvitation` | No | Send users a sharing invitation (only possible for Reviewer, Editor, LimitedDetails, AvailabilityOnly) |
| `-Apply` | No | Actually create, grant and copy. Without it: preview |
| `-RemoveSourceCalendar` | No | Remove the original after a clean verification. Needs `-Apply` |
| `-Force` | No | Skip the typed confirmation before removal. A non-interactive session (scheduler, RMM) cannot type it, so there the original is only removed with `-Force` |
| `-PassThru` | No | Return a result object (`ResourceAddress`, `Items`, `Verified`, `SourceRemoved`, `BackupPath`) for a calling script |
| `-SeriesHorizonDays` | No | How far ahead exceptions of open-ended series are compared (default 1095) |
| `-BackupPath` | No | Backup folder (default `C:\Temp\CalendarConvert_<calendar>_<timestamp>`) |
| `-TenantId` | No | Tenant ID or domain (default: the GDAP customer, else the Exchange session's tenant) |
| `-ClientId` / `-ClientSecret` / `-CertificateThumbprint` | No | Your own App Registration for app-only Graph access |
| `-AppOnly` | No | Your own app with `ClientId` and `CertificateThumbprint` from `graph.appid.json` |

**Examples**

```powershell
# 1. Preview
.\Convert-SharedCalendarToResource.ps1 -Mailbox jan@contoso.com -Calendar Balie

# 2. Create the room mailbox, copy everything, invite the users - the original stays
.\Convert-SharedCalendarToResource.ps1 -Mailbox jan@contoso.com -Calendar Balie -Apply -SendSharingInvitation

# 3. Once users have switched: find who still has the old calendar, then remove it
.\Get-CalendarMappings.ps1 -Search Balie
.\Convert-SharedCalendarToResource.ps1 -Mailbox jan@contoso.com -Calendar Balie -Apply -RemoveSourceCalendar
```

Step 3 reruns the copy first: everything already copied is skipped, anything added to the original in the meantime is copied, and only then is the original removed.

**Access**

| | |
|--|--|
| Exchange Online | Exchange Administrator (`New-Mailbox`, folder permissions). Delegated through `Connect-M365Exchange` (device code and GDAP customer per `load.config.ps1`); an existing session is reused |
| Graph | Application permission `Calendars.ReadWrite`, plus `MailboxSettings.ReadWrite` for category colours (optional). Same three routes as [`Remove-PhishingMessage.ps1`](Remove-PhishingMessage.ps1) ([docs](#remove-phishingmessageps1)): existing app-only session, own App Registration (`-ClientId`, or `-AppOnly`), or a temporary one that is removed when the run ends. Plain REST, so no Exchange/Graph MSAL clash — and therefore always a device code for the temporary app's sign-in |
| Why app-only | Cannot be otherwise: the script reads one user's calendar and writes into a mailbox it has just created, which no delegated token reaches without explicit rights on both — and Graph has no delegated way at all to read another mailbox's category colours. No `-Delegated` |

**Notes**

- The copy is a snapshot. Run it when the calendar is quiet and tell users to switch right after; step 3 above picks up what was added in between
- Users who had the original calendar in their list keep an entry that stops working once it is removed — find them first with `Get-CalendarMappings.ps1 -Search`
- Differs from `Migrate-Calendar.ps1` (group calendar → room): that script copies items without body, series or time zone. This one is meant to be a faithful move

---

## Audit scripts

Connect to Exchange Online automatically (delegated by default, see [Sign-in](#sign-in)); an existing session for the same tenant is reused and left open.

---

### Test-CalendarPermissions.ps1

Retrieves calendar folder permissions for one or all mailboxes. Uses `FolderType` to locate the calendar folder independently of the mailbox locale (NL/FR/EN). Exports results to CSV.

**Parameters**

| Parameter | Required | Description |
|-----------|----------|-------------|
| `-Mailbox` | No | UPN of a single mailbox. If omitted, all user and shared mailboxes are checked |
| `-OutputPath` | No | CSV report path (default: `C:\Temp\` / `~/Downloads\`) |
| `-TenantId` | No | Tenant ID or domain. Default: the GDAP customer (`authMode = 'GDAP'` in `load.config.ps1`), otherwise your own tenant |
| `-ClientId` / `-CertificateThumbprint` | No | App-only sign-in with your own app (needs `Exchange.ManageAsApp` and an Exchange role). Without them: delegated, as yourself |
| `-AppOnly` | No | App-only with the tenant's `ClientId` and `CertificateThumbprint` from `graph.appid.json` |

**Examples**

```powershell
# Audit all mailboxes
.\Test-CalendarPermissions.ps1

# Single mailbox
.\Test-CalendarPermissions.ps1 -Mailbox "user@contoso.com"

# Custom output path
.\Test-CalendarPermissions.ps1 -OutputPath "C:\Reports\calendar.csv"
```

---

### Get-CalendarMappings.ps1

Shows **where each calendar is mapped**: the calendars that actually sit in a user's calendar list in Outlook, next to the rights behind them. `Test-CalendarPermissions.ps1` answers "who *may* open this calendar"; this script answers "where *is* it" and flags where the two disagree. Read-only.

Looking for one calendar? `-Search balie` finds it by keyword — see *Search by keyword* below.

For every mailbox it reads over Microsoft Graph:

- the **calendar list** (`/users/{id}/calendars`). Every calendar in it owned by somebody else is a mapping: a colleague, a shared mailbox, a room, a Microsoft 365 group, or someone outside the organisation
- the **permissions on its own main calendar** (`/users/{id}/calendar/calendarPermissions`)

and folds both into one row per calendar owner + user:

| Status | Meaning |
|--------|---------|
| `Source` | `-Search` only: the matching calendar lives in this mailbox (its main or a secondary calendar) |
| `Mapped` | In the user's calendar list, and the user has an explicit right |
| `MappedWithoutRight` | In the list, but no explicit right on the owner's main calendar. Access then comes from the organisation-wide default, a group, a secondary calendar of the owner — or the right was removed and the entry is left over (the user gets an error when opening it) |
| `MappedGroupCalendar` | A Microsoft 365 group calendar — access follows group membership |
| `MappedOwnerMissing` | The owner no longer exists in the tenant — a stale entry in the user's list |
| `MappedExternal` | The owner is outside the tenant |
| `NotMapped` | Explicit right, but the calendar is not in the user's list — a clean-up candidate |
| `NotChecked` | Explicit right, but the user's calendar list could not be read |
| `GrantedToGroup` | A right granted to a group; members are not expanded |
| `GrantedToMissing` | A right for an address or account that no longer exists — clean-up candidate |
| `SharedExternally` | A right for an address outside the tenant |
| `OrgWideDefault` | *My Organization* gets more than free/busy — every internal user can open the calendar |

> **Why Graph and not Exchange Online PowerShell:** the Exchange cmdlets see folders and the permissions on them, not the entries a user added to their own calendar list. Those are only readable over Graph.

**Not visible in this report**

- **Full Access with AutoMapping** adds a whole mailbox to Outlook, calendar included. That is a mailbox permission, not a calendar entry — see [`Test-MailboxPermissions.ps1`](Test-MailboxPermissions.ps1) ([docs](#test-mailboxpermissionsps1))
- A calendar opened in classic Outlook with *shared calendar improvements* turned off may live only in that Outlook profile and not in the list Graph returns
- Without `-Search`, rights are compared against the owner's **main** calendar. A secondary calendar the owner shared shows up as `MappedWithoutRight`; `-Search` reads a matching secondary calendar's own rights

**Search by keyword**

`-Search balie` (alias `-Keyword`) answers "where is the Balie calendar?". The keyword is matched case-insensitive, anywhere in the text, against:

- the owner's **name and every address** — the shared mailbox `balie@`, a room, a group called *Balie-team*
- the calendar's **own name** — a secondary calendar *Balie* in somebody's mailbox

Wildcards (`*`, `?`) are used as given. For each match the report shows where the calendar lives (`Source`), every mailbox that has it in its calendar list, and everyone with an explicit right on it — for a secondary calendar its own rights, which a normal run does not read. The `Calendar` column says which calendar of the owner a row is about.

```
Owner      Calendar       User Status              Rights MappedAs
-----      --------       ---- ------              ------ --------
Anna       Balie Planning      Source                     Balie Planning
Anna       Balie Planning Lisa Mapped              read   Balie Planning
Anna       Balie Planning Jan  NotMapped           write
Balie      Main                Source                     Agenda
Balie      Main           Kees Mapped              read   Balie
Balie      Main           Piet Mapped              write  Balie
Balie      Main           Lisa NotMapped           read
Balie-team                Kees MappedGroupCalendar        Balie-team
```

Every calendar list is still read — a mapping can sit in any mailbox — so a search takes about as long as a full scan for the lists, but only reads the permissions of the matching calendars.

> A calendar list entry carries no link back to the calendar it came from. A shared secondary calendar is therefore recognised by its name matching the keyword. If a user has it under another name, it shows up as `NotMapped` with a note naming the entry that is probably it (*"Has a calendar of this owner as 'Planning Anna' - probably this one"*).

**Scope**

Without `-Mailbox` every mailbox in the tenant is scanned — the only way to find mappings that rest on the organisation-wide default or on a group. With `-Mailbox` the report is limited to rows where one of those mailboxes is the **owner or the user**: their own calendar lists are read, plus the lists of everyone with an explicit right on their calendar. For a complete "where is X's calendar mapped", use `-Search` instead. `-Mailbox` and `-Search` cannot be combined.

**Parameters**

| Parameter | Required | Description |
|-----------|----------|-------------|
| `-Search` | No | Keyword to find one calendar by (owner name/address or calendar name). Alias `-Keyword`. Cannot be combined with `-Mailbox` |
| `-Mailbox` | No | One or more mailbox addresses. Limits the report to rows where they are owner or user. If omitted, every mailbox is scanned |
| `-OutputPath` | No | CSV report path (default: `C:\Temp\` / `~/Downloads\`) |
| `-TenantId` | No | Tenant ID or domain. Optional for the temporary-app route — the sign-in then decides, and the tenant is printed |
| `-ClientId` | No | Your own App Registration for app-only Graph access |
| `-ClientSecret` | No | Client secret for `-ClientId` (plain REST, no Graph SDK) |
| `-CertificateThumbprint` | No | Certificate thumbprint for `-ClientId` (via `Connect-M365Graph`, which reuses a matching session and only disconnects what it opened) |
| `-AppOnly` | No | Your own app with `ClientId` and `CertificateThumbprint` from `graph.appid.json` |

**Examples**

```powershell
# Where is the Balie calendar, and who has it mapped?
.\Get-CalendarMappings.ps1 -Search balie

# Where is every calendar in the tenant mapped?
.\Get-CalendarMappings.ps1 -TenantId contoso.com

# Where is Jan's calendar mapped, and which calendars has Jan mapped?
.\Get-CalendarMappings.ps1 -Mailbox jan@contoso.com

# Own App Registration
.\Get-CalendarMappings.ps1 -TenantId contoso.com -ClientId <appId> -ClientSecret <secret>
```

**Graph access**

Needs application permissions `Calendars.Read` and `User.Read.All`, plus `Group.Read.All` to tell a group calendar from a removed mailbox (without it, group calendars show up as `MappedOwnerMissing` with a note saying so). Obtained the same three ways as [`Remove-PhishingMessage.ps1`](Remove-PhishingMessage.ps1) ([docs](#remove-phishingmessageps1)):

| # | Route | What it needs |
|---|-------|---------------|
| 1 | An app-only Graph session you already established | Nothing — used as-is |
| 2 | `-ClientId` + `-ClientSecret` or `-CertificateThumbprint`, or `-AppOnly` | Your own app with the permissions above, admin consent granted. A broader permission (`Calendars.ReadWrite`, `Directory.Read.All`) is accepted too |
| 3 | **Automatic** — device code sign-in, a short-lived App Registration that self-grants the three read permissions, removed again when the run ends (also on failure) | Global Administrator or Privileged Role Administrator for that sign-in. No extra modules |

No Exchange Online connection is made, so the Exchange/Graph MSAL clash described under `Remove-PhishingMessage.ps1` does not apply. GDAP-aware like the other Graph scripts: under a GDAP session `-TenantId` is resolved from the selected customer tenant.

**Why app-only, and no `-Delegated`:** the report reads every mailbox's calendar list. A delegated token (`Calendars.Read.Shared`) only sees the calendars that were shared with *you*, not what other users put in their own list, so a delegated run would report nothing useful. Route 3's sign-in is always a device code over plain REST, because `Move-SharedCalendar.ps1` calls this script after it has connected to Exchange.

**Notes**

- Requests go through Graph `$batch`, 20 mailboxes per call. Throttled items are retried after the `Retry-After` the service asks for
- Users with an address but no Exchange Online mailbox (404) are skipped and counted. A mailbox that cannot be read is listed separately, never reported as "nothing mapped". A 403 there usually means an Application Access Policy or RBAC for Applications limits the app
- Shared mailboxes and rooms are disabled accounts in Entra ID, so they are included — no `accountEnabled` filter

---

### Test-MailboxPermissions.ps1

Audits all three delegation types for one or all mailboxes:

- **Full Access** — users who can open the mailbox
- **Send As** — users who can send as the mailbox identity
- **Send on Behalf** — users listed in `GrantSendOnBehalfTo`

Inherited and SELF entries are filtered out automatically.

**Parameters**

| Parameter | Required | Description |
|-----------|----------|-------------|
| `-Mailbox` | No | UPN of a single mailbox. If omitted, all user and shared mailboxes are checked |
| `-OutputPath` | No | CSV report path (default: `C:\Temp\` / `~/Downloads\`) |
| `-TenantId` | No | Tenant ID or domain. Default: the GDAP customer (`authMode = 'GDAP'` in `load.config.ps1`), otherwise your own tenant |
| `-ClientId` / `-CertificateThumbprint` | No | App-only sign-in with your own app (needs `Exchange.ManageAsApp` and an Exchange role). Without them: delegated, as yourself |
| `-AppOnly` | No | App-only with the tenant's `ClientId` and `CertificateThumbprint` from `graph.appid.json` |

**Examples**

```powershell
# Audit all mailboxes
.\Test-MailboxPermissions.ps1

# Shared mailbox only
.\Test-MailboxPermissions.ps1 -Mailbox "shared@contoso.com"
```

---

### Test-DistributionGroupPermissions.ps1

Audits distribution groups and mail-enabled security groups:

- **Settings** — member count, join/leave restrictions, external sender policy
- **ManagedBy** — group owners/managers
- **Send As** — who can send as the group
- **Send on Behalf** — `GrantSendOnBehalfTo` delegates
- **Members** (optional, use `-IncludeMembers`)

**Parameters**

| Parameter | Required | Description |
|-----------|----------|-------------|
| `-Group` | No | Name, alias, or email of a single group. If omitted, all DGs are audited |
| `-IncludeMembers` | No | Also list individual group members in the report |
| `-OutputPath` | No | CSV report path (default: `C:\Temp\` / `~/Downloads\`) |
| `-TenantId` | No | Tenant ID or domain. Default: the GDAP customer (`authMode = 'GDAP'` in `load.config.ps1`), otherwise your own tenant |
| `-ClientId` / `-CertificateThumbprint` | No | App-only sign-in with your own app (needs `Exchange.ManageAsApp` and an Exchange role). Without them: delegated, as yourself |
| `-AppOnly` | No | App-only with the tenant's `ClientId` and `CertificateThumbprint` from `graph.appid.json` |

**Examples**

```powershell
# Audit all distribution groups
.\Test-DistributionGroupPermissions.ps1

# Single group with member list
.\Test-DistributionGroupPermissions.ps1 -Group "helpdesk@contoso.com" -IncludeMembers
```

**Required module**
```powershell
Install-Module ExchangeOnlineManagement -Scope CurrentUser
```

---

### Test-DkimConfig.ps1

Validates the DKIM signing configuration for one or all accepted domains:

- Checks whether DKIM signing is enabled
- Resolves `selector1/2._domainkey.<domain>` CNAME records and compares against Exchange config
- Resolves Microsoft's TXT public key records and verifies the key matches
- Lists required actions for any issues found

> DNS lookups use `Resolve-DnsName` (Windows only). On macOS/Linux the Exchange config is shown without DNS validation.

**Parameters**

| Parameter | Required | Description |
|-----------|----------|-------------|
| `-Domain` | No | Domain to validate. If omitted, all domains with a signing config are checked |
| `-ShowAll` | No | Show full signing config object instead of the summarised view |
| `-TenantId` | No | Tenant ID or domain. Default: the GDAP customer (`authMode = 'GDAP'` in `load.config.ps1`), otherwise your own tenant |
| `-ClientId` / `-CertificateThumbprint` | No | App-only sign-in with your own app (needs `Exchange.ManageAsApp` and an Exchange role). Without them: delegated, as yourself |
| `-AppOnly` | No | App-only with the tenant's `ClientId` and `CertificateThumbprint` from `graph.appid.json` |

**Examples**

```powershell
# Check all domains
.\Test-DkimConfig.ps1

# Single domain
.\Test-DkimConfig.ps1 -Domain "contoso.com"
```

---

### Get-ExternalForwards.ps1

Audits all mailboxes for forwarding rules that point to external (non-tenant) domains. External forwarding is a common security/compliance risk and should be reviewed regularly. Exports to CSV.

**Parameters**

| Parameter | Required | Description |
|-----------|----------|-------------|
| `-Mailbox` | No | UPN of a single mailbox. If omitted, all mailboxes are checked |
| `-OutputPath` | No | CSV report path (default: `C:\Temp\` / `~/Downloads\`) |
| `-TenantId` | No | Tenant ID or domain. Default: the GDAP customer (`authMode = 'GDAP'` in `load.config.ps1`), otherwise your own tenant |
| `-ClientId` / `-CertificateThumbprint` | No | App-only sign-in with your own app (needs `Exchange.ManageAsApp` and an Exchange role). Without them: delegated, as yourself |
| `-AppOnly` | No | App-only with the tenant's `ClientId` and `CertificateThumbprint` from `graph.appid.json` |

**Examples**

```powershell
# Check all mailboxes
.\Get-ExternalForwards.ps1

# Single mailbox
.\Get-ExternalForwards.ps1 -Mailbox "user@contoso.com"
```

---

### Get-MailboxSizes.ps1

Reports mailbox sizes (MB/GB), item counts, and quota status. Sorted by size descending. Exports to CSV.

**Parameters**

| Parameter | Required | Description |
|-----------|----------|-------------|
| `-Mailbox` | No | UPN of a single mailbox. If omitted, all user and shared mailboxes are reported |
| `-OutputPath` | No | CSV report path (default: `C:\Temp\` / `~/Downloads\`) |
| `-TenantId` | No | Tenant ID or domain. Default: the GDAP customer (`authMode = 'GDAP'` in `load.config.ps1`), otherwise your own tenant |
| `-ClientId` / `-CertificateThumbprint` | No | App-only sign-in with your own app (needs `Exchange.ManageAsApp` and an Exchange role). Without them: delegated, as yourself |
| `-AppOnly` | No | App-only with the tenant's `ClientId` and `CertificateThumbprint` from `graph.appid.json` |

**Examples**

```powershell
# Report all mailboxes
.\Get-MailboxSizes.ps1

# Single mailbox
.\Get-MailboxSizes.ps1 -Mailbox "user@contoso.com"
```

---

### Get-DistributionGroupMembers.ps1

Exports every distribution list with its members to one Excel workbook, meant to be sent to the customer as-is.

The workbook has two sheets, both filterable tables with a frozen header row:

| Sheet | One row per | Columns |
|-------|-------------|---------|
| `Overzicht` | list | Lijst, E-mailadres, Type, Aantal leden, Eigenaar(s), Alias, Verborgen in adresboek, Alleen interne afzenders, Aangemaakt op |
| `Leden` | member | Lijst, E-mailadres lijst, Type lijst, Lid, E-mailadres lid, Extern adres, Type lid |

With `-Recurse` the sheets gain `Aantal personen` and `Via groep`; with `-Member` they gain `Treffers` and `Treffer op`.

`Extern adres` is filled for mail contacts and mail users. Their primary SMTP address is an internal placeholder — the address that actually receives the mail is the external one, and for a report about external members that is the column that matters.

The sheet headers and the recipient types are Dutch — `MailUniversalSecurityGroup` means nothing to the person reading the report, `Beveiligingsgroep (mail-enabled)` does. The script itself stays English like the rest of the repo.

**Nested lists — read this before trusting the output**

Exchange only ever returns **direct** members. A list containing another list reports that list as *one member* and never the people inside it. So by default:

- someone who receives mail only through a nested group does not appear in the report;
- `-Member` reports **no hits** on a list that does in fact deliver to that person.

That second one is the dangerous half: it is a wrong answer that looks like a confident one. `-Recurse` expands nested groups so the report lists the people who actually receive the mail:

```powershell
# "Does anything still reach that domain?" - the form to use for that question
.\Get-DistributionGroupMembers.ps1 -Member "@be.verizon.com" -Recurse
```

| | Without `-Recurse` | With `-Recurse` |
|---|---|---|
| Nested list | one member row, nobody behind it | one member row **plus** the people inside it |
| `Via groep` column | — | names the group a person came in through, empty for a direct member |
| `Aantal leden` | direct members (what Exchange and the EAC show) | unchanged |
| `Aantal personen` | — | the real recipients the list reaches |

It costs one extra query per nested group. A group already expanded is not expanded again, which is also what keeps a membership cycle (A contains B, B contains A) from recursing forever; nesting deeper than 20 levels is reported and left alone. Someone reachable by several routes gets one row with the routes joined, not a row per route.

The nested group itself stays in the report as its own row, so the structure remains visible.

**Filtering on an address or a domain**

`-Member` takes one address, one domain, or a domain and everything under it:

```powershell
-Member "jan@contoso.com"     # which lists is Jan on?
-Member "@be.verizon.com"     # members on exactly that domain
-Member "*.verizon.com"       # verizon.com AND every subdomain of it
```

| Written as | Matches | Does not match |
|---|---|---|
| `@be.verizon.com`, `be.verizon.com`, `*@be.verizon.com` | `jan@be.verizon.com` | `jan@verizon.com`, `jan@us.verizon.com`, `jan@notbe.verizon.com` |
| `*.verizon.com`, `.verizon.com`, `*@*.verizon.com` | `jan@verizon.com`, `jan@be.verizon.com`, `jan@us.verizon.com` | `jan@notverizon.com`, `jan@verizon.com.evil.test` |

Without the leading `*.` the match is on that **one** domain — `@be.verizon.com` deliberately does not reach a sibling like `@us.verizon.com`. With it, the apex and every subdomain are in scope. The run prints which of the two it is doing (`...for members on verizon.com and its subdomains`), so the scope is never left to guesswork.

The match is on the full domain label either way, which is what keeps `@notverizon.com` and the suffix trick `@verizon.com.evil.test` out of a `*.verizon.com` run. A wildcard anywhere other than the front is not supported and is treated as a literal character rather than quietly widening the filter.

The two are not equally cheap. **An address** is resolved to its DN and matched by Exchange itself (`Get-Recipient -Filter "Members -eq '<DN>'"`), so it does not walk every group in the tenant. **A domain** cannot be: there is no server-side filter for *"has a member whose address ends in @x"*, so every list is read and then filtered. On a large tenant that is one `Get-DistributionGroupMember` call per list — slower, and worth knowing before you run it against thousands of groups.

Matching covers the primary address, **every alias**, and — for mail contacts and mail users — `ExternalEmailAddress`. That last one is the point: a Verizon contact in a distribution list is typically a mail contact whose primary SMTP is something like `marc.dubois@contoso.onmicrosoft.com`, with `@be.verizon.com` only in its external address. Matching on the primary address alone would find nothing.

With a filter active both sheets gain a column:

| Column | Sheet | Meaning |
|--------|-------|---------|
| `Treffers` | `Overzicht` | how many members of this list matched |
| `Treffer op` | `Leden` | the address this member matched on, empty when it did not |

`Treffer op` holds the **address**, not a Ja/Nee — someone can match on an alias that appears nowhere else in the report, and `Ja` next to `sara@contoso.com` only raises the question why. `sara.willems@be.verizon.com` answers it.

Matched lists are exported **in full**, so the customer sees who else is on them; sort or filter on `Treffer op` to get just the hits.

Direct membership only — someone inside a nested group is not a match. The nested group itself does show up as a member row, with `Distributielijst` as its member type.

**Parameters**

| Parameter | Required | Description |
|-----------|----------|-------------|
| `-Group` | No | One list (name, alias or e-mail). If omitted, every list is reported |
| `-Member` | No | Only the lists holding this address (`jan@contoso.com`), this domain (`@be.verizon.com`), or this domain and its subdomains (`*.verizon.com`) |
| `-Recurse` | No | Expand nested groups, so the people behind a nested list are reported too |
| `-IncludeDynamic` | No | Also report dynamic distribution groups (evaluated live, one query per group) |
| `-IncludeM365Groups` | No | Also report Microsoft 365 groups, Teams-backed ones included |
| `-OutputPath` | No | Path of the `.xlsx` (default: `C:\Temp\Distributielijsten_<timestamp>.xlsx`) |
| `-Csv` | No | Write two CSV files instead of Excel |
| `-TenantId` | No | Tenant ID or domain. Default: the GDAP customer (`authMode = 'GDAP'` in `load.config.ps1`), otherwise your own tenant |
| `-ClientId` / `-CertificateThumbprint` | No | App-only sign-in with your own app (needs `Exchange.ManageAsApp` and an Exchange role). Without them: delegated, as yourself |
| `-AppOnly` | No | App-only with the tenant's `ClientId` and `CertificateThumbprint` from `graph.appid.json` |

**Examples**

```powershell
# Every distribution list with all of its members
.\Get-DistributionGroupMembers.ps1

# Which lists is Jan on? (and who else is on them)
.\Get-DistributionGroupMembers.ps1 -Member "jan@contoso.com"

# Which lists still hold addresses on a partner domain?
.\Get-DistributionGroupMembers.ps1 -Member "@be.verizon.com"

# The same, but also finding people who sit inside a nested list
.\Get-DistributionGroupMembers.ps1 -Member "@be.verizon.com" -Recurse

# Everything Verizon: the apex and every subdomain, nested lists expanded
.\Get-DistributionGroupMembers.ps1 -Member "*.verizon.com" -Recurse

# One list, to a fixed path
.\Get-DistributionGroupMembers.ps1 -Group "helpdesk@contoso.com" -OutputPath "C:\Reports\helpdesk.xlsx"

# Everything that can receive mail as a group
.\Get-DistributionGroupMembers.ps1 -IncludeDynamic -IncludeM365Groups
```

**Notes**
- Needs [ImportExcel](https://github.com/dfinke/ImportExcel) for the `.xlsx`. If it is missing the script says so, points at `scripts\Startup\Install-Modules.ps1` and writes two CSV files (`*-overzicht.csv`, `*-leden.csv`) instead — a missing module never costs you the report. The script no longer installs modules itself
- Stays on Exchange Online: Graph's `transitiveMembers` covers distribution lists and mail-enabled security groups, but not dynamic distribution groups, `ManagedBy` owners or mail contacts as this report shows them
- A list with no members gets a `(geen leden)` row in the `Leden` sheet rather than quietly missing from it — an empty list is exactly what a customer wants to spot
- Membership is read per group, so a person who is on no list at all appears nowhere — the report covers group membership, not the user directory
- A domain filter that matches nothing reports *"No distribution list has a member on @x"* and writes no file — an empty workbook reads as a failed report rather than as the answer it is
- CSV output uses `-UseCulture`, so a Dutch Excel opens it as columns instead of one wall of comma-separated text
- An existing workbook at `-OutputPath` is replaced, not appended to — `Export-Excel` would otherwise stack a second run on top of the first

---

### Get-MessageTraceReport.ps1

Answers "who received this, when exactly, and where did it go next?". Runs a message trace and reports per message the exact timestamp in **both local time and UTC** (Exchange stores message trace timestamps in UTC), sender, recipient, subject, status, size, originating/delivering IP, `MessageId` and `MessageTraceId`.

**Forward detection** — the `ForwardedTo` column is filled from three independent signals, and `ForwardDetection` names which one fired:

| Method | Detects |
|--------|---------|
| `SameMessageId` | Other recipients that received the same `MessageId` — SMTP forwarding, redirect rules, distribution group expansion |
| `RedirectHop` | Redirect / transport-rule hops pulled from `Get-MessageTraceDetailV2` (requires `-IncludeDetails`) |
| `ClientForward(subject match)` | A later message sent **by** the recipient carrying the same normalized subject — an Outlook "Forward", which gets a brand new `MessageId`. Heuristic; replies back to the original sender are excluded |

> **Why the forward target is traced separately:** a mailbox forward or a redirect rule keeps the **original sender** on the forwarded copy. The trace row for the delivery to the forward target therefore mentions the traced mailbox *neither as sender nor as recipient* — filtering on the mailbox alone would never return it. The script resolves the configured forward targets **before** tracing and adds them as extra recipient filters, so the actual hand-off shows up with its own exact timestamp. `-ResolveSiblings` goes further and re-traces every matched `MessageId` without any filter, which also catches forward targets that are no longer configured (a rule deleted after it did its work still leaves its deliveries in the trace).

On top of that, the script reports the **configured** forwarding of every internal mailbox that appears in the trace — `ForwardingSMTPAddress` / `ForwardingAddress` plus any inbox rule with `ForwardTo` / `RedirectTo` / `ForwardAsAttachmentTo` — so a forward that has not fired inside the traced window is still visible.

Uses `Get-MessageTraceV2` and `Get-MessageTraceDetailV2` only — the old `Get-MessageTrace` / `Get-MessageTraceDetail` are retired, and the script stops with a hint when the V2 cmdlets are missing. Ranges longer than the V2 limit are split into 10-day chunks automatically, and every chunk is paginated with `-StartingRecipientAddress` until exhausted. Exchange Online PowerShell because Graph has no message-trace API; the forwarding configuration is read there too.

**Parameters**

| Parameter | Required | Default | Description |
|-----------|----------|---------|-------------|
| `-Mailbox` | No | — | Trace both directions for this address (sent **and** received) and pull its forwarding config |
| `-SenderAddress` | No | — | Filter on sender address. Aliased as `-Sender` (`$Sender` is a PowerShell automatic variable, so it cannot be the parameter's real name) |
| `-Recipient` | No | — | Filter on recipient address |
| `-ForwardAddress` | No | — | Known forward/exfiltration address(es) to trace as recipients on top of whatever forwarding config is discovered. Use when the forward has **already been removed** — there is then no config left to find, but its past deliveries are still in the trace |
| `-Subject` | No | — | Client-side subject filter, wildcards allowed (message trace cannot filter on subject server-side) |
| `-MessageId` | No | — | Internet MessageId to trace, with or without angle brackets |
| `-Days` | No | `2` | Days back from `-EndDate`. Ignored if `-StartDate` is given |
| `-StartDate` | No | — | Explicit window start (local time) |
| `-EndDate` | No | now | Explicit window end (local time) |
| `-Status` | No | — | `Delivered`, `Failed`, `Pending`, `Expanded`, `Quarantined`, `FilteredAsSpam`, `GettingStatus`, `None` |
| `-IncludeDetails` | No | off | Retrieve per-hop delivery detail — this is what exposes redirect / transport-rule targets. Slow and throttled |
| `-MaxDetailLookups` | No | `50` | Cap on hop-detail lookups; truncation is reported explicitly |
| `-ResolveSiblings` | No | off | Re-trace every matched `MessageId` without sender/recipient filter to reveal **all** recipients — catches forward targets that are no longer configured. One extra call per MessageId |
| `-MaxSiblingLookups` | No | `100` | Cap on sibling lookups |
| `-SkipForwardingConfig` | No | off | Skip the mailbox forwarding / inbox rule inspection |
| `-OutputPath` | No | `C:\Temp\` / `~/Downloads` | Main CSV path. Detail and forwarding reports are written alongside it with `_Details` / `_ForwardingConfig` suffixes |
| `-TenantId` | No | GDAP customer / own tenant | Tenant ID or domain |
| `-ClientId` / `-CertificateThumbprint` | No | — | App-only sign-in with your own app. Without them: delegated, as yourself |
| `-AppOnly` | No | off | App-only with the tenant's `ClientId` and `CertificateThumbprint` from `graph.appid.json` |

**Examples**

```powershell
# Everything one mailbox sent and received in the last 2 days, incl. forwards
.\Get-MessageTraceReport.ps1 -Mailbox "user@contoso.com"

# One specific flow over the last 30 days, with per-hop detail
.\Get-MessageTraceReport.ps1 -Sender "boss@contoso.com" -Recipient "user@contoso.com" -Days 30 -IncludeDetails

# Where did this specific message end up?
.\Get-MessageTraceReport.ps1 -MessageId "<abc123@contoso.com>" -Days 10 -IncludeDetails

# Suspected external forward — full picture, incl. targets no longer configured
.\Get-MessageTraceReport.ps1 -Mailbox "facturen@contoso.com" -Days 10 -ResolveSiblings -IncludeDetails

# The forward was already removed, but the address is known — trace it anyway
.\Get-MessageTraceReport.ps1 -Mailbox "facturen@contoso.com" -Days 10 -ResolveSiblings `
    -ForwardAddress "exfil@lookalike-domain.nl"

# All failed mail from one sender in an explicit window
.\Get-MessageTraceReport.ps1 -Sender "noreply@contoso.com" -Status Failed `
    -StartDate (Get-Date "2026-08-01") -EndDate (Get-Date "2026-08-08")
```

**Notes**
- Message trace retains **90 days**; the script warns when the requested window reaches past that
- Reading inbox rules requires permissions on the mailbox — mailboxes that cannot be read are skipped silently (use `-Verbose` to see which)
- `-IncludeDetails` issues one API call per message and is subject to Exchange Online throttling; raise `-MaxDetailLookups` deliberately

**Required module:** `ExchangeOnlineManagement` — installed by `scripts\Startup\Install-Modules.ps1`.

---

### Remove-PhishingMessage.ps1

Incident-response companion to `Get-MessageTraceReport.ps1`: the trace tells you **who received** the phish, this script **removes it again**. Dry-run by default — nothing is deleted without `-Apply`.

**Two engines**

| Engine | How it finds messages | Use it when |
|--------|----------------------|-------------|
| `Purview` | One KQL Content Search across the tenant, then `New-ComplianceSearchAction -Purge` | You do **not** know the recipients, or you need a **HardDelete**. Reports counts **per mailbox**, not individual messages |
| `Graph` | Enumerates each target mailbox over the Graph mail API and deletes message by message | You **do** know the recipients (from the trace) and want it gone **now**, with a per-message report |

Engine defaults to `Graph` when `-Mailbox` is given and `Purview` otherwise. Override with `-Engine`.

> **Why two engines.** Purview reads the **search index**, which lags delivery by roughly 15–30 minutes — a purge fired straight after the phish lands can honestly report *0 hits* and still leave the message sitting in every inbox. Graph queries the mailbox directly and has no such lag, but it needs the recipient list and cannot write to `Recoverable Items\Purges`, so it cannot hard-delete. During a live campaign the usual sequence is: trace → **Graph** the known recipients immediately → **Purview** sweep tenant-wide half an hour later to catch the rest.

**Delete types**

| Value | Lands in | User can recover? | Engines |
|-------|----------|-------------------|---------|
| `Recycle` | Deleted Items | Yes, trivially | Graph |
| `SoftDelete` *(default)* | `Recoverable Items\Deletions` | Yes, via "Recover deleted items" | Both |
| `HardDelete` | `Recoverable Items\Purges` | No — retained only if the mailbox is on hold | Purview |

**Parameters**

| Parameter | Required | Default | Description |
|-----------|----------|---------|-------------|
| `-Mailbox` | No | — | Target mailbox address(es). Required for Graph unless `-AllMailboxes`. Omitted on Purview = every mailbox in the tenant |
| `-AllMailboxes` | No | off | Sweep every mailbox. Implicit for Purview; for Graph this is one query per mailbox and is slow |
| `-MessageId` | No | — | Internet MessageId, with or without angle brackets. **The precise selector** — matches that one message and nothing else |
| `-SenderAddress` | No | — | Sender address. Aliased as `-Sender` (`$Sender` is a PowerShell automatic variable) |
| `-Subject` | No | — | Purview matches this as an indexed phrase; Graph matches client-side and accepts wildcards |
| `-AttachmentName` | No | — | Attachment filename, wildcards allowed (e.g. `*.html`) |
| `-BodyContains` | No | — | Word or phrase in the body. **Purview only** — Graph would have to download every body |
| `-ReceivedAfter` | No | — | Only messages received at or after this moment (local time) |
| `-ReceivedBefore` | No | — | Only messages received at or before this moment (local time) |
| `-Engine` | No | see above | `Purview` or `Graph` |
| `-DeleteType` | No | `SoftDelete` | `Recycle`, `SoftDelete` or `HardDelete` (see table above) |
| `-Apply` | No | off | **Actually delete.** Without it the script only reports what it found |
| `-SearchName` | No | `Phish_<timestamp>` | Name of the Content Search to create. Purview requires unique names |
| `-KeepSearch` | No | off | Keep the Content Search afterwards so you can inspect it in the Purview portal |
| `-IncludeCalendar` | No | off | Also remove matching **calendar items**, not just mail. Works on **both engines**; needs `-Subject` or `-SenderAddress` |
| `-CalendarDaysBack` | No | `30` | How far back to scan the calendar |
| `-CalendarDaysForward` | No | `365` | How far forward to scan the calendar |
| `-VerifyWithGraph` | No | off | After a Purview purge, check the affected mailboxes over Graph to confirm the messages are really gone. Needs the same Graph access as `-Engine Graph` |
| `-MaxPurgeRounds` | No | `10` | Purview purges max 10 items per mailbox per action, so the script loops rounds. 10 rounds = up to 100 items per mailbox |
| `-MaxMessagesPerMailbox` | No | `500` | Graph safety cap per mailbox; hitting it is reported explicitly |
| `-TimeoutMinutes` | No | `30` | How long to wait for a search or purge action to complete |
| `-OutputPath` | No | `C:\Temp\` / `~/Downloads` | CSV report path |
| `-TenantId` | No | GDAP customer | Tenant ID or domain, used when the script has to connect itself |
| `-ClientId` | No | — | Your own App Registration for app-only Graph auth — skips the automatic temporary app |
| `-ClientSecret` | No | — | Client secret for `-ClientId` |
| `-CertificateThumbprint` | No | — | Certificate thumbprint for `-ClientId` |
| `-AppOnly` | No | off | Your own app with `ClientId` and `CertificateThumbprint` from `graph.appid.json` |
| `-Delegated` | No | off | Graph engine as yourself (`Mail.ReadWrite.Shared`, plus `Calendars.ReadWrite.Shared` with `-IncludeCalendar`) — no app at all. Reaches **only mailboxes you already have Full Access on**, so it suits a few known recipients, not `-AllMailboxes`. Not under GDAP |

**Examples**

```powershell
# 1. What would be removed, tenant-wide? (no -Apply = nothing is deleted)
.\Remove-PhishingMessage.ps1 -MessageId "<abc123@evil.example>"

# 1b. Purge, then confirm over Graph that it is really gone
.\Remove-PhishingMessage.ps1 -MessageId "<abc123@evil.example>" `
    -DeleteType HardDelete -Apply -VerifyWithGraph

# 2. Same, now actually purge it beyond user recovery
.\Remove-PhishingMessage.ps1 -MessageId "<abc123@evil.example>" `
    -DeleteType HardDelete -Apply

# 3. Known recipients from the message trace — immediate, no index lag
.\Remove-PhishingMessage.ps1 `
    -Mailbox "a@contoso.com","b@contoso.com" `
    -Sender  "no-reply@evil.example" `
    -Subject "*password expires*" `
    -Apply

# 4. Campaign sweep: everything from one sender in a window, tenant-wide
.\Remove-PhishingMessage.ps1 -Sender "no-reply@evil.example" `
    -ReceivedAfter (Get-Date "2026-08-30") -DeleteType HardDelete -Apply

# 5. Phishing MEETING INVITE, tenant-wide: hard-delete the mail AND the events
.\Remove-PhishingMessage.ps1 -Sender "no-reply@evil.example" -Subject "kick-off" `
    -DeleteType HardDelete -IncludeCalendar -Apply -VerifyWithGraph

# 6. HTML attachment campaign
.\Remove-PhishingMessage.ps1 -AttachmentName "*.html" `
    -Sender "billing@evil.example" -Apply

# 7. Two known recipients you have Full Access on — Graph as yourself, no app
.\Remove-PhishingMessage.ps1 -Mailbox "a@contoso.com","b@contoso.com" `
    -Sender "no-reply@evil.example" -Delegated -Apply
```

**Typical incident flow**

```powershell
# Who got it, and where did it go?
.\Get-MessageTraceReport.ps1 -Sender "no-reply@evil.example" -Days 2 -ResolveSiblings

# Pull it from the known recipients right now (no index lag)
.\Remove-PhishingMessage.ps1 -Mailbox $recipients -MessageId "<abc123@evil.example>" -Apply

# ~30 minutes later, sweep the tenant for anything the trace missed
.\Remove-PhishingMessage.ps1 -MessageId "<abc123@evil.example>" -DeleteType HardDelete -Apply
```

**Required permissions**

| Engine | Permission |
|--------|-----------|
| `Purview` | Membership of the **Search And Purge** role — in practice the *Organization Management* or *eDiscovery Manager* role group in the Purview compliance portal. Connects delegated via `Connect-IPPSSession -EnableSearchOnlySession`, the script's own call, so no Exchange Online session is opened alongside it. A GDAP customer is reached with `-DelegatedOrganization`; outside GDAP you land in the tenant of the account you sign in with, so sign in with an admin of the target tenant - `-TenantId` does not redirect the Purview sign-in there |
| `Graph` | App-only `Mail.ReadWrite` by default — **you do not have to arrange this yourself**, see the three routes below. Or `-Delegated` with Full Access on the target mailboxes |

**How the Graph engine (and `-VerifyWithGraph`) gets its access**

The same three-way pattern as [`Move-InboxToArchive.ps1`](Move-InboxToArchive.ps1) ([docs](#move-inboxtoarchiveps1)) and the SharePoint reporting scripts, tried in order:

| # | Route | What it needs |
|---|-------|---------------|
| 1 | An app-only Graph session you already established | Nothing — it is used as-is |
| 2 | `-ClientId` + `-TenantId` + (`-ClientSecret` or `-CertificateThumbprint`), or `-AppOnly` | Your own app with `Mail.ReadWrite` application permission, admin consent granted. **With `-ClientSecret` this is the most robust route** — it takes its token over plain REST and never loads the Graph SDK |
| 3 | **Automatic** — device code sign-in, then a short-lived App Registration that self-grants `Mail.ReadWrite`, hands over an app-only token, and is **removed again when the run finishes** | Global Administrator or Privileged Role Administrator for that one-time sign-in. No extra modules |

Route 3 is what happens when you pass nothing, so `-VerifyWithGraph` works out of the box. The delegated role grants the consent, so there is no separate admin-consent screen. If setup fails halfway, the partly-created app is removed before the error is reported — no orphans left in Entra ID.

Routes 2 (with `-ClientSecret`) and 3 are both built on plain REST — device code flow for the sign-in, the Graph REST API for creating and deleting the app registration. **Neither loads the Graph SDK**, which is what lets them work in the same session that already connected to Exchange. Route 3 shows a code to enter at `microsoft.com/devicelogin`:

```
  ------------------------------------------------------------
   To sign in, use a web browser to open https://microsoft.com/devicelogin
   and enter the code ABCD-EFGH to authenticate.
  ------------------------------------------------------------
```

> **Exchange and Graph fight over MSAL.** `ExchangeOnlineManagement` and `Microsoft.Graph.Authentication` each bundle their own `Microsoft.Identity.Client`, and .NET loads only the first one a process touches. So a Purview purge (which connects Exchange) followed by `-VerifyWithGraph` in the same window makes the Graph SDK call into an MSAL whose API does not match, and it fails with `Method not found: ... WithLogging(...)` — which looks nothing like the version clash it is.
>
> Routes 2 (`-ClientSecret`) and 3 sidestep this entirely by never loading the SDK. Only the `-CertificateThumbprint` variant and reusing an existing `Connect-MgGraph` session still go through it, and both report the clash for what it is rather than leaving you to read the stack trace.
>
> When `-VerifyWithGraph` is used with the Purview engine, Graph access is established **before** the purge, so a verification that cannot run is reported up front instead of after the messages are gone. The purge still runs either way — a failed verification never means a failed purge.

> Delegated `Mail.ReadWrite` only ever reaches *your own* mailbox, so an existing delegated `Connect-MgGraph` session is deliberately **not** accepted for the Graph engine; the script falls through to route 2 or 3 instead. That is why app-only is the default. `-Delegated` is the explicit alternative: a device code sign-in over the same plain REST with `Mail.ReadWrite.Shared`, refreshed for long runs, which works only on mailboxes where you already hold Full Access. Note that `Mail.ReadWrite` (application) grants access to **every** mailbox in the tenant; scope the app with `New-ApplicationAccessPolicy` if that is wider than you want.

> GDAP-aware: under a GDAP session (`$global:authMode -eq 'GDAP'`, set by `Connect-Tenant` / `load.ps1`) `-TenantId` is resolved from the selected customer tenant, same as the SharePoint scripts.

**Notes**
- The calendar needs `Calendars.ReadWrite`, which `Mail.ReadWrite` does not cover. The automatic temporary app grants it **only when `-IncludeCalendar` is used**, and the script checks the roles claim in the issued token before doing any work — an app-only token is handed out whether or not the grant has landed, and a token minted too early is cached for an hour, which otherwise turns into a 403 on every single mailbox for the whole run
- **A phishing meeting invite is only half gone when the mail is deleted.** The invitation leaves an event in the calendar, and `/messages` and `/events` are separate collections — neither engine touches the calendar by default. `-IncludeCalendar` sweeps those too, matching on `-Subject` or `-SenderAddress` (as organiser). Without a selector it refuses rather than walk the whole calendar
- **`-IncludeCalendar` works with the Purview engine too**, and that pairing is the full clean-up of a meeting-invite phish: Purview hard-deletes the invitation across the tenant, then a Graph pass removes the events it left behind in exactly the mailboxes the search hit. The calendar pass needs the same Graph access as `-VerifyWithGraph`, and a mailbox it cannot reach is reported rather than counted as clean
- Verification follows suit: with `-IncludeCalendar` it checks the calendar as well, and without it prints *"mail only — calendar items are not checked"* rather than reporting a mailbox clean on incomplete evidence
- **Nothing in Purview can confirm a purge.** The purge action reports what the service believes it did, and the search index keeps listing purged items for up to ~30 minutes — so re-running the script is not a check. `-VerifyWithGraph` is the only lag-free verification: it re-asks the *same* query the Graph engine deletes on, directly against the mailboxes the search hit. Soft- and hard-deleted items sit in Recoverable Items, which Graph does not list, so a purged message correctly reads as gone
- Verification distinguishes **"could not check"** from **"clean"**. A mailbox that returns 403 is reported as unverified, never as confirmed. It also never fails the run — a purge that already happened is not reported as failed because the check could not run
- **Purview cannot show you the individual messages.** Content Search reports item counts per mailbox; the preview action that used to return sender and subject per message is [documented as on-premises only](https://learn.microsoft.com/en-us/powershell/module/exchangepowershell/new-compliancesearchaction?view=exchange-ps) since the May 2025 eDiscovery changes. For per-message detail, take the mailbox list from the Purview run and re-run those addresses through `-Engine Graph`
- Purview runs searches and purges server-side and they routinely take minutes. The script reports the job status and elapsed time roughly every 15 seconds while it waits, so a slow step is visibly slow rather than looking hung, and `-TimeoutMinutes` (default 30) bounds it
- **Rounds are planned, not polled.** A purge removes at most 10 items per mailbox per action, so the script computes `ceil(max items per mailbox / 10)` from the first search. It deliberately does *not* loop until the index goes quiet: the index lags a purge by up to ~30 minutes, so that would re-purge the same items and then report a false truncation. What each round actually removed is read back from the purge action itself
- A single content search purges at most **50,000 mailboxes**; beyond that the script warns and you should batch with `-Mailbox`. Microsoft points at the Graph `ediscoverySearch: purgeData` API (100 items per location) for bulk work
- **Requires ExchangeOnlineManagement 3.9.0+** for the Purview engine. Content Search runs on a backend that a plain IPPS connection no longer reaches: without `-EnableSearchOnlySession` the cmdlets are present but `Start-ComplianceSearch` fails at initialisation. The script passes the switch when it connects itself. **If you were already connected without it, the session cannot be repaired from inside the process** — open a new PowerShell window and let the script connect
- **You do not need the whole subject.** `-Subject` matches a fragment: on Purview it becomes a KQL phrase, which matches anywhere in the subject, so `-Subject "kick-off meeting"` finds every mail containing those words in that order. A long, punctuation-heavy subject is in fact the *fragile* choice — commas, apostrophes and times like `14:09` word-break badly. Short and distinctive wins
- **Matching inside a word** is the one thing KQL cannot do. A leading `*` is dropped (the script warns rather than silently ignoring it) and a trailing `*` only survives on a single word, since a wildcard is inert inside a quoted phrase. For true substring matching use `-Engine Graph` with `-Mailbox`, which matches client-side and takes wildcards as written
- **Selectors combine with AND.** The usual phishing pair is the sender plus a subject fragment: `-Sender "no-reply@evil.example" -Subject "kick-off meeting"`. When the sender rotates addresses, `-BodyContains "a distinctive sentence"` (Purview only) is often the most durable selector
- A run that fails partway no longer leaves its Content Search behind — cleanup runs in a `finally`. Searches orphaned by older runs can be listed with `Get-ComplianceSearch | Where-Object Name -like 'Phish_*'` and removed with `Remove-ComplianceSearch`
- The script **refuses to run** without at least one of `-MessageId`, `-SenderAddress`, `-Subject`, `-AttachmentName` or `-BodyContains` — a date range on its own would match every message in every mailbox
- **Index lag** (Purview only): a message delivered in the last ~30 minutes may not be searchable yet. A `0 hits` result straight after delivery is not proof the phish is gone — wait and re-run, or use the Graph engine
- Purge covers the **primary mailbox only** — neither engine reaches the archive mailbox
- KQL has no wildcard-in-phrase support, so `-Subject "*invoice*"` has its wildcards stripped on the Purview engine and is matched as a phrase; on Graph the wildcards work as written
- Every run writes a CSV report of what was matched and what was deleted

**Required modules:** `ExchangeOnlineManagement`, and optionally `Microsoft.Graph.Authentication` — both installed by `scripts\Startup\Install-Modules.ps1`.

Microsoft.Graph.Authentication is only needed to reuse an existing `Connect-MgGraph` session or to use `-CertificateThumbprint`. The `-ClientSecret` and automatic temporary-app routes run on plain REST and need nothing beyond ExchangeOnlineManagement.

---

### Restore-MailboxMessages.ps1

Undoes a bad day in one mailbox: messages that were **moved** or **deleted** on a given date go back to the folder they came from, and the run reports **who did it** — account, as owner / delegate / admin, with which client, from which IP. Preview by default — nothing is moved without `-Apply`.

**Three sources, because none covers every case**

| Part | Where it looks | How it knows the original folder | Who did it |
|------|----------------|----------------------------------|------------|
| Audit log | `Search-UnifiedAuditLog` — `Move`, `MoveToDeletedItems`, `SoftDelete`, `HardDelete` on this mailbox | Records the source folder of every move | **Yes** — account, logon type, client, IP, app ID |
| `Deleted` | `Get-/Restore-RecoverableItems` over Deleted Items, Recoverable Items and Purges (only kept under a hold), filtered on the moment of deletion | Exchange keeps it itself (`LastParentPath`) | Looked up in the audit log by subject and time |
| `Deleted` without the role | Graph: **everything** in Deleted Items and Recoverable Items\Deletions that changed in the window, plus every audited `MoveToDeletedItems` / `SoftDelete` | The audit log for audited deletions; otherwise — and for anything deleted out of Deleted Items itself — the **Inbox** | From the audit record (exact, by MessageId) |
| `Moved` | Every audited `Move` on the day, traced to the **first** folder the message left, found over Graph by Internet MessageId and moved back | From the audit log only | From the audit record |

> **Why the audit log matters twice.** A plain move leaves no trace of where a message came from — not in Graph, not in Exchange. The audit record is the only place that knows, and the same record names the person. Moves **out of** Deleted Items or Recoverable Items are left alone: those were restores, and reversing them would delete the message again.

Messages that landed in **Archive** without an audit record — Exchange does not audit the owner's own `Move` by default, and app-driven archiving (e.g. [`Move-InboxToArchive.ps1`](Move-InboxToArchive.ps1)) can be missing too — are **listed** from the Archive folder by modification time. They are only moved to the Inbox with `-UnauditedArchiveToInbox`, because reading or flagging a message changes that time as well.

**Parameters**

| Parameter | Required | Default | Description |
|-----------|----------|---------|-------------|
| `-Mailbox` | Yes | — | UPN or primary SMTP address |
| `-Date` | One of | — | The day the messages were moved or deleted (local time, whole day) |
| `-After` | these | — | Start of a window (local time) instead of `-Date`. Without `-Before`: **everything from this date until now**. Aliases `-From`, `-Since` |
| `-Before` | No | now | End of that window |
| `-Include` | No | `Deleted`, `Moved` | Which part to run. The who-did-what report is always produced |
| `-UnauditedArchiveToInbox` | No | off | Also move unaudited Archive items modified in the window to the Inbox |
| `-Apply` | No | off | **Actually restore.** Without it the run only reports |
| `-OutputPath` | No | `C:\Temp\` / `~/Downloads` | CSV report path; the audit trail is written next to it as `*_Audit.csv` |
| `-TenantId` | No | GDAP customer | Tenant ID or domain; needed for app-only Graph unless resolvable from GDAP |
| `-ClientId` | No | — | Your own App Registration (Mail.ReadWrite application) — skips the temporary app |
| `-ClientSecret` | No | — | Client secret for `-ClientId` |
| `-CertificateThumbprint` | No | — | Certificate thumbprint for `-ClientId` |
| `-AppOnly` | No | off | Your own app with `ClientId` and `CertificateThumbprint` from `graph.appid.json` |
| `-Delegated` | No | off | Graph as yourself (`Mail.ReadWrite.Shared`), no app at all. Works only when you **already have Full Access** on `-Mailbox`; a fresh grant can take up to an hour to reach Graph. Not under GDAP |

**Examples**

```powershell
# 1. What was moved or deleted on 25 September, by whom, and what would go back?
.\Restore-MailboxMessages.ps1 -Mailbox "user@contoso.com" -Date 2026-09-25

# 2. Put it all back
.\Restore-MailboxMessages.ps1 -Mailbox "user@contoso.com" -Date 2026-09-25 -Apply

# 2b. Everything moved or deleted from 20 September until now
.\Restore-MailboxMessages.ps1 -Mailbox "user@contoso.com" -Since 2026-09-20 -Apply

# 3. Only the deletions, in a precise window — no Graph access needed at all
.\Restore-MailboxMessages.ps1 -Mailbox "user@contoso.com" -Include Deleted `
    -After "2026-09-25 14:00" -Before "2026-09-25 16:00" -Apply

# 3b. Graph as yourself, because you already have Full Access on the mailbox
.\Restore-MailboxMessages.ps1 -Mailbox "user@contoso.com" -Date 2026-09-25 -Delegated

# 4. Undo a Move-InboxToArchive.ps1 run, including the unaudited Archive items
.\Restore-MailboxMessages.ps1 -Mailbox "user@contoso.com" -Date 2026-09-25 `
    -UnauditedArchiveToInbox -Apply
```

**Output**

- On screen: every message with `[Status] time | current folder -> target folder | who | subject`, then a **who moved / deleted what** table grouped by account, logon type, client and operation, with the time span and IPs.
- `MailRestore_<mailbox>_<timestamp>.csv` — one row per message: phase, action time, actor, logon type, client, IP, subject, current and target folder, status.
- `..._Audit.csv` — the raw audit trail for the mailbox in the window, source and destination folder included.

| Status | Meaning |
|--------|---------|
| `WouldRestore` / `Restored` | Preview / done |
| `AlreadyInPlace` | Already back in the original folder — nothing to do |
| `NotFound` | The moved message is no longer in the mailbox (deleted since — the `Deleted` part covers that) |
| `Ambiguous` | Several copies with the same MessageId; left alone |
| `NotAudited` | Archive item without an audit record, listed only |
| `NotRestored` | Restore-RecoverableItems reported nothing, but the item is still in Recoverable Items afterwards |
| `Unreachable` | Hard-deleted (Purges) while the run is on the Graph route — only `Restore-RecoverableItems` with the role can reach it |

**Required permissions**

| Part | Permission |
|------|-----------|
| Audit log | **View-Only Audit Logs** or **Audit Logs** (Organization Management / Compliance Management) |
| `Deleted` | **Mailbox Import Export** — not in any role group by default: `New-ManagementRoleAssignment -Role "Mailbox Import Export" -User admin@contoso.com`, then reconnect. **Optional:** without it the run restores over Graph instead — everything except hard-deleted items |
| `Moved` (and `Deleted` without the role) | App-only `Mail.ReadWrite`, through the same three routes as [`Remove-PhishingMessage.ps1`](#remove-phishingmessageps1): an existing app-only session, `-ClientId` / `-AppOnly`, or a temporary app removed at the end (its sign-in is always a device code over plain REST, to stay clear of the Exchange module's MSAL). App-only is the default because a delegated token reaches another user's mailbox only with Full Access on it; `-Delegated` takes that route when you have it |
| Sign-in | Exchange Online connects delegated through `Connect-M365Exchange` (device code and GDAP customer per `load.config.ps1`); an existing session is reused |

**Notes**

- The audit log is **30–90 minutes** (sometimes 24 hours) behind. A run on the same day can miss the latest actions.
- Longer windows (`-Since`) are searched in the audit log **one day at a time**, because a single search stops at 50,000 records tenant-wide. The run warns when the window reaches past what is still kept: Recoverable Items holds deleted items for `RetainDeletedItemsFor` (14 days by default, 30 at most) unless the mailbox is on hold, and the audit log usually keeps 180 days. Deleted Items itself is not affected by that limit.
- The run lists which of `Move`, `MoveToDeletedItems`, `SoftDelete`, `HardDelete` are **not audited** for owner, delegate and admin on this mailbox. By default the owner's own `Move` is not — those moves cannot be traced back or attributed. Enable it for next time: `Set-Mailbox user@contoso.com -AuditOwner @{Add='Move'}`.
- Moves by an Inbox rule run as the mailbox itself and are often not audited. Moves into the **online archive mailbox** by a retention policy are a different mailbox and out of scope.
- When the original folder of a move no longer exists, the message goes to the Inbox and the CSV says so.
