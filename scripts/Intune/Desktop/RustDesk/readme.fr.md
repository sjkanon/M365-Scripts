[English](readme.md) · [Nederlands](readme.nl.md) · **Français**

[M365-Scripts](../../../../readme.fr.md) › [scripts](../../../readme.fr.md) › [Intune](../../readme.fr.md) › [Desktop](../readme.fr.md) › **RustDesk**

# RustDesk

Assistance à distance de secours : déploie [RustDesk](https://rustdesk.com) avec **votre propre serveur** via Intune. Chaque appareil reçoit son propre mot de passe aléatoire et transmet son ID RustDesk et son mot de passe, chiffrés, à une adresse de votre choix.

---

## Fonctionnement

1. `Deploy-RustDeskIntune.ps1` télécharge le MSI depuis GitHub, vérifie le SHA-256 et la signature, construit le `.intunewin` et crée ou met à jour l'application Intune.
2. Sur l'appareil, `Install-RustDesk-Intune.ps1` (en tant que SYSTEM) installe RustDesk, configure votre serveur et sa clé, n'autorise que le mot de passe permanent et définit un nouveau mot de passe aléatoire de 24 caractères.
3. L'ID et le mot de passe sont chiffrés sur l'appareil avec votre clé publique RSA et envoyés en https. Le destinataire n'a qu'à les conserver ; seul le détenteur de la clé privée peut les lire.
4. La détection ne signale « installé » qu'après une transmission réussie. En cas d'échec, Intune réessaie plus tard.

## Scripts

| Script | Description |
|--------|-------------|
| [`Deploy-RustDeskIntune.ps1`](Deploy-RustDeskIntune.ps1) ([docs](#deploy-rustdeskintuneps1)) | Le script à exécuter (PowerShell 7, sous Windows) |
| [`Install-RustDesk-Intune.ps1`](Install-RustDesk-Intune.ps1) | Commande d'installation de l'application Win32 |
| [`Uninstall-RustDesk-Intune.ps1`](Uninstall-RustDesk-Intune.ps1) | Commande de désinstallation : MSI, paramètres du service et marqueur |
| [`Detect-RustDesk-Intune.ps1`](Detect-RustDesk-Intune.ps1) | Script de détection (64 bits) |
| [`Test-RustDeskInstall.ps1`](Test-RustDeskInstall.ps1) | Test sur un Windows jetable dans GitHub Actions |

## Fichier de configuration

Un fichier JSON à indiquer avec `-ConfigPath`. Il contient un jeton : **ne jamais le mettre dans git**. Il fait partie du paquet, un administrateur local peut donc le lire ; le jeton permet seulement de transmettre, pas de consulter.

| Champ | Signification |
|---|---|
| `Server` | Nom d'hôte du serveur RustDesk |
| `ServerKey` | Clé publique du serveur (`id_ed25519.pub`) |
| `ReportUrl` | Adresse https qui reçoit le POST |
| `ReportToken` | Jeton qui identifie le client |
| `ReportKeyModulus` | Clé publique RSA (4096 bits, base64), module |
| `ReportKeyExponent` | Même clé, exposant (en général `AQAB`) |

L'appareil envoie `{"token", "pc", "data"}` ; `data` est le base64 de RSA-OAEP (SHA-1) sur `{"id", "ww"}` (`ww` = mot de passe).

### Deploy-RustDeskIntune.ps1

**Paramètres**

| Paramètre | Par défaut | Description |
|---|---|---|
| `-AssignmentGroupName` | *(obligatoire)* | Groupe Entra affecté en Required ; uniquement à la création. Inutile avec `-PackageOnly` |
| `-ConfigPath` | *(obligatoire)* | Fichier de configuration, voir ci-dessus |
| `-RustDeskVersion` | la plus récente | Version de RustDesk |
| `-WorkingDirectory` | `C:\Temp\RustDeskDeploy` | Dossier de travail ; le jeton en est supprimé à la fin |
| `-AppDisplayName` | `RustDesk (backup remote support)` | Nom utilisé pour retrouver l'application |
| `-PackageOnly` | désactivé | Construire seulement le `.intunewin` |
| `-Force` | désactivé | Ignorer la confirmation |
| `-TenantId`, `-ClientId`, `-CertificateThumbprint`, `-AppOnly`, `-IntuneWinAppUtilPath`, `-MinimumSupportedWindowsRelease` | — | Identique à [ClaudeDesktop](../ClaudeDesktop/readme.fr.md) |

**Exemples**

```powershell
.\Deploy-RustDeskIntune.ps1 -AssignmentGroupName "SG-Apps-RustDesk-Pilot" -ConfigPath C:\Beheer\rustdesk.config.json
.\Deploy-RustDeskIntune.ps1 -ConfigPath C:\Beheer\rustdesk.config.json -PackageOnly
```

**Remarques**

- Commencez par un groupe pilote. Une affectation à tous les appareils donne un accès sans surveillance à tous à quiconque détient les mots de passe.
- Chaque mise à jour de l'application définit et transmet un nouveau mot de passe.
- RustDesk n'accepte le mot de passe qu'en argument de ligne de commande ; il est donc brièvement visible pour les administrateurs et dans un audit des processus qui enregistre les lignes de commande.
- Journaux sans mot de passe : `%ProgramData%\RustDeskDeploy\install.log` et `msi.log`.
- L'installation, la transmission, la détection et la désinstallation sont testées sous Windows dans GitHub Actions. Non testé : un déploiement via Intune même.
