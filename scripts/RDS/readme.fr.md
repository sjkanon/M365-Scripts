[English](readme.md) · [Nederlands](readme.nl.md) · **Français**

[M365-Scripts](../../readme.fr.md) › [scripts](../readme.fr.md) › **RDS**

# RDS

Scripts de diagnostic, de supervision et de préparation pour l'infrastructure RDP / RD Web Access et les hôtes de session AVD. Exécutez-les directement sur le serveur RDS/RDWeb pour obtenir des résultats complets — les cibles distantes ne bénéficient que de vérifications au niveau de la connectivité.

---

## Scripts

| Script | Description |
|--------|-------------|
| [`Test-RDSDiagnostics.ps1`](Test-RDSDiagnostics.ps1) ([docs](#test-rdsdiagnosticsps1)) | Contrôle d'état ponctuel — services, configuration, certificats, compte utilisateur, journaux d'événements |
| [`New-OutlookBaselineGPO.ps1`](New-OutlookBaselineGPO.ps1) ([docs](#new-outlookbaselinegpops1)) | Crée ou met à jour une GPO utilisateur avec une base de bonnes pratiques pour Outlook classique sur les hôtes de session : boîtes partagées en ligne, AutoDiscover directement vers Microsoft 365, pas de migration vers le nouvel Outlook ; d'abord `-WhatIf` |
| [`Test-OutlookSharedMailboxes.ps1`](Test-OutlookSharedMailboxes.ps1) ([docs](#test-outlooksharedmailboxesps1)) | Pourquoi les boîtes partagées ne se mettent plus à jour dans Outlook classique — par utilisateur connecté : stratégie du mode mis en cache, remplacements AutoDiscover, âge et espace libre de l'OST, build Office, événements FSLogix/Outlook (lecture seule) |
| [`Watch-RDSLive.ps1`](Watch-RDSLive.ps1) ([docs](#watch-rdsliveps1)) | Surveillance en temps réel des événements de session et de licences |
| [`Get-FSlogix-errors.ps1`](Get-FSlogix-errors.ps1) ([docs](#get-fslogix-errorsps1)) | Diagnostic des profils FSLogix / Azure Files sur un hôte de session AVD |
| [`Invoke-FSLogixShrink.ps1`](Invoke-FSLogixShrink.ps1) ([docs](#invoke-fslogixshrinkps1)) | Réduire les disques de profil FSLogix d'un partage (Invoke-FslShrinkDisk), ou vérifier si FSLogix les compacte lui-même à la déconnexion |
| [`Update-SessionHostImage.ps1`](Update-SessionHostImage.ps1) ([docs](#update-sessionhostimageps1)) | Vérifier et préparer une image Windows 11 multisession ou un hôte de session AVD pour que le nouveau Teams, le nouvel Outlook et Copilot continuent de fonctionner avec FSLogix — FSLogix lui-même n'est pas modifié |
| [`Watch-M365Apps.ps1`](Watch-M365Apps.ps1) ([docs](#watch-m365appsps1)) | Watchdog (tâche planifiée) — teste le nouveau Teams, le nouvel Outlook, Copilot, l'Outil Capture d'écran (Snipping Tool) et Photos avec notre propre compte (`itceadmin`) sur un hôte de session, répare ce qui est cassé avant qu'un client ne le subisse, et le signale à n8n |
| [`Get-M365AppsLog.ps1`](Get-M365AppsLog.ps1) ([docs](#get-m365appslogps1)) | Collecte, en lecture seule, ce qui s'est passé avec le nouveau Teams, le nouvel Outlook, Copilot, l'Outil Capture d'écran (Snipping Tool) et Photos sur un hôte de session — par utilisateur ce qui est inscrit et lancé, les événements, et ce que le watchdog a fait et conclurait, avec ses angles morts — dans un seul zip |
| [`Repair-M365AppsHost.ps1`](Repair-M365AppsHost.ps1) ([docs](#repair-m365appshostps1)) | Répare et teste en une fois tout ce que le watchdog continue de signaler sur un hôte de session - FSLogix ne rejoue plus les packages AppX, le magasin de packages, Teams et Outlook à la build la plus récente, puis une exécution du watchdog comme test - et dit si l'hôte doit redémarrer |
| [`Install-M365AppsWatchdog.ps1`](Install-M365AppsWatchdog.ps1) ([docs](#install-m365appswatchdogps1)) | Installe ou met à jour le watchdog sur un ou plusieurs hôtes de session depuis ce checkout, en conservant les paramètres de chaque hôte (webhook, comptes, applications, intervalle), puis les vérifie ou les répare si souhaité |

---

### Test-RDSDiagnostics.ps1

Détermine pourquoi les utilisateurs ne peuvent pas se connecter à un serveur RDP ou RD Web Access.

**Vérifications effectuées**

| Domaine | Détails |
|------|---------|
| Serveur RDP | État de `TermService`/`SessionEnv`/`UmRdpService`, RDP activé/désactivé, NLA, limites de session, mode RD Licensing, groupe Remote Desktop Users, règles de pare-feu, sessions actives (`quser`) |
| Serveur RDWeb | Accessibilité du port 443, validité/expiration du certificat HTTPS, IIS + pool d'applications RDWeb (en local uniquement), service RD Gateway (en local uniquement) |
| Compte utilisateur (facultatif, `-Username`) | Activé/verrouillé/expiré, appartenance aux groupes, restrictions de postes d'ouverture de session, dernière connexion, âge du mot de passe |
| Journaux d'événements (facultatif, `-IncludeEventLogs`) | Security 4625 (échec d'ouverture de session RDP), 4740 (verrouillage), `TerminalServices-LocalSessionManager` 20/40 (échec de session/motif de déconnexion) |

**Paramètres**

| Paramètre | Description |
|-----------|-------------|
| `-RdpServer` | Nom d'hôte/IP du serveur RDP/Terminal Server. À omettre pour exécuter les vérifications locales |
| `-RdWebServer` | Nom d'hôte/IP du serveur RD Web Access |
| `-Username` | Vérifier ce qui bloque la connexion d'un compte précis (nécessite le module ActiveDirectory ou le repli ADSI) |
| `-LogPath` | Dossier du fichier journal de sortie (par défaut : `C:\Temp\`) |
| `-IncludeEventLogs` | Inclure l'analyse des journaux d'événements des `-Hours` dernières heures |
| `-Hours` | Nombre d'heures d'historique des journaux d'événements à analyser (par défaut : `24`) |

**Exemples**

```powershell
# Vérification complète — RDP + RDWeb + compte utilisateur
.\Test-RDSDiagnostics.ps1 -RdpServer rdp01.company.local -RdWebServer rdweb.company.local -Username jdoe -IncludeEventLogs

# Exécution locale sur l'hôte RDS, avec vérification des journaux d'événements
.\Test-RDSDiagnostics.ps1 -IncludeEventLogs -Hours 48
```

Les résultats sont écrits dans la console et dans un fichier journal horodaté dans `C:\Temp\`.

---

### New-OutlookBaselineGPO.ps1

Crée ou met à jour une GPO utilisateur (par défaut `U - Outlook Baseline`) avec une base de bonnes pratiques pour Outlook classique sur les hôtes de session RDS / AVD. La relancer ramène la GPO à la base ; les éléments de préférence existants pour les mêmes valeurs sont remplacés, pas dupliqués. Prend en charge `-WhatIf`.

| Type | Paramètre | Pourquoi |
|------|---------|-----|
| Stratégie | Cached Mode `Enable` = 1, `SyncWindowSetting` = `-SyncMonths` | Mode mis en cache avec un OST plus petit dans FSLogix |
| Stratégie | `CacheOthersMail` = 0, `DownloadSharedFolders` = 0, `DownloadPublicFolderFavorites` = 0 | Boîtes et dossiers partagés en ligne : mis à jour immédiatement, l'OST ne grossit pas |
| Stratégie | `NewOutlookMigrationUserSetting` = 0 | Pas de bascule automatique vers le nouvel Outlook |
| Préférence | Supprimer `ExcludeExplicitO365Endpoint` | Réservé à l'hybride ; fait contourner Microsoft 365 par Outlook |
| Préférence | `ExcludeScpLookup` = 1 (pas avec `-KeepScpLookup`) | Pas d'Exchange sur site : ignorer le SCP dans AD |
| Préférence | `ExcludeLastKnownGoodUrl` = 1 (supprimé avec `-NoLastKnownGoodFix`) | Ne pas réutiliser une URL AutoDiscover erronée en cache (panne Microsoft 12-13 nov. 2026) |
| Préférence | `HideNewOutlookToggle` = 1 | Masquer le bouton du nouvel Outlook |
| Préférence | Office `DisableHardwareAcceleration` = 1 (pas avec `-KeepHardwareAcceleration`) | Pas de GPU sur la plupart des hôtes de session |

À la fin, il liste les autres GPO qui définissent les mêmes valeurs, pour les délier ou les nettoyer.

**Paramètres**

| Paramètre | Description |
|-----------|-------------|
| `-GpoName` | Nom de la GPO. Par défaut `U - Outlook Baseline` |
| `-SyncMonths` | Fenêtre de synchronisation du mode mis en cache en mois (0 = tout). Par défaut 6 |
| `-LinkTo` | DN de l'OU à laquelle lier la GPO. Sans ce paramètre, la GPO n'est pas liée |
| `-KeepScpLookup` | Laisser la recherche SCP active (hybride, boîtes encore sur site) |
| `-NoLastKnownGoodFix` | Supprimer `ExcludeLastKnownGoodUrl` au lieu de le définir (quelques semaines après le rétablissement) |
| `-KeepHardwareAcceleration` | Laisser l'accélération matérielle d'Office active (hôtes avec GPU) |

**Exemples**

```powershell
.\New-OutlookBaselineGPO.ps1 -WhatIf
.\New-OutlookBaselineGPO.ps1 -LinkTo 'OU=Users,OU=Company,DC=contoso,DC=local'
.\New-OutlookBaselineGPO.ps1 -NoLastKnownGoodFix
```

**Remarques**

- Liez-la à l'OU des utilisateurs, ou à l'OU des hôtes de session avec le traitement en boucle activé.
- Les utilisateurs doivent se déconnecter puis se reconnecter (pas seulement fermer la session à distance) pour que les préférences s'appliquent avant le démarrage d'Outlook.
- Vérifiez les éléments de préférence dans GPMC après la première exécution : `Set-GPPrefRegistryValue` avec `-Action Delete` n'a pas encore été testé sur un domaine réel.

---

### Test-OutlookSharedMailboxes.ps1

Cherche pourquoi les boîtes aux lettres partagées ne se mettent plus à jour dans Outlook classique sur un hôte de session RDS / AVD. Lecture seule. À lancer sur l'hôte en tant qu'administrateur pendant que les utilisateurs sont connectés : il lit la ruche de registre de chaque utilisateur connecté et ses fichiers OST.

Par utilisateur : stratégie et préférence du mode Exchange mis en cache (`Enable`, `CacheOthersMail` = « Télécharger les dossiers partagés », `DownloadSharedFolders`, `SyncWindowSetting`), remplacements AutoDiscover, paramètres WAM/identité, nombre/taille/dernière écriture des OST et espace libre sur le volume de l'OST (conteneur FSLogix plein = Outlook arrête de synchroniser sans rien dire). Par hôte : build et canal Office, paramètres FSLogix ODFC, erreurs Outlook et FSLogix dans le journal. Se termine par des pistes.

**Paramètres**

| Paramètre | Description |
|-----------|-------------|
| `-Days` | Nombre de jours de journal analysés. Par défaut 7 |
| `-OutputPath` | Chemin du CSV. Par défaut `.\OutlookSharedMailboxes_<hôte>_<horodatage>.csv` |

**Exemples**

```powershell
.\Test-OutlookSharedMailboxes.ps1
Invoke-Command -ComputerName RDS01,RDS02 -FilePath .\Test-OutlookSharedMailboxes.ps1
```

**Remarques**

- Seuls les utilisateurs dont la ruche est chargée (connectés) sont vérifiés.
- La solution habituelle à « la boîte partagée ne se met plus à jour » en mode mis en cache : ne plus mettre en cache le courrier des autres via une GPO : Configuration utilisateur › Préférences › Registre, `HKCU\Software\Policies\Microsoft\Office\16.0\Outlook\Cached Mode`, `CacheOthersMail` (DWORD) = `0`. Les boîtes partagées fonctionnent alors en ligne ; redémarrer Outlook.
- Rien côté client ? Vérifiez FullAccess et le mappage automatique avec [`Test-MailboxPermissions.ps1`](../Exchange/readme.fr.md#test-mailboxpermissionsps1).

---

### Watch-RDSLive.ps1

Interroge les journaux d'événements Windows toutes les N secondes et diffuse les nouveaux événements dans la console + un fichier journal. À exécuter directement sur chaque serveur RDS/RDWeb.

**Événements surveillés**

| Source | Événements |
|--------|--------|
| `TerminalServices-LocalSessionManager` | Ouverture de session (21), reconnexion (22/25), fermeture de session (23), déconnexion (24), échec d'ouverture de session (20), motif de déconnexion (40) — codes de motif lisibles |
| Security | Échec d'ouverture de session RDP (4625, type 10), verrouillage de compte (4740) |
| `TerminalServices-Licensing` | Événements de licence accordée/refusée/avertissement |
| System | Fournisseur `TermServLicensing` (période de grâce, erreurs du serveur de licences) |

Affiche une ligne de pulsation (heartbeat) à chaque interrogation, avec le nombre de sessions actives.

**Paramètres**

| Paramètre | Description |
|-----------|-------------|
| `-IntervalSeconds` | Intervalle d'interrogation en secondes (par défaut : `20`) |
| `-LogPath` | Dossier du fichier journal de sortie (par défaut : `C:\Temp\`) |
| `-NoLogFile` | Sortie console uniquement, sans fichier journal |

**Exemples**

```powershell
# Exécuter sur le serveur RDS
.\Watch-RDSLive.ps1

# Interrogation plus rapide, sans fichier journal
.\Watch-RDSLive.ps1 -IntervalSeconds 10 -NoLogFile
```

> Appuyez sur `Ctrl+C` pour arrêter. Exécutez en tant qu'Administrateur pour accéder au journal Security.

---

### Get-FSlogix-errors.ps1

Rassemble, en une seule exécution, tout ce qu'il faut pour comprendre pourquoi un profil
FSLogix ne se monte pas sur un hôte de session AVD — erreurs de montage, VHDX verrouillé,
problème SMB/Azure Files ou erreurs de disque. Lecture seule : il collecte et rend compte, il ne répare rien.

**Ce qu'il collecte**

| Domaine | Détails |
|------|---------|
| Système | Nom d'hôte, build de l'OS, uptime |
| FSLogix | Version installée, la configuration complète `Profiles`/`Containers` et l'état du service |
| Conteneurs | Fichiers VHD(X) attachés, le registre des sessions FSLogix et les chemins de profil issus de `ProfileList` |
| Stockage | Connexions SMB vers Azure Files, et si le partage VHD est seulement joignable |
| Événements | Événements FSLogix des `-Days` derniers jours, comparés aux motifs d'échec critiques connus, plus les erreurs de disque/NTFS et les événements du User Profile Service |
| Restes | Profils locaux sous `C:\Users` et fichiers journaux FSLogix |

**Paramètres**

| Paramètre | Description |
|-----------|-------------|
| `-User` | Produire en plus une section filtrée sur un seul utilisateur — le compte dont le profil échoue |
| `-Days` | Nombre de jours d'historique d'événements à analyser (par défaut : `7`) |
| `-OutputPath` | Dossier de la transcription (par défaut : `%SystemDrive%\Temp\FSLogixDiag`) |

**Exemples**

```powershell
# Tout ce qui concerne la dernière semaine
.\Get-FSlogix-errors.ps1

# Un seul utilisateur, deux semaines en arrière, rapport ailleurs
.\Get-FSlogix-errors.ps1 -User jdoe -Days 14 -OutputPath C:\Temp
```

> Exécutez-le dans une session élevée **sur l'hôte de session lui-même** — les données de
> conteneur, SMB et événements n'existent que là. L'ensemble de l'exécution est écrit dans
> `FSLogixDiag_<host>_<timestamp>.log` dans le dossier de sortie ; c'est ce fichier qu'il
> faut joindre à un ticket.

---

### Invoke-FSLogixShrink.ps1

Récupère l'espace que les conteneurs de profil et ODFC FSLogix conservent après la
suppression de données à l'intérieur : un VHDX dynamique grandit mais ne rétrécit jamais
de lui-même. C'est une enveloppe autour de
[Invoke-FslShrinkDisk](https://github.com/FSLogix/Invoke-FslShrinkDisk), le script de
réduction de l'équipe FSLogix elle-même — toujours le meilleur outil pour cela ; les forks
et alternatives sur GitHub font la même chose avec moins de garanties.

**Ce qu'il fait**

| Étape | Détails |
|-------|---------|
| Téléchargement | Récupère Invoke-FslShrinkDisk à un **commit épinglé** dans `C:\Scripts\Invoke-FslShrinkDisk`, le débloque et vérifie le SHA-256 du script. Une version modifiée en amont n'est jamais exécutée sans être vue ; une copie locale altérée est refusée |
| Rapport | Chaque `.vhd`/`.vhdx` du partage, du plus grand au plus petit, avec dossier, taille et dernière écriture, et le total |
| Réduction | Exécute Invoke-FslShrinkDisk de façon récursive, puis résume son journal CSV : disques réduits, Go récupérés, et les disques qui n'ont pas pu être traités |
| `-CheckHost` | Sur un hôte de session : la **compaction intégrée de FSLogix à la déconnexion** peut-elle s'exécuter ? Version de FSLogix (2210 / 2.9.8361 ou ultérieure), `VHDCompactDisk`, le service Optimiser les lecteurs (`defragsvc` non désactivé) et disques dynamiques |

**Paramètres**

| Paramètre | Description |
|-----------|-------------|
| `-Path` | Le partage contenant les conteneurs, par ex. `\\<storageaccount>.file.core.windows.net\<share>\Profiles`. Parcouru récursivement |
| `-ReportOnly` | Lister uniquement les disques et leur taille ; ne rien réduire |
| `-IgnoreLessThanGB` | Ignorer les disques plus petits que cette valeur (défaut : `5`) |
| `-RatioFreeSpace` | Ne réduire qu'un disque ayant au moins cette fraction d'espace libre à l'intérieur (défaut : `0.1` = 10 %) |
| `-ThrottleLimit` | Disques traités simultanément (défaut : `4` ; au plus deux fois le nombre de cœurs) |
| `-LogFilePath` | Journal CSV (défaut : `C:\Temp\FslShrink_<timestamp>.csv`) ; le dossier est créé s'il manque |
| `-ToolPath` | Emplacement d'Invoke-FslShrinkDisk (défaut : `C:\Scripts\Invoke-FslShrinkDisk`) |
| `-Force` | Télécharger à nouveau Invoke-FslShrinkDisk |
| `-CheckHost` | Vérifier plutôt la compaction propre de FSLogix sur cet hôte ; pas besoin de `-Path` |

**Exemples**

```powershell
# D'abord regarder : chaque conteneur du partage, du plus grand au plus petit
.\Invoke-FSLogixShrink.ps1 -Path \\sa.file.core.windows.net\profiles\Profiles -ReportOnly

# Réduire tout ce qui fait 5 Go ou plus avec au moins 10 % libre à l'intérieur
.\Invoke-FSLogixShrink.ps1 -Path \\sa.file.core.windows.net\profiles\Profiles

# FSLogix compacte-t-il lui-même les disques sur cet hôte ?
.\Invoke-FSLogixShrink.ps1 -CheckHost
```

**Remarques**

- FSLogix 2210 et ultérieur compacte lui-même un conteneur à chaque déconnexion, si le
  disque dépasse 1 Go et qu'au moins 20 % peuvent être gagnés ([Microsoft Learn](https://learn.microsoft.com/en-us/fslogix/concepts-vhd-disk-compaction)).
  Lancez d'abord `-CheckHost` : s'il réussit, une réduction manuelle ne fait que rattraper
  les disques des utilisateurs qui se déconnectent rarement, ou sous le seuil de 20 %.
- Un disque attaché — l'utilisateur est connecté — ne peut pas être réduit ; il apparaît
  dans le résumé comme non traité et l'exécution se termine avec le code 1. Lancez-le en
  dehors des heures de bureau ou avec les hôtes vidés.
- À exécuter en mode élevé (chaque disque est monté), avec accès au partage : sur Azure
  Files via Kerberos ou la clé du compte de stockage. Hyper-V n'est pas nécessaire.
- Pour passer à une version plus récente d'Invoke-FslShrinkDisk : mettez le nouveau commit
  et le SHA-256 de son `Invoke-FslShrinkDisk.ps1` dans `$ToolCommit` / `$ToolHash` en haut
  du script, après avoir lu le diff.

---

### Update-SessionHostImage.ps1

Teams, le nouvel Outlook et Copilot sont des applications MSIX, et sur un hôte AVD mutualisé
avec FSLogix elles cassent toujours de la même façon : l'application d'un utilisateur se met
à jour sur l'hôte A, FSLogix enregistre cette version exacte dans le profil à la
déconnexion, et à la connexion suivante sur l'hôte B — qui n'a pas cette version —
l'inscription échoue avec `0x80070490`. FSLogix 2210 HF4 (Teams) et 25.06 (Outlook)
inscrivent par famille de packages, mais ce script laisse volontairement FSLogix tel quel.
Il maintient chaque hôte à la build la plus récente des applications et de tout ce dont
elles ont besoin, identique sur chaque hôte.

**Ce qu'il vérifie**

| Étape | Détails |
|------|---------|
| Windows | Édition (Enterprise multisession), build, redémarrage en attente |
| FSLogix | Build et `InstallAppxPackages` — lecture seule |
| Mises à jour | Le nouvel Outlook se met à jour **chaque semaine depuis le CDN Office**, pas via le Store, et n'a aucun réglage pour l'en empêcher : sous FSLogix 25.06, le remède est d'exécuter ce script chaque semaine sur chaque hôte. Teams : sous 2210 HF4, sa mise à jour automatique est désactivée (`disableAutoUpdate = 1`) et chaque exécution le met à jour de façon centralisée ; avec un FSLogix plus récent, il peut se mettre à jour lui-même. Le réglage du Store est affiché, pas modifié. Les stratégies Edge Update qui bloquent WebView2 ou Edge sont signalées |
| WebView2 | Le runtime Evergreen utilisé par les trois applications, comparé à la build Edge Stable actuelle (`edgeupdates.microsoft.com`) |
| Applications | Teams, le nouvel Outlook, l'application Microsoft 365 Copilot et l'application Copilot unifiée : build provisionnée, et utilisateurs qui ont une build plus récente que celle de l'image |
| Frameworks | Chaque `PackageDependency` des manifestes de ces applications (VCLibs, UI.Xaml, WindowsAppRuntime, …) doit être présent sur la machine à la `MinVersion` demandée — souvent trop ancien sur une image de 2024 |
| Teams sur AVD | `IsWVDEnvironment`, une build Teams assez récente pour SlimCore (`24193.1805.3040.8975`), le complément Teams Meeting, et le redirecteur WebRTC : plus pris en charge depuis le **1er octobre 2026**, cesse de fonctionner le **1er avril 2027**, conservé uniquement comme solution de repli pour les postes qui ne gèrent pas encore SlimCore |
| Office | Shared Computer Activation (obligatoire en multisession) et le canal de mise à jour |
| Connexion | `Microsoft.AAD.BrokerPlugin` présent, et aucune exclusion de `AppData\Local\Packages` ou des dossiers des applications dans le `redirections.xml` de FSLogix |
| Capture | Avec `-ForCapture` : les packages installés pour un utilisateur mais non provisionnés (Sysprep s'arrête dessus) et un redémarrage en attente font échouer la vérification |

**Ce qu'il met à jour** (chaque exécution sans `-CheckOnly`, avec ou sans constat, dans cet
ordre) : le réglage de mise à jour automatique de Teams là où FSLogix l'exige, Shared Computer
Activation, WebView2 (programme d'installation Evergreen Standalone, signature vérifiée),
puis les applications vers leur build la plus récente via les scripts existants —
[`Repair-AppxPackageStore.ps1`](../Device/readme.fr.md#repair-appxpackagestoreps1)
`-Name teams,outlook -Latest -Provision -RemoveOld` et `-Name copilot -Provision`, et
[`Update-TeamsClient.ps1`](../Device/readme.fr.md#update-teamsclientps1) `-AvdOptimizations`
(Teams le plus récent, complément de réunion, IsWVDEnvironment, redirecteur WebRTC). Ils ne
modifient que ce qui est en retard. Tout est relu ensuite.

Le nouvel Outlook le plus récent : Microsoft ne publie pas de flux de versions, donc `-Latest`
prend la build la plus récente vers laquelle les utilisateurs de l'hôte se sont déjà mis à
jour (sinon le programme d'installation de Microsoft). Dans un pool, chaque hôte provisionne
alors ce que le dernier utilisateur a reçu — exactement la build que FSLogix demandera aux
autres hôtes.

**Paramètres**

| Paramètre | Description |
|-----------|-------------|
| `-CheckOnly` | Rapport uniquement, rien n'est modifié. Le code de sortie `2` signifie qu'il reste du travail |
| `-ForCapture` | La machine est la VM d'image sur le point d'être sysprepée : échoue aussi sur un redémarrage en attente et sur les packages par utilisateur non provisionnés |
| `-SkipApps` | Ne pas appeler Repair-AppxPackageStore / Update-TeamsClient ; seulement les stratégies, Shared Computer Activation et WebView2 |
| `-ComputerName` | Hôtes de session sur lesquels s'exécuter via PowerShell remoting ; se termine par un tableau pour tout le pool et nomme chaque colonne qui diffère entre les hôtes |
| `-Credential` | Identifiants pour `-ComputerName` |
| `-WorkingDir` | Dossier des téléchargements — WebView2 et, s'ils ne sont pas à côté de ce script, les deux scripts auxiliaires (par défaut : `C:\IT\SessionHostImage`) |
| `-LogPath` | Dossier de la transcription d'une exécution qui modifie quelque chose (par défaut : `C:\Temp`) |

**Exemples**

```powershell
# De quoi cet hôte ou cette image a-t-il besoin ? Ne modifie rien.
.\Update-SessionHostImage.ps1 -CheckOnly

# Les trois hôtes de session côte à côte, en lecture seule
.\Update-SessionHostImage.ps1 -ComputerName avd-0,avd-1,avd-2 -CheckOnly

# Préparer la VM d'image, puis vérifier qu'elle est prête pour la capture
.\Update-SessionHostImage.ps1 -Confirm:$false
.\Update-SessionHostImage.ps1 -CheckOnly -ForCapture

# Mettre les trois hôtes au même niveau (les passer d'abord en mode drainage)
.\Update-SessionHostImage.ps1 -ComputerName avd-0,avd-1,avd-2 -Confirm:$false
```

**Remarques**

- Le script ne redémarre jamais la machine, pas plus que les scripts et programmes
  d'installation qu'il appelle (chaque msiexec s'exécute avec `/norestart`). Un redémarrage
  en attente est signalé et vous est laissé.
- À exécuter en mode élevé ou en tant que System. Le script se relance dans Windows
  PowerShell 64 bits, dont les cmdlets AppX ont besoin.
- Exécutez-le **chaque semaine** sur tous les hôtes en même temps (une tâche planifiée en
  tant que System convient), et après chaque mise à jour Windows : Outlook change chaque
  semaine, et chaque hôte doit suivre.
- SlimCore nécessite aussi le côté locataire : la stratégie Teams VDI `VDI2Optimization`
  activée, et Windows App 2.0.352.0 ou plus récent sur les postes. Aucun des deux ne se
  vérifie depuis l'hôte ; `Update-TeamsClient.ps1 -CheckOnly` lit les événements Teams VDI
  de l'hôte de session, qui montrent si les utilisateurs sont réellement sur SlimCore.
- Les deux scripts qu'il appelle viennent du dépôt quand il s'exécute depuis celui-ci, ou du
  dossier où `-ComputerName` les copie. Exécuté seul — uniquement ce fichier sur la VM d'image —
  il les télécharge depuis GitHub à un **commit épinglé** de `main` et ne les exécute que si
  leur SHA-256 correspond, comme [`Invoke-FSLogixShrink.ps1`](#invoke-fslogixshrinkps1) le fait pour
  Invoke-FslShrinkDisk. Pour monter de version : mettez le nouveau commit et les empreintes
  des deux fichiers dans `$HelperCommit` / `$HelperHashes` en haut du script, après avoir lu le diff.
- `-ComputerName` copie ce script et les deux qu'il appelle dans
  `C:\IT\SessionHostImage` sur chaque hôte.

---

### Watch-M365Apps.ps1

Un watchdog pour le nouveau Teams, le nouvel Outlook, Copilot, l'Outil Capture d'écran (Snipping Tool) et Photos sur un hôte de session. Il
s'exécute en tâche planifiée sous System et utilise **notre propre compte** — par défaut
`itceadmin` — comme canari : si une application ne démarre pas pour lui, elle ne démarrera
pas non plus pour un client. Il vérifie aussi chaque autre utilisateur connecté et chaque application qu'un
utilisateur n'a pas pu ouvrir, répare cela sur l'hôte et dans la session de cet
utilisateur avant qu'il n'appelle, et le signale à un webhook n8n — en nommant
l'utilisateur de chaque constat et de chaque réparation.

> Version service desk pour IT Glue (en néerlandais, par niveau de support — que faire quand un utilisateur appelle, comment lire les cartes Teams) : [Watch-M365Apps-ITGlue.md](Watch-M365Apps-ITGlue.md), ou la page mise en forme [Watch-M365Apps-ITGlue.html](Watch-M365Apps-ITGlue.html) à coller.

**À chaque exécution**

| Étape | Ce qui se passe |
|-------|-----------------|
| 0. Plantages | Chaque plantage (Application Error `1000`) et chaque blocage terminé par une fermeture (Application Hang `1002`) des applications surveillées depuis l'exécution précédente, depuis le journal Application — pour **chaque utilisateur de l'hôte**, clients compris — regroupés par application, module et code d'exception. Signalés, pas réparés : l'application d'un client n'est jamais relancée à sa place |
| 1. Hôte | Teams, le nouvel Outlook, l'Outil Capture d'écran (`Microsoft.ScreenSketch`) et Photos (`Microsoft.Windows.Photos`, l'application par défaut des `.jpg` — aussi pour une photo jointe à un mail) sont provisionnés pour tous les utilisateurs ; Copilot est uniquement la **nouvelle application Microsoft Copilot unifiée** (`copilotapp.exe`, installée pour toute la machine par Edge Update) — l'ancienne application Microsoft 365 Copilot (`MicrosoftOfficeHub`) ne compte plus. Son `copilotapp.exe` doit être sur le disque et un raccourci du menu Démarrer pour tous les utilisateurs doit pointer vers lui ; un raccourci manquant est créé, une application manquante installée par la réparation de l'hôte (`Repair-AppxPackageStore.ps1 -Name copilot -Provision`, via Edge Update) |
| 1a. Mise à jour | Toutes les `-UpdateHours` (par défaut 6) : les **dernières** versions de Teams et du nouvel Outlook sont provisionnées sur l'hôte — [`Repair-AppxPackageStore.ps1`](../Device/readme.fr.md#repair-appxpackagestoreps1) `-Latest -Provision` (Teams via le service de configuration de Microsoft, Outlook la build la plus récente vue sur cet hôte ou dans un profil ; uniquement plus récente, signature vérifiée, pas de `-RemoveOld`) — et Edge Update est invité à vérifier maintenant l'application Copilot unifiée. À chaque exécution : si **notre propre compte** a une build plus ancienne que celle provisionnée sur l'hôte, et que l'application n'est pas ouverte, elle est réinscrite dans notre session depuis le package principal provisionné - sans être lancée pour cela, et une application ouverte n'est **jamais fermée** pour une mise à jour : elle est mise à jour lors d'une exécution où elle est fermée — une build qui ne fonctionne pas est trouvée par nous, pas par un client à sa prochaine connexion. **Les clients ne sont pas mis à jour à cette étape** : Windows leur donne la nouvelle build à leur prochaine connexion (une build de Photos ou de l'Outil Capture d'écran plus ancienne que celle provisionnée sur l'hôte est l'exception, voir 2b et 3). Une nouvelle build sur l'hôte — par cette étape ou d'elle-même — est signalée une fois (`updated`, avec l'ancienne et la nouvelle version). L'Outil Capture d'écran et Photos ne sont pas mis à jour par cette étape : le Store les maintient à jour, et il n'existe ni flux ni programme d'installation pour provisionner une build plus récente |
| 2. Comptes | Pour chaque compte surveillé connecté à cet hôte : le package est inscrit pour cet utilisateur, ses fichiers sont présents et son état est `Ok` — pour Copilot son package d'identité, si l'hôte en a un (ses fichiers sont communs à la machine). Une application qui ne tourne pas n'est **lancée que s'il a essayé de l'ouvrir lui-même** dans les 30 dernières minutes et que Windows a refusé — comme pour un client : réparée, puis ouverte pour lui (`shell:AppsFolder\<AUMID>`, via une tâche ponctuelle dans la session de cet utilisateur), toujours en cours 15 secondes plus tard, et laissée ouverte. Sinon elle a été fermée ou n'est pas utilisée et **reste fermée**, après une mise à jour ou une réparation aussi : le compte peut être la session de travail de quelqu'un |
| 2b. Utilisateurs | Chaque autre utilisateur connecté (clients), une fois connecté depuis 10 minutes : la même vérification d'inscription, **sans rien lancer**. Plus chaque tentative depuis l'exécution précédente, par n'importe quel utilisateur, d'ouvrir l'une des applications que Windows a refusée (TWinUI `5961`), et chaque inscription échouée de leurs packages (AppXDeploymentServer `401`/`404` ; « fermez d'abord l'application » et « déjà installé » sont exclus), avec l'utilisateur concerné. Un échec écrit à la fois `401` (le `0x80073CF9` générique) et `404` (souvent la cause, par ex. `0x80070490`) : il compte une fois, sous la cause. Chaque constat indique la build demandée. Un échec avec `0x80070490` pour une build de Teams ou d'Outlook **plus récente que celle provisionnée sur cet hôte**, dont les fichiers ne sont pas ici, est dû à l'hôte : les utilisateurs arrivent avec une build que cet hôte n'a jamais reçue. Cela ajoute un constat d'hôte *BuildMissing*, afin que la réparation de l'hôte provisionne cette build immédiatement — sans attendre `-RepairCooldownHours`, mais une fois par build. Un échec journalisé par la réinscription du watchdog lui-même (de 10 secondes avant à 3 minutes après) n'est pas compté à nouveau Pour Photos et l'Outil Capture d'écran, pour chaque utilisateur, le nôtre compris : une build **plus ancienne que celle provisionnée sur l'hôte** est un constat (`OldBuild`) — tant qu'un utilisateur la garde, chaque inscription de la build provisionnée échoue pour tous les utilisateurs connectés (`0x80073CF9` avec `0x80070490`). |
| 2c. Annonce | Un nouveau problème : [`Get-M365AppsLog.ps1`](#get-m365appslogps1) collecte les preuves pour les utilisateurs et applications concernés dans `Diag\` (un zip, conservé 14 jours) tant que c'est encore cassé, et un signalement `repairing` part vers n8n en nommant chaque utilisateur — avant que quoi que ce soit ne change. Le même problème n'est ni réannoncé ni recollecté dans le délai `-RenotifyHours` |
| 3. Réparation | Le problème d'**un seul client est réparé dans sa session uniquement** ; l'hôte n'est pas touché. L'hôte n'est réparé pour une application que lorsque cela dépasse cet utilisateur — l'hôte lui-même, **notre propre compte** (`itceadmin` est le test pour tout l'hôte), ou la même application chez deux clients ou plus — sans rien lancer pour personne : [`Repair-AppxPackageStore.ps1`](../Device/readme.fr.md#repair-appxpackagestoreps1) `-Provision` (installeurs Microsoft, signature vérifiée), au plus une fois par `-RepairCooldownHours`. Ensuite **par utilisateur, dans sa propre session** : le package est réinscrit par nom de famille (`Add-AppxPackage -RegisterByFamilyName`) via une tâche ponctuelle qui lance une console sans fenêtre, pour que rien n'apparaisse. Pour un client seulement si l'application ne tourne pas chez lui à ce moment, au plus une fois par `-RepairCooldownHours` par utilisateur et application, et jamais de réinitialisation. Dans notre propre compte, une application qui ne démarre pas est réinitialisée (`Reset-AppxPackage`) — elle aussi au plus une fois par `-RepairCooldownHours`, sinon chaque démarrage raté déclencherait l'exécution suivante 30 secondes plus tard et une nouvelle réinitialisation. Un utilisateur qui a tenté **lui-même** d'ouvrir l'application (TWinUI `5961`) dans les 30 dernières minutes la voit **ouverte pour lui** dans sa session une fois réinscrite — elle doit démarrer et rester ouverte, sinon le problème reste ouvert. Une tentative dans les 2 premières minutes après la connexion est le démarrage automatique de l'application et ne compte pas, et rien d'autre n'est jamais lancé pour un client (`-NoUserLaunch` désactive cela). L'**Outil Capture d'écran** et **Photos** n'ont pas de programme d'installation (winget ne les propose que depuis la source `msstore`, dont le téléchargement exige un administrateur Entra) : quand l'hôte n'en provisionne pas un, il est provisionné à nouveau depuis la build signée par Microsoft déjà présente sur l'hôte — dans `WindowsApps`, parce qu'un utilisateur l'a encore inscrit — avec `Add-AppxProvisionedPackage -Online -FolderPath` (d'abord le bundle, puis le paquet principal), après qu'un marqueur `Deprovisioned` a été sauvegardé en `.reg` dans `Repair\` et supprimé ; la liste des paquets provisionnés est relue. Si plus aucun utilisateur ne l'a, il n'y a rien à provisionner : installez-le une fois depuis le Store et l'exécution suivante le provisionne Un `OldBuild` est traité en premier : le package principal provisionné est inscrit depuis son propre manifeste dans sa session, uniquement quand l'application est fermée (rien n'est fermé pour cela), une fois par `-RepairCooldownHours` avec son propre délai. Une inscription échouée (`RegisterFailed`) après laquelle l'utilisateur est inscrit et Ok sur la build actuelle n'est plus réparée - rien à faire. Une réparation ignorée à cause du délai s'affiche désormais aussi à l'écran. |
| 4. Relecture | Étapes 1, 2 et la vérification d'inscription de 2b à nouveau ; le problème d'un utilisateur compte comme réparé quand le package est ensuite inscrit et `Ok` pour lui (ou que l'application tourne chez lui) |
| 5. Signalement | Un POST JSON vers le webhook quand quelque chose ne va pas, a été réparé, est rentré dans l'ordre de lui-même, ou a planté au moins `-CrashThreshold` fois — pas à chaque exécution saine. Un problème qui persiste est signalé à nouveau après `-RenotifyHours`. **Chaque signalement contient `users` : chaque utilisateur connecté** — les nôtres et les clients, y compris dans leurs 10 premières minutes — avec par application la build de leur package (son état s'il n'est pas `Ok`, *files gone*, *not registered*) et si elle tourne dans leur session, lu avant la réparation et à nouveau après — à partir des mêmes lectures que la vérification, donc il n'ajoute du temps que pour les utilisateurs dans leurs 10 premières minutes (`Get-AppxPackage -User` prend des secondes par appel). Le même tableau figure dans le journal à chaque exécution, afin de confronter une plainte à ce que l'hôte montrait pour cet utilisateur |

Rien n'est fermé ni supprimé pour un client, et l'application d'un client n'est jamais
réinitialisée : pas de `-RemoveOld`, `-Latest` uniquement pour l'hôte à l'étape 1a, aucun processus de client arrêté.
Chaque rapport indique, par constat, l'utilisateur (`Account`, avec `Customer` à true pour
un client) et, sous `before`, si cela a été réparé pour lui (`Fixed`) ; la carte Teams
affiche *hersteld bij deze gebruiker* à côté de chacun.

**Paramètres**

| Paramètre | Description |
|-----------|-------------|
| `-Account` | Comptes de test — nom d'utilisateur, UPN ou `DOMAINE\utilisateur` (par défaut : `itceadmin` ; avec plusieurs comptes, chacun est testé, p. ex. `itceadmin,itce.user`) |
| `-App` | `Teams`, `Outlook`, `Copilot`, `SnippingTool`, `Photos` (par défaut : les cinq). Un watchdog installé garde la liste de son `config.json` : réinstallez-le (ou passez `-App`) pour surveiller une application ajoutée plus tard |
| `-User` | **À notre demande, maintenant, pour ces utilisateurs seulement** (nom d'utilisateur, UPN ou `DOMAINE\utilisateur` — comparé sur le SID que Windows trouve pour ce nom, sinon sur le nom d'utilisateur, avec ou sans le ` (81E1E8C7)` que Windows peut y ajouter dans une session ; `quser` tronque un tel nom) et `-App` : chaque application qui ne tourne pas chez eux est réinscrite dans leur session par nom de famille (pas de réinitialisation, rien de fermé), **ouverte pour eux**, et doit encore tourner 15 secondes plus tard — sinon, le plantage ou l'ouverture refusée de ce moment est indiqué. Pas de délai de 10 minutes, pas de `-RepairCooldownHours`. Affiche toutes leurs applications avant et après, signale à n8n (`repaired` / `repair-failed`, problème `OnRequest`) et journalise dans `Logs\Watch-M365Apps_User_<date>.log`. Uniquement pour un utilisateur connecté sur cet hôte ; avec `-NoRepair` seulement l'état avant |
| `-WebhookUrl` | Webhook n8n (URL de production) auquel le rapport est envoyé en POST. Sans lui, l'exécution ne fait que journaliser |
| `-WebhookToken` | Envoyé dans l'en-tête `X-Watchdog-Token` ; à faire correspondre avec Header Auth sur le nœud Webhook de n8n |
| `-IntervalMinutes` | Fréquence d'exécution de la tâche (par défaut : `30`). En plus, la tâche s'exécute **12 minutes après chaque connexion** (les 10 minutes pendant lesquelles une connexion récente est laissée tranquille, plus le démarrage de son `explorer.exe`), **30 secondes après** qu'une des applications a refusé de s'ouvrir (TWinUI `5961`), a planté ou s'est figée (Application Error `1000`, Application Hang `1002`), et **2 minutes après** une inscription de package échouée (AppXDeploymentServer `401`/`404`) — ainsi un utilisateur est aidé en quelques minutes, pas à l'intervalle suivant. Un déclencheur pendant une exécution en cours est ignoré ; ses événements sont lus par l'exécution suivante. Un hôte installé auparavant reçoit ces déclencheurs en relançant `-Install` |
| `-RepairCooldownHours` | Délai minimal entre deux réparations de l'hôte, et entre deux réparations de la même application pour le même utilisateur — notre propre compte compris — pour qu'un problème qu'il ne sait pas résoudre ne soit pas retenté à chaque exécution (par défaut : `4`) |
| `-RenotifyHours` | Signaler à nouveau un problème inchangé après ce nombre d'heures (par défaut : `12`) |
| `-UpdateHours` | Fréquence à laquelle les dernières versions de Teams / Outlook sont provisionnées et Edge Update vérifie Copilot (par défaut : `6` ; `0` désactive la mise à jour, y compris pour notre propre compte ; avec `-NoRepair` rien n'est mis à jour non plus) |
| `-CrashThreshold` | Signaler les plantages et blocages d'une application dès qu'il y en a autant depuis l'exécution précédente (par défaut : `1`, chaque plantage ; `0` désactive le signalement des plantages) |
| `-NoRepair` | Tester et signaler uniquement, ne rien modifier |
| `-NoUserRepair` | Réparer l'hôte et notre propre compte, mais ne jamais rien exécuter dans la session d'un client — leurs problèmes sont toujours signalés, avec leur nom |
| `-SkipLaunchTest` | Ne pas lancer une application qui ne tourne pas ; vérifier seulement son inscription |
| `-NoUserLaunch` | Après la réparation d'une application qu'un utilisateur n'a pas pu ouvrir, ne pas l'ouvrir pour lui |
| `-NoDiagnostics` | Ne pas lancer `Get-M365AppsLog.ps1` avant une réparation |
| `-Install` | Copier le watchdog dans `-WorkingDir` et inscrire la tâche **M365 App Watchdog**, avec les autres paramètres comme réglages |
| `-Uninstall` | Supprimer la tâche et `-WorkingDir` |
| `-TestNotification` | Envoyer un message de test au webhook et s'arrêter |
| `-WorkingDir` | Watchdog, réglages, état et journaux (par défaut : `C:\IT\AppWatchdog`) |

**Exemples**

```powershell
# Une exécution maintenant dans cette console, signalement uniquement
.\Watch-M365Apps.ps1 -NoRepair

# Kris dit que Copilot ne s'ouvre pas : le réinscrire dans sa session et l'ouvrir pour lui
& 'C:\IT\AppWatchdog\Watch-M365Apps.ps1' -User kris -App Copilot

# Installer sur un hôte de session, avec signalement vers n8n
.\Watch-M365Apps.ps1 -Install -WebhookUrl 'https://n8n.example.com/webhook/m365-apps' -WebhookToken '<token>' -Confirm:$false

# Tester le webhook de bout en bout avec les réglages installés
.\Watch-M365Apps.ps1 -TestNotification

# Le retirer
.\Watch-M365Apps.ps1 -Uninstall -Confirm:$false
```

**Ce que reçoit n8n**

```json
{
  "source": "Watch-M365Apps",
  "event": "repaired",
  "host": "AVD-0",
  "time": "2026-10-09T14:30:02.1234567+02:00",
  "summary": "AVD-0: 1 problem(s) found and repaired - itceadmin Outlook NotRegistered",
  "accounts": ["itceadmin"],
  "findings": [],
  "before": [{ "Account": "itceadmin", "App": "Outlook", "Problem": "NotRegistered", "Detail": "not registered for this user" }],
  "actions": ["itceadmin Outlook: re-registered as the user - result 0"],
  "crashes": [{ "App": "Teams", "Kind": "Crash", "Count": 2, "Last": "2026-10-09T14:12:40.0000000+02:00", "Exe": "ms-teams.exe", "Version": "26260.1704.5188.5238", "Module": "msedgewebview2.dll", "Code": "0xc0000005" }],
  "log": "C:\\IT\\AppWatchdog\\Logs\\Watch-M365Apps_20261009.log",
  "diagnostics": "C:\\IT\\AppWatchdog\\Diag\\M365AppsLog_AVD-0_20261009-1430.zip",
  "users": [{ "Account": "AIRPORTS\\jansen", "Customer": true, "Session": 4, "Since": "09-10 08:02", "Teams": "26260.1701.5139.3736, running", "Outlook": "1.2026.929.200, not running", "Copilot": "155.0.4283.45, not running" }]
}
```

`event` vaut `repairing` (trouvé, en cours de réparation — envoyé avant la réparation, avec `diagnostics`), `repaired`, `repair-failed`, `failing` (avec `-NoRepair`), `crashed`
(uniquement des plantages lors de cette exécution), `recovered`, `error` (l'exécution
elle-même a échoué) ou `test` ; `crashes` accompagne chacun d'eux. `Problem` vaut `NotProvisioned` (hôte),
`NotRegistered`, `Broken` (fichiers disparus ou état différent de `Ok`) ou `WontStart` (notre compte),
`WontOpen` (Windows a refusé de l'ouvrir pour un utilisateur) ou `RegisterFailed`.
Dans n8n : un nœud **Webhook** (POST, Header Auth sur `X-Watchdog-Token`), puis un
aiguillage sur `{{$json.body.event}}` vers Teams, un e-mail ou un ticket.

**Installer ou mettre à jour depuis un checkout**

[`Install-M365AppsWatchdog.ps1`](#install-m365appswatchdogps1) installe ce checkout sur un hôte ou tout le pool via remoting et conserve le `config.json` et l'intervalle de chaque hôte - `-Install` lui-même écrirait une config avec uniquement les paramètres qu'il a reçus.

**Installer depuis GitHub**

Un hôte de session n'a pas besoin d'une copie du dépôt : téléchargez ce seul fichier et
lancez `-Install`. Le script auxiliaire suit tout seul — `-Install` récupère
`Repair-AppxPackageStore.ps1` sur GitHub au commit épinglé et vérifie son SHA-256. Le
téléchargement ci-dessous est épinglé de la même façon, sur un commit et une empreinte,
parce que ce qu'il installe s'exécute en tant que System. À lancer dans un PowerShell élevé
sur l'hôte :

```powershell
# Watch-M365Apps.ps1 à un commit fixe - mettre les deux lignes à jour ensemble
$commit = 'b5e968877b1e8a7e62f5f42b37a34ef90e044e03'
$sha256 = '392493E3517892448404F4D0F7172BA210E6ED2F6E64B76D20942CD6A0A317D2'
$file   = Join-Path $env:TEMP 'Watch-M365Apps.ps1'
[Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
Invoke-WebRequest "https://raw.githubusercontent.com/sjkanon/M365-Scripts/$commit/scripts/RDS/Watch-M365Apps.ps1" -OutFile $file -UseBasicParsing
if ((Get-FileHash $file -Algorithm SHA256).Hash -ne $sha256) { Remove-Item $file; throw 'Le SHA-256 ne correspond pas - non exécuté' }
# ensuite, comme dans les exemples : d'abord -NoRepair pour regarder, puis installer
& $file -Install -WebhookUrl '<n8n webhook URL>' -WebhookToken '<token>' -Confirm:$false
```

Sur plusieurs hôtes à la fois, depuis votre propre poste via PowerShell remoting :

```powershell
# Le même téléchargement sur chaque hôte, en parallèle
Invoke-Command -ComputerName avd-0, avd-1, avd-2 -ScriptBlock {
    $commit = '56a3025149d54e702d1d1eacc92f8ba807fb4240'
    $sha256 = 'CC89EE2A92874111501FB47C15E1B3611045BFA149242028F5CBF1B9E6A66FFF'
    $file   = Join-Path $env:TEMP 'Watch-M365Apps.ps1'
    [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
    Invoke-WebRequest "https://raw.githubusercontent.com/sjkanon/M365-Scripts/$commit/scripts/RDS/Watch-M365Apps.ps1" -OutFile $file -UseBasicParsing
    if ((Get-FileHash $file -Algorithm SHA256).Hash -ne $sha256) { Remove-Item $file; throw "SHA-256 mismatch on $env:COMPUTERNAME" }
    & $file -Install -WebhookUrl '<n8n webhook URL>' -WebhookToken '<token>' -Confirm:$false
}
```

Vérifiez ensuite un hôte avec `-TestNotification`. Pour passer à une version plus récente :
mettez ce commit et le SHA-256 du fichier à ce commit
(`(Get-FileHash .\scripts\RDS\Watch-M365Apps.ps1).Hash` dans une extraction de celui-ci)
dans les deux lignes, après lecture du diff, et relancez `-Install` — d'ici là, la tâche
continue d'exécuter sa propre copie dans `C:\IT\AppWatchdog`. L'URL du webhook et le jeton
ne vont jamais dans ce dépôt : il est public.

**Remarques**

- **Gardez une session de `itceadmin` (et de tout autre compte surveillé) ouverte sur chaque hôte** (déconnectée,
  c'est bien). Un compte non connecté est ignoré : ses packages se trouvent dans son
  conteneur FSLogix et ne peuvent pas être testés sans lui. Sans aucune session, la
  vérification de l'hôte (étape 1) s'exécute quand même.
- Les événements de plantage ne nomment aucun utilisateur : un plantage peut venir d'un
  client ou de nous. Un plantage de l'application dans notre propre compte est rattrapé à
  l'étape 2 : l'application ne tourne plus, elle est donc relancée. Sur un pool chargé où
  un plantage isolé de Teams est du bruit, augmentez `-CrashThreshold`.
- La réparation dans la session d'un client utilise `conhost --headless`, pour qu'aucune
  fenêtre de console ni de Windows Terminal n'apparaisse ; il a été vérifié qu'il attend la
  commande et ne transmet pas son code de sortie (d'où la relecture), mais **pas encore**
  observé dans une vraie session client.
- `Get-AppxPackage -User` reçoit `DOMAINE\utilisateur`, pas un SID : avec un SID Entra ID
  (`S-1-12-1-…`), il répond *No valid SID could be determined*.
- Le test de lancement démarre une application qui ne tourne pas dans notre propre
  session. Une fenêtre peut y apparaître, et un Teams réinitialisé demande à notre compte
  de se reconnecter. `-SkipLaunchTest` le désactive.
- `-Install` restreint `-WorkingDir` à System et Administrateurs (la tâche exécute son
  contenu en tant que System), y copie ce script et `Repair-AppxPackageStore.ps1` — depuis
  `..\Device` dans une extraction du dépôt, sinon toujours depuis GitHub (jamais depuis
  l'emplacement d'une copie téléchargée, un dossier où tout utilisateur a pu écrire) au même commit épinglé et SHA-256 que
  [`Update-SessionHostImage.ps1`](#update-sessionhostimageps1) — et ne conserve l'URL du webhook
  et le jeton que dans `config.json` à cet endroit, pas dans la ligne de commande de la
  tâche. Pour modifier un réglage : relancer `-Install` avec tous les paramètres.
- Preuves : `C:\IT\AppWatchdog\Diag`, un zip par nouveau problème de `Get-M365AppsLog.ps1`, conservé 14 jours ; son chemin est dans `diagnostics` du signalement. `-Install` copie le collecteur à côté du watchdog (depuis le dépôt, ou depuis GitHub à un commit et un SHA-256 épinglés) ; sans lui, le watchdog répare et signale comme avant.
- Journaux : `C:\IT\AppWatchdog\Logs`, un fichier par jour, conservés 14 jours.
  Transcriptions et sauvegardes `.reg` des réparations : `C:\IT\AppWatchdog\Repair`.
- À exécuter en élevé ou en tant que System ; il se relance en Windows PowerShell 64 bits
  pour les cmdlets AppX. Code de sortie `0` sain ou réparé, `1` quelque chose est encore cassé.

---

### Get-M365AppsLog.ps1

Collecte tout ce qui concerne le nouveau Teams, le nouvel Outlook, Copilot, Photos et l'Outil Capture
d'écran (Snipping Tool) sur un hôte de session dans un dossier et un zip, pour répondre à deux questions après une plainte :
*pourquoi l'application n'a-t-elle pas fonctionné pour cet utilisateur*, et *pourquoi le
watchdog ([`Watch-M365Apps.ps1`](#watch-m365appsps1)) ne l'a-t-il pas vu ou réparé*.
Lecture seule — rien n'est lancé, inscrit, réparé ou fermé.

**Ce qu'il collecte**

| Partie | Quoi |
|--------|------|
| Watchdog | `config.json` (webhook et jeton masqués), si `NoRepair` / `NoUserRepair` est actif et l'application surveillée, la version installée et si elle a seulement les contrôles par utilisateur ; état, dernière exécution, résultat et historique de la tâche, tâches de sonde restées en place ; `state.json` (dernière exécution, dernière réparation de l'hôte, problèmes ouverts, réinscriptions par utilisateur) ; ses journaux et journaux de réparation de la période, avec les lignes sur les applications et utilisateurs concernés extraites |
| Hôte | Builds provisionnés, l'application Copilot unifiée (Edge Update) et le runtime WebView2 |
| Tous les utilisateurs | `Get-AppxPackage -AllUsers` : chaque utilisateur pour qui chaque package est connu et son état d'installation — utilisateurs déconnectés compris |
| Utilisateurs connectés | Par utilisateur et application : les packages inscrits pour eux, état, fichiers présents, lancé dans leur session, et le verdict auquel arriverait le watchdog — marqué **BLIND SPOT** là où il le jugerait correct sans le tester |
| Événements | Des dernières `-Hours` : TWinUI `5960`/`5961`, AppXDeploymentServer (erreurs et `401`/`404`), AppXDeployment, AppxPackaging, AppReadiness, AppModel-Runtime, Application Error `1000` / Hang `1002` des applications — chacun avec l'utilisateur, le code d'erreur, et si le watchdog lit seulement cet événement |
| Registre | Un `PackageStatus` non nul (Windows a marqué le package comme défectueux), les packages dans `Deprovisioned`, FSLogix `InstallAppxPackages`, les stratégies Copilot d'Edge Update ; exports des clés FSLogix, stratégie Edge Update, Teams et Deprovisioned |
| FSLogix et Edge Update | Leurs fichiers journaux de la période (FSLogix suit `Logging\LogDir`), les lignes du journal Profile sur les applications portant une erreur, les événements d'erreur et d'avertissement de FSLogix |
| Copilot | Les applications Copilot installées avec leur dossier, et quel processus Copilot tourne pour qui — `copilotapp.exe` est l'application unifiée, `M365Copilot.exe` celle en package |
| Journaux d'application (`-IncludeAppLogs`) | Par utilisateur connecté concerné : journaux Teams (LocalCache — supprimés à la déconnexion avec FSLogix), le paquet de diagnostic Teams dans Téléchargements, journaux du nouvel Outlook, FSLogix `AppxPackages.xml` |

Sortie dans `-OutputPath` (sinon `%TEMP%`) : `summary.txt` (l'écran), `sessions.csv`,
`packages.csv`, `allusers.csv`, `events.csv`, `fslogix-events.csv`, `watchdog\`,
`registry\`, `fslogix\`, `edgeupdate\` et `applogs\`, zippés.

**Angles morts qu'il signale**

- Avec un watchdog antérieur au 2026-10-10 (8) : Copilot non inscrit pour un utilisateur
  alors que l'application unifiée est sur l'hôte est accepté pour tous sans test,
  l'application unifiée (`copilotapp.exe`) n'est jamais lancée, les plus anciens ne voient
  pas non plus ses plantages, et le Copilot grand public (`Microsoft.Copilot`) compte autant
  que Microsoft 365 Copilot. À partir de cette version le watchdog ne compte que
  l'application unifiée, vérifie son package d'identité par utilisateur et la lance pour
  notre propre compte — le collecteur indique lequel il a trouvé.
- L'application d'un client inscrite et `Ok` mais qui ne fonctionne pas : le watchdog ne
  lance rien pour les clients, il ne voit donc qu'une ouverture refusée par Windows (TWinUI `5961`).
- Un utilisateur connecté depuis moins de 10 minutes, un utilisateur déconnecté, le compte
  surveillé non connecté sur l'hôte, une tâche qui n'a pas tourné, un ancien watchdog sans
  les contrôles par utilisateur, des événements que le watchdog ne lit pas.

**Paramètres**

| Paramètre | Description |
|-----------|-------------|
| `-User` | Uniquement ces utilisateurs — nom d'utilisateur, UPN ou `DOMAIN\user`, même déconnectés (par défaut : tous) |
| `-App` | `Teams`, `Outlook`, `Copilot`, `SnippingTool`, `Photos` (par défaut : les cinq) |
| `-Hours` | Jusqu'où remonter dans les événements et journaux (par défaut : `24`, au plus `336`) |
| `-OutputPath` | Où écrire le dossier et le zip (par défaut : `C:\Temp`) |
| `-WorkingDir` | Le dossier du watchdog (par défaut : `C:\IT\AppWatchdog`) |
| `-IncludeAppLogs` | Copier aussi les journaux propres aux applications par utilisateur connecté — ils contiennent des noms et adresses e-mail, donc seulement sur demande |
| `-NoZip` | Laisser le dossier, ne pas le zipper |

**Exemples**

```powershell
# Un client dit que Copilot ne s'est pas ouvert ce matin
.\Get-M365AppsLog.ps1 -User jansen -App Copilot -Hours 12

# Tout sur cet hôte des deux derniers jours, avec les journaux Teams et Outlook
.\Get-M365AppsLog.ps1 -Hours 48 -IncludeAppLogs
```

**Remarques**

- À lancer en élevé sur l'hôte, peu après la plainte ; il se relance en Windows PowerShell
  64 bits pour les cmdlets AppX. Entrée de menu `Q`.
- Chaque partie tourne seule : une partie qui échoue est nommée à la fin et le reste est
  quand même collecté. `Get-AppxPackage` tourne dans un processus séparé et est abandonné
  après 120 secondes, car il peut se bloquer justement sur l'hôte visé. Un canal
  d'événements absent de l'hôte (pas de FSLogix, un build plus ancien) est ignoré.
- Les journaux encore ouverts sont lus en partage ; d'un journal de plus de 50 Mo seuls
  les 50 derniers Mo sont gardés.
- L'URL du webhook et le jeton sont masqués dans la copie de `config.json`.
- Comparable aux parties AppX et FSLogix de MSRD-Collect de Microsoft, mais limité à ces
  trois applications et confronté à ce que fait le watchdog.

### Repair-M365AppsHost.ps1

Tout ce que le watchdog des applications ([`Watch-M365Apps.ps1`](#watch-m365appsps1)) continue
de signaler sur un hôte de session, réparé et testé en une fois - et si l'hôte doit redémarrer.
Pour un hôte où le watchdog est installé : il utilise les scripts de `C:\IT\AppWatchdog` et la
tâche du watchdog elle-même, donc le test est exactement l'exécution qui a lieu toutes les 30 minutes.

| Étape | Quoi |
|-------|------|
| 1. Avant | FSLogix `InstallAppxPackages`, la build provisionnée par application, par application combien d'utilisateurs connectés l'ont installée (et qui ne l'a pas), les inscriptions échouées des dernières 24 heures (une paire `401`/`404` comptée une fois), pour Copilot l'application unifiée sur l'hôte (version, `copilotapp.exe`, une entrée du menu Démarrer pour tous les utilisateurs), et si un redémarrage est dû |
| 2. FSLogix | `InstallAppxPackages = 0` sous `HKLM\SOFTWARE\FSLogix\Profiles`, après une sauvegarde `.reg` dans `Repair\`. FSLogix ne rejoue plus à la connexion les packages enregistrés dans le profil - ce rejeu est derrière le quotidien *FSLogix could not register Microsoft.OutlookForWindows* (`0x80073CF9` / `0x80070490`), alors que Windows inscrit de toute façon la build provisionnée. Les applications du Store installées par les utilisateurs eux-mêmes ne les suivent plus ; les applications provisionnées ne sont pas concernées. À partir de la connexion suivante. Une clé de stratégie (`HKLM\SOFTWARE\Policies\FSLogix\Profiles`) qui le définit autrement est signalée, pas modifiée |
| 2b. Store | `AutoDownload = 2` sous `HKLM\SOFTWARE\Policies\Microsoft\WindowsStore`, après une sauvegarde `.reg` : le Store ne met plus à jour Photos et l'Outil Capture d'écran par utilisateur. Il avait mis des utilisateurs sur des builds dont l'hôte ne garde pas le bundle, et les réinscrire échoue avec `0x80070490` - Photos ne s'ouvrait pas pour itceadmin sur LEM-AVD-6. `-KeepStoreUpdates` le laisse tel quel |
| 3. Réparation | La tâche du watchdog est désactivée pendant que `Repair-AppxPackageStore.ps1` s'exécute - Teams et Outlook avec `-Latest -Provision`, Photos et l'Outil Capture d'écran sans `-Provision` (magasin nettoyé, pas de téléchargement du Store) ou, quand l'un n'est pas provisionné ou qu'une build plus récente que celle provisionnée est sur l'hôte, avec `-Provision -FromHost` (la build signée par Microsoft la plus récente de l'hôte), pour que tous finissent sur la plus récente, Copilot avec `-Name copilot -Provision` seulement quand l'application unifiée n'est pas sur l'hôte - puis réactivée, même si l'exécution échoue. Pas de `-RemoveOld` : rien n'est retiré à un utilisateur qui a encore une ancienne build ouverte |
| 3b. Utilisateurs | Par utilisateur connecté, pour Photos et l'Outil Capture d'écran : vérifier, réparer, vérifier à nouveau. Cassé signifie non inscrit, fichiers absents, statut autre que Ok, une inscription échouée pour lui en 24 heures, ou une build du Store plus récente que celle provisionnée dont le bundle a disparu. Réparé dans sa propre session, sans fenêtre : une telle build plus récente retirée pour lui seul, puis le package principal provisionné inscrit depuis son propre manifeste (pas par famille, qui prend le bundle cassé) ; toujours cassé, chaque autre build de l'hôte, la plus récente d'abord, vérifiée à chaque fois. Notre propre compte d'abord, rien n'est lancé (l'exécution du watchdog à l'étape 4 ouvre une application pour qui a essayé de l'ouvrir) ; si la réparation n'y fonctionne pas, les clients ne sont pas touchés. Une application ouverte n'est pas touchée, pour notre propre compte non plus. `-NoUserRepair` l'ignore |
| 3c. Builds plus anciennes | Pour Teams, Outlook, Photos et l'Outil Capture d'écran : chaque build plus ancienne que celle provisionnée par l'hôte retirée - pour les utilisateurs qui l'ont (`Remove-AppxPackage -AllUsers`, sinon par utilisateur) et comme copie provisionnée plus ancienne - puis relue. Chaque inscription d'une application faisait aussi mettre à jour par Windows les utilisateurs déconnectés restés sur une build plus ancienne, ce qui échouait pour eux avec `0x80070490` (« Failure in the Resolved state handler ») et faisait échouer toute l'inscription : le nouvel Outlook ne démarrait pas pour itceadmin sur LEM-AVD-6 tant que deux utilisateurs déconnectés étaient sur 1.2026.1001.200. Package principal comparé avec package principal - `-RemoveOld` de l'outil de réparation compare avec l'entrée provisionnée, pour l'Outil Capture d'écran le bundle (2022.x contre des packages principaux 11.x), et retirerait chaque build. Une build sur laquelle un utilisateur connecté se trouve encore est laissée pour une exécution suivante |
| 4. Test | La tâche du watchdog est lancée et attendue (`-WaitMinutes`) : chaque utilisateur connecté est vérifié et réparé dans sa session si nécessaire, les applications de notre propre compte sont lancées. Son code de sortie et ce qu'il signale encore sont affichés ; quand notre propre compte n'est pas connecté, il indique que les applications n'ont pas été lancées |
| 5. Après | L'instantané de l'étape 1 à nouveau, et le verdict sur le redémarrage : le magasin de packages a été modifié depuis le dernier démarrage (une sauvegarde `.reg` de `Repair-AppxPackageStore` plus récente que le démarrage), ou la maintenance Windows / Windows Update attend un redémarrage. Avec `-Restart` l'hôte redémarre après 30 secondes si c'est le cas et que personne n'est connecté |
| 6. Rapport | L'exécution - avant, après, par utilisateur ce qui a été trouvé et fait, le résultat du watchdog, redémarrage - part vers n8n : le webhook de diagnostic à côté de celui du watchdog (son URL avec `app-watchdog` remplacé par `diag`), avec le même jeton, tous deux depuis `config.json`. n8n garde une ligne par exécution dans sa table de journal. `-NoReport` l'ignore |

Seules les applications du `config.json` du watchdog sont examinées : une application laissée de côté volontairement n'est pas une erreur.

**Paramètres**

| Paramètre | Description |
|-----------|-------------|
| `-CheckOnly` | Les étapes 1 et 5 et une exécution du watchdog avec `-NoRepair` : rien n'est modifié. `-WhatIf` fait de même |
| `-KeepAppxReplay` | Laisser `InstallAppxPackages` tel quel (étape 2 ignorée) |
| `-KeepStoreUpdates` | Laisser les mises à jour automatiques du Store telles quelles (étape 2b ignorée) |
| `-StoreLatest` | Étape 3 : Photos et l'Outil Capture d'écran à la build actuelle du Microsoft Store, provisionnés complets pour tous les utilisateurs (`Repair-AppxPackageStore.ps1 -Provision`, téléchargement winget depuis msstore) et inscrits pour chaque utilisateur connecté. winget demande un compte Entra Global, User ou License Administrator - à exécuter de façon interactive. Pour des utilisateurs sur une build du Store dont le bundle a disparu : chaque inscription de celle-ci fait passer tout le monde dessus par Windows et échoue avec `0x80070490` |
| `-NoUserRepair` | Ne réparer Photos et l'Outil Capture d'écran dans aucune session (étape 3b ignorée) |
| `-NoReport` | Ne pas envoyer le rapport à n8n (étape 6 ignorée) |
| `-Restart` | Redémarrer l'hôte à la fin quand un redémarrage est dû et qu'aucun utilisateur n'est connecté |
| `-WaitMinutes` | Combien de temps attendre une exécution du watchdog en cours et l'exécution de test (par défaut : `20`) |
| `-WorkingDir` | Le dossier du watchdog (par défaut : `C:\IT\AppWatchdog`) |

**Exemples**

```powershell
# Qu'est-ce qui serait réparé, et un redémarrage est-il dû ? Ne modifie rien.
.\Repair-M365AppsHost.ps1 -CheckOnly

# Tout réparer et tester, sans demander
.\Repair-M365AppsHost.ps1 -Confirm:$false

# Sur un hôte en mode drainage : la même chose, et redémarrer si c'est dû
.\Repair-M365AppsHost.ps1 -Restart -Confirm:$false
```

**Remarques**
- Code de sortie `0` sain et pas de redémarrage dû, `1` quelque chose est encore cassé ou l'exécution a échoué, `2` sain mais un redémarrage est dû et n'a pas été fait.
- Exécutez-le sur chaque hôte du pool, et définissez aussi `InstallAppxPackages = 0` dans la stratégie GPO / Intune : un seul hôte qui rejoue encore continue de produire les anciennes erreurs pour qui s'y connecte.
- `Failed24h` remonte 24 heures, il ne baisse donc qu'au fil des connexions sans échec - comparez-le le lendemain.
- Le journal est `C:\IT\AppWatchdog\Logs\Repair-M365AppsHost_<date>_<heure>.log` ; les lignes de l'exécution du watchdog elle-même sont dans son journal quotidien.

### Install-M365AppsWatchdog.ps1

Installe ou met à jour le watchdog des applications sur un ou plusieurs hôtes de session depuis ce
checkout, **en conservant les paramètres de chaque hôte**, et vérifie ou répare éventuellement les
hôtes juste après. `Watch-M365Apps.ps1 -Install` ne lit pas le `config.json` existant - relancé sans
`-WebhookUrl`, il écrit une config sans webhook - donc ce script le lit d'abord, sur l'hôte, et
transmet chaque paramètre.

| Étape | Quoi |
|-------|------|
| 1. Verrouillage | `-WorkingDir` (`C:\IT\AppWatchdog`) réservé à System et aux Administrateurs avant que quoi que ce soit n'y soit copié |
| 2. Copie | [`Watch-M365Apps.ps1`](#watch-m365appsps1), [`Repair-AppxPackageStore.ps1`](../Device/readme.fr.md#repair-appxpackagestoreps1), [`Get-M365AppsLog.ps1`](#get-m365appslogps1) et [`Repair-M365AppsHost.ps1`](#repair-m365appshostps1) depuis ce checkout - via PowerShell remoting avec `-ComputerName` - et vérifiés sur l'hôte par SHA-256 par rapport au checkout |
| 3. Installation | `Watch-M365Apps.ps1 -Install` depuis la copie installée, avec tout ce que contient le `config.json` de l'hôte et l'intervalle de sa tâche existante ; un paramètre donné ici l'emporte. Le jeton est lu sur l'hôte et ne le quitte jamais. L'état du watchdog (ce qu'il a signalé, ses délais de carence) est conservé |
| 4. Vérification | La tâche existe, est activée et exécute la copie installée |
| 5. Ensuite | `-Then Check` : `Repair-M365AppsHost.ps1 -CheckOnly`. `-Then Repair` : la réparation et le test complets, avec `-Restart` s'il est donné. Un hôte après l'autre, pour qu'un redémarrage n'arrête jamais tout le pool à la fois |

Se termine par un tableau sur tous les hôtes : installé, paramètres conservés ou remplacés, webhook, intervalle, et le résultat de `-Then`.

**Sur un hôte sans checkout**

Collez ceci dans un PowerShell élevé sur l'hôte de session, ou exécutez-le depuis le RMM en tant que System. Il télécharge ce seul script à un commit épinglé et vérifie son SHA-256 ; le script récupère ensuite les quatre autres depuis GitHub au commit épinglé en lui, chacun vérifié par SHA-256, les installe en conservant les paramètres de l'hôte, puis répare et teste l'hôte. `-Then Check` au lieu de `-Then Repair` ne fait que regarder ; ajoutez `-Restart` sur un hôte en mode drainage. Un nouvel hôte a aussi besoin de `-WebhookUrl` et `-WebhookToken`. `-App` avec les cinq fait surveiller Teams, Outlook, Copilot, l'Outil Capture d'écran et Photos par chaque hôte - aussi un hôte dont le `config.json` a été écrit avant l'ajout d'une application, ou sans.

```powershell
# Install-M365AppsWatchdog.ps1 at a fixed commit - move both lines together
$commit = '21ca03e999f4f19874dd87755df6b154545064d5'
$sha256 = '8F97B17BBACDA5DD1BF5CA460945B2231A6E399D50061C22285EAFC0CAE762BC'
$file   = Join-Path $env:TEMP 'Install-M365AppsWatchdog.ps1'
[Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
Invoke-WebRequest "https://raw.githubusercontent.com/sjkanon/M365-Scripts/$commit/scripts/RDS/Install-M365AppsWatchdog.ps1" -OutFile $file -UseBasicParsing
if ((Get-FileHash $file -Algorithm SHA256).Hash -ne $sha256) { Remove-Item $file; throw 'SHA-256 does not match - not run' }
Set-ExecutionPolicy -Scope Process Bypass -Force
& $file -App Teams,Outlook,Copilot,SnippingTool,Photos -Then Repair -FetchPackages -Confirm:$false
```

**Paramètres**

| Paramètre | Description |
|-----------|-------------|
| `-ComputerName` | Hôtes de session, p. ex. `lem-avd-4,lem-avd-5,lem-avd-6`, via WinRM (par défaut : cette machine) |
| `-Credential` | Identifiants pour les sessions de remoting |
| `-WebhookUrl` / `-WebhookToken` | Webhook n8n et jeton - nécessaires sur un hôte sans `config.json`, sinon ils remplacent ce qui s'y trouve |
| `-Account` / `-App` | Remplacer les comptes / applications du `config.json` |
| `-IntervalMinutes` | Fréquence d'exécution de la tâche (par défaut : l'intervalle de la tâche existante, sinon `30`) |
| `-Then` | `None` (par défaut), `Check` ou `Repair` |
| `-Restart` | Avec `-Then Repair` : redémarrer un hôte quand un redémarrage est dû et que personne n'est connecté |
| `-StoreLatest` | Avec `-Then Repair` : `Repair-M365AppsHost.ps1 -StoreLatest` sur chaque hôte. Uniquement sur l'hôte lui-même (le bloc à coller) : via `-ComputerName`, personne ne peut répondre à la connexion Entra |
| `-WorkingDir` | Le dossier du watchdog sur les hôtes (par défaut : `C:\IT\AppWatchdog`) |

**Exemples**

```powershell
# Mettre à jour tout le pool, en conservant le webhook et les paramètres de chaque hôte, et vérifier
.\Install-M365AppsWatchdog.ps1 -ComputerName lem-avd-4,lem-avd-5,lem-avd-6 -Then Check -Confirm:$false

# Un nouvel hôte
.\Install-M365AppsWatchdog.ps1 -ComputerName lem-avd-7 -WebhookUrl 'https://n8n.example.com/webhook/m365-apps' -WebhookToken '<token>' -Confirm:$false

# Mettre à jour et réparer le pool en mode drainage, en redémarrant chaque hôte si c'est dû
.\Install-M365AppsWatchdog.ps1 -ComputerName lem-avd-4,lem-avd-5,lem-avd-6 -Then Repair -Restart -Confirm:$false
```

**Remarques**
- Code de sortie `0` installé partout (et `-Then` sain), `1` un hôte a échoué, `2` installé et sain mais un hôte doit redémarrer.
- Depuis un checkout, il installe ce qui s'y trouve : faites d'abord un pull. Seul (sans checkout à côté), il installe les quatre scripts au commit épinglé en lui - déplacez cet épinglage, et celui du bloc ci-dessus, quand ils changent.
- `-Install` réenregistre la tâche, sa première exécution a donc lieu 2 minutes plus tard.
