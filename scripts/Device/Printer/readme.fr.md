[English](readme.md) · [Nederlands](readme.nl.md) · **Français**

[M365-Scripts](../../../readme.fr.md) › [scripts](../../readme.fr.md) › [Device](../readme.fr.md) › **Printer**

# Imprimantes

Installe des pilotes d'imprimante et des imprimantes TCP/IP à partir d'un seul fichier JSON. Les pilotes sont téléchargés depuis un dépôt GitHub (asset de release ou dossier), une URL https quelconque ou un partage.

[`Export-Printer.ps1`](#export-printerps1) fait l'inverse : il lit les imprimantes d'une machine existante et écrit ce même JSON, avec les pilotes à côté, dans un seul zip.

Conçu pour s'exécuter sans surveillance après qu'une image de référence (golden image) a provisionné un nouveau serveur ou hôte de session. Au premier démarrage, il attend le spouleur d'impression et le réseau au lieu d'échouer, et comme chaque exécution est idempotente, la même commande peut aussi s'exécuter à chaque démarrage.

---

## Scripts

| Script | Description |
|--------|-------------|
| [`Export-Printer.ps1`](Export-Printer.ps1) ([docs](#export-printerps1)) | Exporter les imprimantes d'une machine - paramètres en fichier JSON, pilotes, tickets d'impression complets - dans un zip dans `C:\Temp`, prêt pour `Install-Printer.ps1` sur une autre |
| [`Install-Printer.ps1`](Install-Printer.ps1) ([docs](#install-printerps1)) | Installer des pilotes d'imprimante (téléchargés depuis GitHub) et des imprimantes décrits dans un fichier JSON |
| [`New-PrinterGroup.ps1`](New-PrinterGroup.ps1) ([docs](#new-printergroupps1)) | Un groupe de sécurité AD ou Entra ID par imprimante (`SG-U-PRINTM-<imprimante>`) à partir d'une matrice imprimantes x utilisateurs, membres ajoutés, et les SID des groupes écrits comme autorisations dans `printers.json` |

## Fichiers

| Fichier | Description |
|---------|-------------|
| [`printers.example.json`](printers.example.json) | Exemple de configuration avec chaque champ et chaque source de pilote |
| [`drivers-only.example.json`](drivers-only.example.json) | Uniquement des pilotes, sans files d'attente : pour Point and Print depuis un serveur d'impression ou avec Envoy - voir *Uniquement des pilotes* sous Install-Printer |

---

### Install-Printer.ps1

Par exécution :

1. **Config** — lire le JSON (local, UNC ou URL https) et retenir les imprimantes demandées avec `-Printer`. Tout le fichier est validé avant le moindre téléchargement
2. **Contrôle préalable** — démarrer le spouleur d'impression si nécessaire et l'attendre, puis comparer chaque pilote (installé ? quelle version ?) et chaque imprimante (port, pilote, paramètres) au JSON
3. **Téléchargement** — uniquement pour un pilote absent ou plus ancien que la `version` du JSON. Un `sha256` facultatif est vérifié, et les fichiers `.zip`/`.cab` sont extraits
4. **Pilote** — trouver l'INF (nommé dans le JSON, ou celui qui déclare le nom du pilote), vérifier la signature du catalogue, puis exécuter `pnputil /add-driver /install` + `Add-PrinterDriver`
5. **Imprimante** — créer le port TCP/IP, ajouter l'imprimante ou corriger son pilote/port, et définir l'emplacement, le commentaire, le partage et les paramètres d'impression par défaut (recto verso, couleur, format de papier)
6. **Vérification** — tout relire

Un appareil déjà conforme ne coûte qu'une lecture du JSON. Rien n'est téléchargé et rien ne change.

**Le JSON**

```json
{
  "drivers": [
    {
      "name": "HP Universal Printing PCL 6",
      "version": "7.2.0.25780",
      "inf": "hpcu270u.inf",
      "source": { "type": "githubRelease", "repository": "contoso/printer-drivers",
                  "tag": "latest", "asset": "hp-upd-pcl6-x64-*.zip" }
    }
  ],
  "printers": [
    { "name": "Office 1st floor", "driver": "HP Universal Printing PCL 6",
      "address": "10.0.5.20", "location": "1st floor", "duplex": "TwoSidedLongEdge" }
  ]
}
```

| Champ pilote | Description |
|--------------|-------------|
| `name` | Nom exact du pilote dans l'INF (tel que `Get-PrinterDriver` l'affiche). Les imprimantes y font référence |
| `version` | Facultatif : un pilote installé plus ancien est mis à jour. Sans ce champ, un pilote installé n'est pas touché (sauf avec `-Force`) |
| `inf` | Facultatif : nom ou chemin de l'INF dans le paquet (caractères génériques autorisés). Sans ce champ, le script prend l'INF qui mentionne `name`, en préférant le dossier x64/arm64 |
| `install` | Facultatif `true` : installer même si aucune des imprimantes retenues ne l'utilise |
| `source` | D'où viennent les fichiers — voir ci-dessous |

| `type` de source | Champs |
|------------------|--------|
| `githubRelease` | `repository` (`propriétaire/nom`), `tag` (par défaut `latest`), `asset` (nom, caractères génériques autorisés — doit correspondre à un seul asset) |
| `github` | `repository`, `path` (un `.zip` ou un dossier contenant l'INF), `ref` (branche/tag/commit, par défaut : la branche par défaut) |
| `url` | `url` (https) — un `.zip`, un `.cab` ou un fichier seul |
| `path` | `path` vers un dossier ou un `.zip` ; les chemins relatifs partent de l'emplacement du JSON - son dossier sur disque, ou son URL (avec le jeton SAS ou une autre requête reprise). En https, ce doit être un fichier (`.zip`), pas un dossier |
| *(toutes)* | `sha256` — facultatif, vérifié avant l'extraction (fichiers seuls uniquement) |

| Champ imprimante | Description |
|------------------|-------------|
| `name`, `driver`, `address` | Obligatoires (`address` = IP ou nom d'hôte) |
| `portName` | Par défaut `IP_<address>` |
| `portNumber` | Port RAW, par défaut `9100` |
| `lprQueue` | Utiliser LPR avec cette file au lieu de RAW |
| `snmp` | `true` active l'état SNMP. Désactivé par défaut, pour qu'une imprimante qui ne répond pas en SNMP ne s'affiche pas Hors connexion |
| `location`, `comment` | Visibles par les utilisateurs |
| `shared`, `shareName` | Partager l'imprimante (nom de partage par défaut : `name`) |
| `duplex` | `OneSided`, `TwoSidedLongEdge` ou `TwoSidedShortEdge` |
| `color` | `true` / `false` |
| `paperSize` | p. ex. `A4`, `Letter` |
| `inputBin` | Bac par défaut, par le nom qu'affiche le pilote (`Tray 2`, `Manual Feed`) ou son nom Print Schema (`ns0000:Tray2`) ; espaces et casse sans importance. Un nom inconnu du pilote donne un avertissement qui liste les bacs qu'il propose |
| `permissions` | Qui peut utiliser cette file : une liste de `{ "principal": "CONTOSO\\Finance", "access": "print" }` — voir *Groupes de sécurité par file* ci-dessous. Sans ce champ, les autorisations ne sont pas touchées |
| `ensure` | `absent` supprime l'imprimante (et son port si aucune autre imprimante ne l'utilise). Le pilote reste toujours |

**Un appareil, plusieurs files (bacs)**

Les utilisateurs choisissent une file, pas un bac. Donnez à chaque file sa propre entrée avec **la même adresse** : elles partagent le port `IP_<address>`, et chacune a son propre bac par défaut, recto verso ou couleur :

```json
"printers": [
  { "name": "Office",            "driver": "HP Universal Printing PCL 6", "address": "10.0.5.20", "inputBin": "Tray 1" },
  { "name": "Office - letterhead", "driver": "HP Universal Printing PCL 6", "address": "10.0.5.20", "inputBin": "Tray 2", "duplex": "OneSided" },
  { "name": "Office - envelopes", "driver": "HP Universal Printing PCL 6", "address": "10.0.5.20", "inputBin": "Manual Feed" }
]
```

Le bac est défini dans le ticket d'impression par défaut de la file : c'est le point de départ de chaque utilisateur de cette file, qui peut toujours choisir un autre bac pour une impression. Les noms de bacs varient selon le pilote - exécutez le script une fois avec le nom attendu, et un nom erroné reçoit en réponse la liste que propose le pilote. Les pilotes universels n'affichent les bacs réels de l'appareil qu'une fois ses options connues ; si seul `Auto Select` revient, configurez d'abord les options installables dans les propriétés de l'imprimante, ou utilisez le pilote spécifique au modèle du fabricant.

**Groupes de sécurité par file**

Une file peut être réservée à un ou plusieurs groupes, par exemple un bac à chèques sur lequel seule la Finance peut imprimer :

```json
{ "name": "Office - cheques", "driver": "HP Universal Printing PCL 6", "address": "10.0.5.20", "inputBin": "Tray 3",
  "permissions": [
    { "principal": "CONTOSO\\Finance",          "access": "print" },
    { "principal": "CONTOSO\\Office Managers",  "access": "manageDocuments" },
    { "principal": "S-1-12-1-1111-2222-3333-4444", "access": "print" }
  ] }
```

| `access` | Signification |
|----------|---------------|
| `print` | Imprimer et gérer ses propres travaux — ce qu'a Everyone par défaut |
| `manageDocuments` | Aussi suspendre, relancer et supprimer les travaux des autres |
| `manage` | Aussi modifier l'imprimante elle-même (paramètres, partage, autorisations) |

- `principal` est `DOMAINE\Groupe`, un utilisateur ou groupe local, ou un **SID**. Un groupe Entra ID ne peut être indiqué que par son SID (`S-1-12-1-…`, depuis Entra ID ou `whoami /groups` d'un membre). `Everyone`, `Authenticated Users`, `Users`, `Interactive`, `Administrators` et `SYSTEM` sont compris en anglais, sur un Windows de n'importe quelle langue
- Uniquement avec `-ApplyPermissions` (NinjaOne `applyPermissions`) ; sans lui, le champ est ignoré et l'ACL reste telle quelle, de sorte qu'un seul JSON sert aux clients avec et sans groupes d'impression. Les principaux listés reçoivent cet accès ; **Everyone et tout autre utilisateur ou groupe perdent le leur**, y compris le compte qui a installé l'imprimante. Administrators, SYSTEM, CREATOR OWNER, les packages d'application et les identités de service gardent toujours leur accès — l'impression depuis des applications empaquetées comme le nouvel Outlook dépend de ces entrées, elles ne sont donc jamais supprimées. `[]` signifie administrateurs uniquement. Un principal `print` introuvable bloque cette file (fail closed) ; un principal `manage` ou `manageDocuments` - comme le compte administrateur avec lequel une file exportée a été créée - est omis avec un avertissement et la file est installée
- **Échec sécurisé :** un groupe introuvable empêche la création de cette file (`-CheckOnly` le signale à l'avance), et une nouvelle file dont les autorisations ne peuvent être définies est supprimée plutôt que laissée ouverte à tous. Une file existante garde ses anciennes autorisations et l'exécution échoue. Au premier démarrage, un nom introuvable est retenté jusqu'à 2 minutes, le temps qu'un contrôleur de domaine soit joignable
- Comparaison par le sens, pas par le texte : Windows peut enregistrer une entrée autrement qu'elle a été donnée, et cela ne compte pas comme une modification. Les autorisations sont vérifiées à chaque exécution, donc un groupe ajouté à la main dans les propriétés de l'imprimante est retiré — le JSON fait foi
- Les autorisations décident qui peut imprimer sur la file. Qu'un utilisateur sans accès la *voie* encore dans la liste dépend de l'application et n'est pas contrôlé par ce script

**Paramètres**

| Paramètre | Description |
|-----------|-------------|
| `-ConfigPath` | D'où viennent les imprimantes : `printers.json`, un dossier qui le contient, ou un zip d'export - sur disque, sur un partage ou en https (GitHub raw, un blob Azure Storage avec son jeton SAS, tout serveur web). Une URL sans nom de fichier est un dossier contenant `printers.json` |
| `-Printer` | Uniquement ces imprimantes du JSON (noms, caractères génériques autorisés). Par défaut : toutes |
| `-GitHubToken` | Jeton pour un dépôt privé (à défaut, `$env:GITHUB_TOKEN`). Envoyé uniquement aux hôtes de GitHub, jamais à une source `url` |
| `-Proxy` | Proxy pour chaque téléchargement, p. ex. `http://proxy.contoso.local:8080`. En SYSTEM, il n'y a pas de proxy utilisateur à reprendre ; utilise les informations d'identification du compte ordinateur |
| `-WorkingDir` | Dossier de téléchargement/extraction (par défaut : `C:\IT\Printers`) |
| `-LogPath` | Dossier de `Install-Printer.log` (par défaut : `C:\Temp`), complété par chaque exécution susceptible de modifier quelque chose et renouvelé au-delà de 1 Mo |
| `-WaitSeconds` | Délai accordé à une machine fraîchement provisionnée pour le spouleur, le réseau et la fin d'une autre exécution de ce script (par défaut : `300`, `0` = pas d'attente) |
| `-CheckOnly` | Rapport uniquement, aucune modification. Le code de sortie `2` signifie qu'il y a du travail |
| `-Quiet` | N'afficher rien sauf s'il y a du travail ou un échec |
| `-Force` | Réinstaller les pilotes même si la version correspond, et réessayer les paramètres par défaut et les bacs qu'un pilote a refusés lors d'une exécution précédente |
| `-SkipSignatureCheck` | Ignorer la vérification de signature du catalogue faite par le script (Windows refuse toujours les pilotes de paquet non signés) |
| `-ApplyPermissions` | Appliquer les `permissions` du JSON (groupes d'impression, gestionnaires). Sans lui, elles sont ignorées : les imprimantes sont installées sans groupes et l'ACL de chaque file reste telle quelle (Tout le monde peut imprimer) |
| `-ApplySettings` | Appliquer le ticket d'impression complet de chaque imprimante (chaque paramètre du fabricant : agrafage, finition, qualité, ...) depuis son `printTicket`, ou `settings/<imprimante>.xml` à côté du JSON. D'abord le ticket, puis recto verso/couleur/papier/bac du JSON par-dessus. Appliqué une fois par ticket (SHA256 sous `HKLM:\SOFTWARE\M365-Scripts\InstallPrinter\PrintTickets`), pour que les modifications ultérieures des utilisateurs ne soient pas écrasées à chaque exécution. Un ticket refusé par le pilote donne un avertissement et n'est réessayé que si le fichier change |

**Exemples**

```powershell
# Ce qui serait fait - rien n'est modifié
.\Install-Printer.ps1 -ConfigPath .\printers.json -CheckOnly

# Uniquement les imprimantes Office, en simulation, JSON directement depuis GitHub
.\Install-Printer.ps1 -ConfigPath https://raw.githubusercontent.com/contoso/printer-drivers/main/printers.json -Printer 'Office*' -WhatIf

# Premier démarrage ou déploiement (Custom Script Extension, Run Command, tâche de démarrage en SYSTEM)
powershell.exe -ExecutionPolicy Bypass -File C:\IT\Install-Printer.ps1 -ConfigPath https://raw.githubusercontent.com/contoso/printer-drivers/main/printers.json -Quiet

# Dépôt privé
$env:GITHUB_TOKEN = '<fine-grained token, Contents: read>'
.\Install-Printer.ps1 -ConfigPath \\fs01\it$\printers.json -Confirm:$false
```

**Installer au déploiement plutôt que dans l'image**

L'image reste sans pilotes ni imprimantes ; chaque nouvel hôte de session les reçoit lors de son déploiement, de sorte qu'une imprimante modifiée est une modification du JSON et non une nouvelle image. Exécutez le script une fois en SYSTEM via l'extension Azure Custom Script dans le Bicep de la VM (chaque hôte ajouté au pool l'exécute automatiquement), ou via Run Command sur un hôte qui existe déjà :

```bicep
// Custom Script Extension: runs once, as SYSTEM, when the VM is deployed
resource installPrinters 'Microsoft.Compute/virtualMachines/extensions@2024-07-01' = {
  parent: vm
  name: 'InstallPrinters'
  location: location
  properties: {
    publisher: 'Microsoft.Compute'
    type: 'CustomScriptExtension'
    typeHandlerVersion: '1.10'
    autoUpgradeMinorVersion: true
    settings: {
      fileUris: [
        'https://raw.githubusercontent.com/sjkanon/M365-Scripts/<commit>/scripts/Device/Printer/Install-Printer.ps1'
      ]
    }
    protectedSettings: {
      commandToExecute: 'powershell.exe -ExecutionPolicy Bypass -File Install-Printer.ps1 -ConfigPath https://raw.githubusercontent.com/contoso/printer-drivers/main/printers.json -Quiet'
    }
  }
}
```

```powershell
# Run Command: afterwards, on a VM that is already running
az vm run-command invoke -g <resource-group> -n <vm> --command-id RunPowerShellScript `
  --scripts '@Install-Printer.ps1' `
  --parameters 'ConfigPath=https://raw.githubusercontent.com/contoso/printer-drivers/main/printers.json'
```

- Faites pointer `fileUris` vers un **commit** plutôt que `main`, pour qu'un hôte déployé le mois prochain exécute le script que vous avez testé. Le JSON peut rester sur une branche : ce sont des données, entièrement validées avant tout changement.
- **Pas de `-Confirm:$false`** sur ces lignes de commande : une exécution sans console ne demande jamais rien, et via `-File` le commutateur arriverait comme le texte `'$false'` et arrêterait le script avant son démarrage.
- Une VM n'a qu'**une** extension Custom Script. Si le déploiement l'utilise déjà pour autre chose, utilisez plutôt un Run Command managé (`Microsoft.Compute/virtualMachines/runCommands`).
- Un jeton GitHub pour un dépôt de pilotes privé va dans `protectedSettings` (`-GitHubToken`), jamais dans `settings`, lisible sur la VM.
- Le code de sortie `1` fait échouer l'extension, si bien qu'un déploiement avec une imprimante non installée est visible dans le portail ; `Install-Printer.log` dans `-LogPath` indique laquelle.

**Uniquement des pilotes, pour Point and Print (serveur d'impression, Envoy)**

Sur un poste où les utilisateurs ne sont pas administrateurs, Windows n'autorise plus Point and Print à installer un pilote d'imprimante depuis KB5005652 (PrintNightmare, 2021). Un utilisateur qui connecte une imprimante partagée d'un serveur d'impression - lui-même, par un script d'ouverture de session ou par un outil comme [Envoy](https://github.com/j0eyv/Envoy) - reçoit une invite UAC ou une connexion en échec. La solution est d'installer le pilote à l'avance en tant que SYSTEM ; l'utilisateur connecte ensuite la file d'attente. Ne mettez **pas** `RestrictDriverInstallationToAdministrators` à `0` : cela rouvre la faille.

Ce script le fait avec un JSON sans imprimantes, chaque pilote marqué `"install": true` - voir [`drivers-only.example.json`](drivers-only.example.json). Deux choses doivent correspondre au serveur d'impression :

- **Le nom** (`name`), exactement comme `Get-PrinterDriver` l'affiche sur le serveur. Un autre nom est un autre pilote pour Windows, et il va quand même le chercher sur le serveur.
- **La version** (`version`). Si le serveur en a une plus récente, le poste veut la mettre à jour, ce qui demande à nouveau des droits d'administrateur. Quand vous mettez le pilote à jour sur le serveur, augmentez `version` dans le JSON et redéployez.

Comme application Win32 Intune : empaquetez `Install-Printer.ps1`, le JSON et les zips des pilotes (pour une source `path`) ensemble avec le Win32 Content Prep Tool.

| Paramètre | Valeur |
|---|---|
| Commande d'installation | `powershell.exe -ExecutionPolicy Bypass -File Install-Printer.ps1 -ConfigPath .\drivers.json -Quiet` |
| Commande de désinstallation | `cmd.exe /c exit 0` - les pilotes restent, comme avec `ensure: absent` |
| Comportement d'installation | Système |
| Détection | Le script ci-dessous, avec le hachage du JSON du paquet |
| Affectation | Le groupe d'appareils qui reçoit aussi les imprimantes |

```powershell
# Détection : installé avec exactement ce drivers.json. Calculez le hachage à l'empaquetage :
#   $t = Get-Content .\drivers.json -Raw -Encoding UTF8
#   -join ([Security.Cryptography.SHA256]::Create().ComputeHash([Text.Encoding]::UTF8.GetBytes($t)) | ForEach-Object { $_.ToString('X2') })
$expected = '<SHA256 de drivers.json>'
$marker = Get-ItemProperty -Path 'HKLM:\SOFTWARE\M365-Scripts\InstallPrinter' -Name ConfigSha256 -ErrorAction SilentlyContinue
if ($marker -and $marker.ConfigSha256 -eq $expected) { 'Installé'; exit 0 }
exit 1
```

Le script se relance en 64 bits (l'Intune Management Extension démarre en 32 bits), donc `sysnative` dans la commande n'est pas nécessaire. Chaque modification du JSON donne un autre hachage : Intune voit alors l'application comme non installée et la relance. Le registre ne retient que la dernière exécution réussie sur le poste ; si vous utilisez aussi le script pour des imprimantes TCP/IP, mettez tout dans un seul JSON, sinon deux applications écrasent la valeur de détection l'une de l'autre.

**Codes de sortie**

| Code | Signification |
|------|---------|
| `0` | Tout est conforme, ou l'installation a réussi |
| `1` | Échec (un pilote ou une imprimante qui n'a pas pu être installé, ou un JSON invalide) |
| `2` | Uniquement avec `-CheckOnly` : il y a du travail |

**Ce qui évite une exécution en échec**
- **Tout le JSON est vérifié avant toute action** : champs obligatoires, champs inconnus (une faute de frappe comme `adress` ou `loaction` est une erreur, pas ignorée en silence), noms en double, caractères refusés par Windows dans un nom d'imprimante, adresses IP/noms d'hôte, numéros de port, un `portName` contenant `[ ] * ?`, valeurs de `duplex`/`ensure`, un `paperSize` inconnu de Windows (avec les noms les plus proches), `true`/`false` écrits comme du texte, et deux imprimantes sur un même port avec des adresses différentes. Tous les problèmes sont listés d'un coup, et rien n'est modifié
- **Les imprimantes sont trouvées par leur nom exact** : `Get-Printer -Name` lit un nom comme un motif générique, si bien qu'une file comme `Bureau [A3]` n'était jamais trouvée et était ajoutée à nouveau à chaque exécution. Les imprimantes sont désormais recherchées, modifiées et supprimées par leur nom exact
- **L'INF est vérifié avant que pnputil le voie** : classe imprimante, une section pour cette architecture (un paquet uniquement x86 sur un serveur x64 est signalé comme tel), le nom exact du pilote parmi les modèles déclarés — avec, dans l'erreur, les noms qu'il déclare *réellement*, les plus proches d'abord — et un catalogue signé pour cette architecture
- **Les téléchargements sont vérifiés** : une page de blocage de proxy, un portail de connexion ou une erreur GitHub enregistrés en `.zip` sont refusés, de même qu'un fichier qui n'est ni un zip ni un cab ; 1 Go libre est exigé avant tout téléchargement
- **Une seule exécution à la fois** : une tâche de démarrage et un job RMM qui se chevauchent s'attendent via un verrou à l'échelle de la machine (jusqu'à `-WaitSeconds`) au lieu d'installer deux fois le même pilote. Cela vaut aussi entre une exécution en tant que SYSTEM et une exécution lancée à la main par un administrateur. Une exécution interrompue à mi-chemin est détectée et la suivante reprend à partir de ce qu'elle a laissé
- **Le spouleur** : au premier démarrage, il est démarré et attendu jusqu'à ce qu'il réponde vraiment, pas seulement jusqu'à ce qu'il indique Running. S'il s'arrête ou se bloque pendant une installation — fréquent juste après l'arrivée d'un pilote de fabricant —, il est redémarré et cette étape est retentée une fois. Il n'est volontairement *pas* redémarré après chaque pilote, comme le font certains scripts publiés : sur un hôte de session en service, cela interrompt l'impression de tout le monde
- **Le JSON d'une URL est mis en cache** dans `-WorkingDir`. Si l'URL est injoignable, la dernière copie valide est utilisée avec un avertissement, pour qu'un hôte qui démarre pendant une panne de GitHub garde ses imprimantes
- **Le code du fabricant est isolé** : la lecture et l'écriture des paramètres d'impression par défaut s'exécutent dans un job avec délai, car certains pilotes universels s'y bloquent
- **Les paramètres qu'un pilote n'accepte pas ne sont pas réessayés sans fin** : après avoir défini le recto verso, la couleur, le format de papier ou le bac, le script les relit. Ce que le pilote n'a pas accepté (la couleur sur une imprimante monochrome, un bac qu'il ignore) est signalé une fois et enregistré sous `HKLM:\SOFTWARE\M365-Scripts\InstallPrinter\RefusedSettings`, afin que les exécutions suivantes - et `-CheckOnly` - ne le comptent plus comme du travail. Une nouvelle valeur dans le JSON, un autre pilote ou `-Force` le réessaie
- **Un package fabricant avec un INF défectueux** : un INF vide ou illisible parmi les dizaines d'un package universel est ignoré au lieu de faire échouer le pilote. La sortie de pnputil et expand.exe sur stderr n'interrompt plus l'appel dans Windows PowerShell 5.1 avant la lecture du code de sortie
- **Un pilote en échec n'arrête pas les autres** : ses imprimantes sont ignorées et signalées, toutes les autres sont installées, et le code de sortie est `1`. Les fichiers téléchargés du pilote en échec sont conservés pour analyse ; après une installation réussie, ils sont supprimés (le magasin de pilotes garde sa propre copie)
- **Une adresse modifiée** est appliquée : avec les noms de port par défaut, l'imprimante passe au nouveau port `IP_<address>` et l'ancien est supprimé dès qu'il n'est plus utilisé ; un port nommé utilisé uniquement par cette imprimante est reconstruit sur place. Un port partagé avec d'autres imprimantes n'est pas modifié à leur insu
- **Détection** : une exécution sans erreur écrit `ConfigSha256`, `ConfigPath`, `LastSuccess` et `Printers` sous `HKLM:\SOFTWARE\M365-Scripts\InstallPrinter`. Une règle de détection Intune ou une condition RMM peut comparer ce hachage à celui du JSON, et distinguer « installé avec la configuration actuelle » de « installé avec celle du mois dernier »
- **Tout est journalisé** dans `Install-Printer.log` dans `-LogPath`, même quand l'exécution échoue tôt, pour pouvoir relire après coup un premier démarrage sans surveillance

**Remarques**
- **Après une golden image :** exécutez-le en SYSTEM depuis l'extension Azure Custom Script, une tâche planifiée au démarrage intégrée à l'image, `SetupComplete.cmd`, Intune ou un RMM. Si le spouleur d'impression n'a pas encore démarré, le script le démarre et l'attend. Les téléchargements qui échouent sur le DNS ou un délai d'attente sont retentés avec un délai croissant, dans la limite de `-WaitSeconds`. Un 401/403/404 échoue aussitôt, car attendre n'y change rien. Un spouleur *désactivé* par l'image (durcissement PrintNightmare) est signalé, pas réactivé en silence
- Les imprimantes sont créées pour toute la machine, donc sur un hôte de session RDS/AVD chaque utilisateur les voit. Aucune étape Point and Print par utilisateur n'intervient, donc la restriction `RestrictDriverInstallationToAdministrators` (KB5005652) ne s'applique pas — le pilote est installé par un administrateur/SYSTEM
- **GitHub :** les métadonnées de la release et la liste du dossier passent par l'API (une ou deux requêtes par pilote). Sans jeton, les fichiers eux-mêmes viennent du lien de téléchargement de la release et de `raw.githubusercontent.com` — aucun des deux ne compte dans les 60 requêtes API par heure que GitHub autorise par IP publique, donc un pool d'hôtes démarrant derrière un même NAT n'épuise pas la limite. Avec un jeton, tout passe par l'API, ce qu'exige un dépôt privé. Un dépôt privé répond 404 sans jeton, et le message d'erreur le dit. Un dépôt trop grand pour une seule liste d'arborescence, ou un fichier stocké via Git LFS, est refusé plutôt que téléchargé à moitié — publiez alors le pilote comme asset de release
- Seuls les paquets de pilotes à base d'INF sont pris en charge. Un programme d'installation `.exe` du fabricant ne l'est pas — extrayez le paquet (la plupart des fabricants proposent un zip « driver only ») et placez-le dans le dépôt. Le catalogue (`.cat`) doit porter une signature valide
- Les codes de sortie `pnputil` `0`, `259` (aucun périphérique en attente — normal pour les imprimantes), `3010` et `1641` (redémarrage) comptent comme une réussite. Pour tout autre code, le message renvoie à `C:\Windows\INF\setupapi.dev.log`
- Il n'existe pas de `Set-PrinterPort` : un port qui existe déjà pour une autre adresse est signalé, pas recréé, car d'autres imprimantes peuvent l'utiliser. Donnez à l'imprimante son propre `portName`
- `Set-PrintConfiguration` exécute le code propre au pilote du fabricant et se bloque avec certains pilotes universels ; il s'exécute donc dans un job avec un délai de 2 minutes. Un échec à cet endroit est un avertissement — l'imprimante est installée malgré tout
- Un `-WorkingDir` ou `-LogPath` relatif est rendu absolu par rapport au dossier courant au démarrage, et une exécution avec `-NonInteractive` ne demande jamais de confirmation (auparavant, `Read-Host` y échouait)
- L'imprimante par défaut est un réglage par utilisateur et n'est volontairement pas gérée : en SYSTEM, il n'y a pas d'utilisateur pour qui la définir
- Lancé en 32 bits (Intune Management Extension, certains agents RMM), le script se relance en 64 bits, car `pnputil` n'existe pas sous SysWOW64. Lancé à la main sans élévation, il la demande
- Variables de script NinjaOne : `configPath`, `printer`, `githubToken`, `workingDir`, `logPath`, `waitSeconds`, `proxy`, et les cases à cocher `checkOnly`, `whatIf`, `quiet`, `force`, `skipSignatureCheck`, `applyPermissions`, `applySettings`
- `-CheckOnly` sert de contrôle de santé pour une condition RMM ou une tâche de détection planifiée : le code de sortie `2` signifie que l'appareil ne correspond pas au JSON

---

### Export-Printer.ps1

L'inverse de `Install-Printer.ps1` : lit les imprimantes de cette machine et écrit un zip, par défaut `C:\Temp\PrinterExport_<ordinateur>_<yyyyMMdd-HHmmss>.zip`. Rien n'est modifié sur la machine.

| Dans le zip | Contenu |
|-------------|---------|
| `printers.json` | Les imprimantes et leurs paramètres au format d'Install-Printer : pilote, adresse, nom/numéro de port, file LPR, SNMP, emplacement, commentaire, partage, recto verso, couleur, format de papier, bac par défaut (`inputBin`) et autorisations. Chaque pilote pointe vers son propre zip à côté (`"type": "path"`, `drivers/<nom>.zip`) |
| `drivers\<nom du pilote>.zip` | Le package de pilote complet tel que le magasin de pilotes le conserve : INF, catalogue signé et binaires - ce à partir de quoi `pnputil` installe. Les pilotes fournis avec Windows (`ntprint.inf`, `prnms*.inf`) ne sont pas copiés |
| `settings\<imprimante>.xml` | Le ticket d'impression par défaut complet de chaque imprimante, y compris chaque paramètre du fabricant que les champs JSON ne couvrent pas. Le `printTicket` de l'imprimante pointe vers lui ; Install-Printer l'applique avec `-ApplySettings` |
| `inventory.json` | Tout ce qui a été lu, aussi pour les imprimantes que le JSON ne peut pas décrire (WSD, USB, PDF, OneNote, fax, connexions à un serveur d'impression), avec la raison de leur absence de `printers.json` et le `PermissionSDDL` brut |
| `<ordinateur>.printerExport` | Uniquement avec `-PrintBrm` : la sauvegarde Printer Migration propre à Windows |

Sur la machine cible : `.\Install-Printer.ps1 -ConfigPath <le zip> -CheckOnly`, puis sans `-CheckOnly` - le zip tel quel (local, UNC ou une URL), ou décompressé sur un partage, dans un dépôt GitHub ou un conteneur Azure Storage avec `-ConfigPath` pointant vers son `printers.json`. Les chemins relatifs des pilotes sont résolus par rapport à l'emplacement du JSON. Les dossiers de pilotes d'un export plus ancien ne fonctionnent que depuis le disque : en https, un dossier ne peut pas être téléchargé.

**Paramètres**

| Paramètre | Description |
|-----------|-------------|
| `-Printer` | Uniquement ces imprimantes (noms, caractères génériques autorisés). Par défaut : toutes |
| `-OutputPath` | Dossier du zip (par défaut : `C:\Temp`), créé s'il manque |
| `-NoDriver` | Paramètres seulement, sans fichiers de pilote - `printers.json` ne liste alors aucun pilote, la cible doit donc déjà les avoir |
| `-PrintBrm` | Faire aussi une sauvegarde `PrintBrm.exe -b` et la mettre dans le zip. Nécessite les droits administrateur |

**Exemples**

```powershell
# Toutes les imprimantes, leurs paramètres et pilotes vers C:\Temp
.\Export-Printer.ps1

# Uniquement les imprimantes Office, paramètres seulement
.\Export-Printer.ps1 -Printer 'Office*' -NoDriver

# Aussi une sauvegarde PrintBrm, le zip sur un partage
.\Export-Printer.ps1 -PrintBrm -OutputPath \\fs01\it$\exports
```

**Remarques**
- Seules les imprimantes TCP/IP (Standard TCP/IP Port) vont dans `printers.json`, car c'est ce qu'Install-Printer crée. Une imprimante qu'il refuserait - un nom avec `\ , !`, une adresse qui n'est ni une adresse IP ni un nom d'hôte - est signalée et reste uniquement dans `inventory.json`
- Une imprimante sur un moniteur de port du fabricant (EpsonNet Print, IPP) dont le nom de port contient l'adresse - `10.1.50.235:`, `http://10.0.5.20:631/ipp` - est exportée comme port Standard TCP/IP (RAW 9100) vers cette adresse, avec son pilote et ses paramètres, un avertissement et une note dans sa `description` : ce moniteur de port n'existe que là où le logiciel du fabricant est installé. Imprimez une page de test sur la cible
- Les champs ne sont écrits que lorsqu'ils diffèrent des valeurs par défaut d'Install-Printer (port `IP_<adresse>`, port 9100, SNMP désactivé), si bien que le fichier se lit comme écrit à la main
- Les autorisations ne sont exportées que si elles diffèrent du défaut Windows (Everyone peut imprimer). Administrators, SYSTEM, CREATOR OWNER et les identités d'application sont omis, car Install-Printer les garde toujours. De même pour « manage » du compte avec lequel la file a été créée : Windows l'accorde au créateur, il est donc omis quand ce compte est membre du groupe local Administrators (directement ou via un groupe de domaine), ou est un compte local qui n'existe plus (le compte d'installation d'une image). Une file sans rien d'autre que Everyone qui imprime n'a alors aucune `permissions`. Les groupes connus sont écrits sous leur nom anglais, un utilisateur ou groupe Entra ID par son SID (un `AzureAD\nom` ne se résout nulle part ailleurs), un compte local de cette machine avec un avertissement
- Les paramètres d'impression sont lus dans un job avec un délai de 60 secondes, car certains pilotes universels se bloquent dans `Get-PrintConfiguration` ; un échec y est un avertissement et l'imprimante est exportée sans eux
- Les droits administrateur ne sont pas nécessaires, sauf pour `-PrintBrm`. Lancé en 32 bits, le script se relance en 64 bits, car le magasin de pilotes n'est pas visible depuis SysWOW64
- Variables de script NinjaOne : `printer`, `outputPath`, et les cases à cocher `noDriver`, `printBrm`

---

### New-PrinterGroup.ps1

Transforme une matrice imprimantes x utilisateurs - copiée depuis Excel - en un groupe de sécurité par imprimante, dans **Active Directory** ou **Entra ID**, nommé `<Prefix><nom de l'imprimante>` sans espaces (`Office - Duplex` → `SG-U-PRINTM-Office-Duplex`), et y ajoute les utilisateurs cochés. Avec `-ConfigPath`, il écrit chaque groupe dans l'entrée de cette imprimante dans `printers.json` sous la forme `"permissions": [ { "principal": <le groupe>, "access": "print" } ]`, si bien qu'`Install-Printer.ps1` autorise ce groupe à imprimer et retire ce droit à Everyone ; les entrées `manage` sont conservées. Aperçu par défaut ; `-Apply` modifie l'annuaire et le fichier.

**AD ou Entra ID** - une ACL d'imprimante est vérifiée contre le jeton de connexion Windows de l'utilisateur, le groupe doit donc être l'un de ceux que ce jeton contient :

| | Les utilisateurs se connectent avec | Groupes | Dans `printers.json` |
|---|---|---|---|
| `-Directory AD` | un compte AD : serveur ou hôte de session joint au domaine ou hybride, serveur d'impression classique | créés dans `-OU` - choisissez-en une qu'Entra Connect synchronise, ils apparaissent aussi dans Entra ID | `DOMAINE\SG-U-PRINTM-...` |
| `-Directory Entra` | un compte Entra ID sur un appareil joint à Entra | groupes cloud | leur SID `S-1-12-1-...`, calculé à partir de l'ID d'objet |
| `-Directory Entra -AdWriteback` | un compte AD (hybride), mais les groupes sont gérés dans Entra ID | groupes cloud qu'Entra Cloud Sync provisionne dans AD (« Microsoft Entra ID to AD sync ») | la copie AD, `DOMAINE\<son sAMAccountName>` |

Dans un environnement hybride, c'est `-Directory AD` : un groupe cloud n'atteint jamais le jeton d'une connexion AD, et la file refuserait tout le monde. `-Directory Entra` avertit quand les utilisateurs de la matrice sont synchronisés depuis AD. Dans les deux cas, un nouveau membre obtient l'accès à sa prochaine connexion.

La matrice : première colonne les noms d'imprimante, ligne d'en-tête les utilisateurs (nom d'affichage, UPN, ou `DOMAINE\compte` pour AD), toute cellule non vide (`x`) signifie un accès. Séparée par tabulation, point-virgule ou virgule ; un en-tête sans la cellule vide en haut à gauche, comme Excel le copie, convient. `Nom (SERVICE)` correspond aussi au nom d'affichage `Nom`. Un nom qui ne correspond à aucun utilisateur, ou à plusieurs, est signalé et ignoré.

**Paramètres**

| Paramètre | Description |
|-----------|-------------|
| `-MatrixPath` | Le fichier de matrice |
| `-Directory` | `AD` ou `Entra` (par défaut) |
| `-OU` | AD : nom distinctif de l'OU des nouveaux groupes. Obligatoire dès qu'un groupe doit être créé |
| `-AdWriteback` | Entra : les groupes arrivent dans AD via Cloud Sync ; met leurs copies AD dans `printers.json` et vérifie que les membres sont arrivés. Nécessite Graph (PowerShell 7) et le module ActiveDirectory sur la même machine jointe au domaine |
| `-Prefix` | Préfixe des noms de groupe (par défaut : `SG-U-PRINTM-`). AD limite un nom de groupe à 64 caractères ; un nom plus long arrête l'exécution avant toute modification |
| `-ConfigPath` | `printers.json` dans lequel écrire les autorisations. Les entrées `manage`/`manageDocuments` sont conservées, `Everyone` et les autres entrées `print` remplacées ; un `.bak` est écrit d'abord. Un groupe n'est écrit qu'une fois qu'il existe - Install-Printer refuse de créer une file dont le groupe ne se résout pas. Install-Printer ne les applique qu'avec `-ApplyPermissions` |
| `-RemoveExtraMembers` | Retirer aussi les membres que la matrice ne coche pas (par défaut : signalés, laissés en place) |
| `-TenantId` | Entra : tenant cible ; `-TenantId` vaut par défaut le tenant client GDAP (`$global:cid` / `$env:M365_CUSTOMER_TENANTID`) |
| `-Apply` | Créer les groupes, modifier les membres, écrire le JSON. Sans : rapport uniquement |

**Exemples**

```powershell
# Hybride / sur site : ce qui serait créé dans AD
.\New-PrinterGroup.ps1 -MatrixPath .\printer-matrix.tsv -Directory AD

# Créer les groupes AD et en faire le droit d'impression des files
.\New-PrinterGroup.ps1 -MatrixPath .\printer-matrix.tsv -Directory AD -OU 'OU=Printers,OU=Groups,DC=contoso,DC=local' -ConfigPath .\printers.json -Apply

# Appareils joints à Entra : groupes cloud
.\New-PrinterGroup.ps1 -MatrixPath .\printer-matrix.tsv -TenantId contoso.com -ConfigPath .\printers.json -Apply
```

**Remarques**
- **Cloud Sync pour `-AdWriteback`** : mettez les groupes dans l'étendue de la configuration (groupes sélectionnés, ou tous les groupes avec un filtre tel que `displayName` REGEX MATCH `^SG-U-PRINTM-`) ; activez **Provision membership to on-premises users** - désactivé par défaut, et sans lui les copies AD restent vides ; et ajoutez un mappage `sAMAccountName` (p. ex. `[displayName]`), sinon la copie AD reçoit un nom aléatoire - cela fonctionne, mais se lit mal dans une ACL. La copie AD est trouvée par `displayName` et son `msDS-ExternalDirectoryObjectId` ; un groupe pas encore réécrit est signalé et laissé hors du JSON - relancez après le prochain cycle de provisionnement
- **Où** : l'exécution nomme d'abord la cible - le domaine AD et le contrôleur de domaine utilisé (l'émulateur PDC, pour qu'un groupe tout juste créé soit là quand les membres sont ajoutés), ou le tenant Entra - et `-Apply` demande confirmation avant toute création (`-Confirm:$false` saute cette question). Sans `-TenantId`, Entra utilise le client GDAP, sinon le tenant auquel vous vous connectez, ou celui d'une session Graph déjà ouverte dans cette fenêtre
- `-Directory AD` nécessite le module ActiveDirectory (RSAT) sur une machine jointe au domaine et fonctionne sous Windows PowerShell 5.1 ; `-Directory Entra` nécessite PowerShell 7 et Microsoft Graph (`Group.ReadWrite.All`, `User.Read.All`)
- `-Directory Entra` n'utilise pas `Connect-M365.ps1` : la connexion (GDAP ou un compte administrateur ordinaire) se fait au préalable. Une session Graph existante pour le tenant cible est réutilisée ; sinon le script se connecte lui-même de manière interactive avec `Connect-MgGraph` (par exemple en tant que `admin@tenant.onmicrosoft.com`) et se déconnecte à la fin
- Gardez la matrice hors de ce dépôt : elle nomme de vraies personnes. Le dossier `local/`, ignoré par git, convient très bien
