<#
.SYNOPSIS
    Intune Win32-app install script voor RustDesk met een eigen server (machine-breed, onbemand).

.DESCRIPTION
    "Install command" van een Intune Win32-app; Deploy-RustDeskIntune.ps1 pakt dit script in,
    samen met rustdesk.msi en rustdesk.config.json. Draait als SYSTEM en doet dit:

      1. RustDesk installeren of bijwerken (MSI, stil, zonder printerdriver en bureaubladicoon).
      2. De eigen server en diens publieke sleutel instellen, en alleen het vaste wachtwoord
         toestaan (geen eenmalig wachtwoord op het scherm).
      3. Een nieuw willekeurig wachtwoord van 24 tekens zetten: elk apparaat een eigen.
      4. RustDesk-ID en wachtwoord op het apparaat versleutelen (RSA-OAEP) met de publieke sleutel
         uit de configuratie en via https afleveren bij ReportUrl. Alleen de houder van de
         privésleutel kan ze lezen; ze staan in geen enkele log en niet in Intune.

    Mislukt een stap, dan eindigt het script met 1 en probeert Intune het later opnieuw; er wordt
    dan een nieuw wachtwoord gemaakt. De markering voor detectie wordt pas gezet als het
    afleveren gelukt is: "geïnstalleerd" betekent dus ook "ID en wachtwoord zijn ontvangen".

    Install command:
        %SystemRoot%\Sysnative\WindowsPowerShell\v1.0\powershell.exe -ExecutionPolicy Bypass -File Install-RustDesk-Intune.ps1

.PARAMETER ConfigFile
    Configuratiebestand naast dit script (standaard: rustdesk.config.json).

.NOTES
    Logt naar %ProgramData%\RustDeskDeploy\install.log (zonder wachtwoord).
    Beperking van RustDesk: het wachtwoord gaat als opdrachtregelargument naar rustdesk.exe en is
    dus een ogenblik zichtbaar voor beheerders, en in procesauditing die opdrachtregels vastlegt.
#>

[CmdletBinding()]
param(
    [string]$ConfigFile = 'rustdesk.config.json'
)

$ErrorActionPreference = 'Stop'

$logDir = Join-Path $env:ProgramData 'RustDeskDeploy'
New-Item -ItemType Directory -Path $logDir -Force | Out-Null
$logFile = Join-Path $logDir 'install.log'
$markerPath = 'HKLM:\SOFTWARE\RustDeskDeploy'

function Write-Log {
    param([string]$Message)
    $line = "$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss') $Message"
    Add-Content -Path $logFile -Value $line -Encoding UTF8
    Write-Host $line
}

function New-RandomPassword {
    # Zonder tekens die op elkaar lijken (0/O, 1/l/I). Bytes buiten het bereik worden overgeslagen,
    # anders komen sommige tekens vaker voor.
    param([int]$Length = 24)
    $chars = 'ABCDEFGHJKLMNPQRSTUVWXYZabcdefghijkmnopqrstuvwxyz23456789'
    $limit = 256 - (256 % $chars.Length)
    $rng = [System.Security.Cryptography.RandomNumberGenerator]::Create()
    try {
        $result = New-Object System.Text.StringBuilder
        $buffer = New-Object byte[] 1
        while ($result.Length -lt $Length) {
            $rng.GetBytes($buffer)
            if ($buffer[0] -lt $limit) { [void]$result.Append($chars[$buffer[0] % $chars.Length]) }
        }
        return $result.ToString()
    } finally { $rng.Dispose() }
}

function Protect-Report {
    # RSA-OAEP (SHA-1): de sterkste OAEP-variant die Windows PowerShell 5.1 zonder extra's kan.
    param([string]$Text, [string]$Modulus, [string]$Exponent)
    $rsa = New-Object System.Security.Cryptography.RSACryptoServiceProvider
    try {
        $rsa.PersistKeyInCsp = $false
        $key = New-Object System.Security.Cryptography.RSAParameters
        $key.Modulus = [Convert]::FromBase64String($Modulus)
        $key.Exponent = [Convert]::FromBase64String($Exponent)
        $rsa.ImportParameters($key)
        return [Convert]::ToBase64String($rsa.Encrypt([System.Text.Encoding]::UTF8.GetBytes($Text), $true))
    } finally { $rsa.Dispose() }
}

function Invoke-RustDesk {
    # rustdesk.exe is een GUI-programma: zonder Start-Process -Wait wacht PowerShell er niet op,
    # en de uitvoer komt alleen via een bestand terug.
    param([string]$Exe, [string[]]$Arguments, [int]$TimeoutSeconds = 60)
    $out = [System.IO.Path]::GetTempFileName()
    try {
        $proc = Start-Process -FilePath $Exe -ArgumentList $Arguments -WindowStyle Hidden -PassThru -RedirectStandardOutput $out
        if (-not $proc.WaitForExit($TimeoutSeconds * 1000)) {
            try { $proc.Kill() } catch { }
            throw "rustdesk.exe $($Arguments[0]) reageerde niet binnen $TimeoutSeconds seconden."
        }
        # Leeg bestand: Get-Content geeft dan niets terug, ook niet na [string]; daarom aanhalingstekens
        return "$(Get-Content -Path $out -Raw)".Trim()
    } finally { Remove-Item -Path $out -Force -ErrorAction SilentlyContinue }
}

function Set-RustDeskOption {
    param([string]$Exe, [string]$Name, [string]$Value)
    [void](Invoke-RustDesk -Exe $Exe -Arguments '--option', $Name, $Value)
    $actual = Invoke-RustDesk -Exe $Exe -Arguments '--option', $Name
    if ($actual -ne $Value) { throw "Instelling $Name is '$actual' in plaats van '$Value'." }
}

try {
    Write-Log '=== Start RustDesk install ==='
    $scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
    $config = Get-Content -Path (Join-Path $scriptDir $ConfigFile) -Raw | ConvertFrom-Json
    foreach ($name in 'Server', 'ServerKey', 'ReportUrl', 'ReportToken', 'ReportKeyModulus', 'ReportKeyExponent') {
        if (-not $config.$name) { throw "'$name' ontbreekt in $ConfigFile." }
    }
    if ($config.ReportUrl -notlike 'https://*') { throw 'ReportUrl moet met https:// beginnen.' }

    # 1. Installeren of bijwerken
    $msi = Join-Path $scriptDir 'rustdesk.msi'
    $msiArgs = "/i `"$msi`" /qn /norestart CREATESTARTMENUSHORTCUTS=1 CREATEDESKTOPSHORTCUTS=0 INSTALLPRINTER=0 /l*v `"$logDir\msi.log`""
    $proc = Start-Process -FilePath 'msiexec.exe' -ArgumentList $msiArgs -Wait -PassThru
    if ($proc.ExitCode -notin 0, 3010, 1641) { throw "msiexec eindigde met code $($proc.ExitCode); zie msi.log." }
    Write-Log "MSI verwerkt (code $($proc.ExitCode))."

    $exe = Join-Path $env:ProgramFiles 'RustDesk\rustdesk.exe'
    if (-not (Test-Path $exe)) { throw "$exe niet gevonden na de installatie." }
    if (-not (Get-Service -Name 'RustDesk' -ErrorAction SilentlyContinue)) {
        [void](Invoke-RustDesk -Exe $exe -Arguments '--install-service')
    }
    for ($i = 0; $i -lt 30; $i++) {
        $service = Get-Service -Name 'RustDesk' -ErrorAction SilentlyContinue
        if ($service -and $service.Status -eq 'Running') { break }
        if ($service) { Start-Service -Name 'RustDesk' -ErrorAction SilentlyContinue }
        Start-Sleep -Seconds 2
    }
    if (-not $service -or $service.Status -ne 'Running') { throw 'De service RustDesk start niet.' }

    # 2. Eigen server; de service moet eerst antwoorden, anders gaan instellingen verloren
    $applied = $false
    for ($i = 0; $i -lt 15 -and -not $applied; $i++) {
        try {
            Set-RustDeskOption -Exe $exe -Name 'custom-rendezvous-server' -Value $config.Server
            $applied = $true
        } catch { $lastError = $_.Exception.Message; Start-Sleep -Seconds 3 }
    }
    if (-not $applied) { throw "De RustDesk-service neemt geen instellingen aan: $lastError" }
    Set-RustDeskOption -Exe $exe -Name 'key' -Value $config.ServerKey
    Set-RustDeskOption -Exe $exe -Name 'verification-method' -Value 'use-permanent-password'
    Set-RustDeskOption -Exe $exe -Name 'approve-mode' -Value 'password'
    Write-Log "Server ingesteld: $($config.Server)."

    # 3. Wachtwoord
    $password = New-RandomPassword
    $result = ''
    for ($i = 0; $i -lt 20 -and $result -notlike '*Done!*'; $i++) {
        # Kort na de installatie kan het serverproces, dat het wachtwoord bewaart, nog ontbreken
        if ($i) { Start-Sleep -Seconds 3 }
        $result = Invoke-RustDesk -Exe $exe -Arguments '--password', $password
    }
    if ($result -notlike '*Done!*') { throw "Wachtwoord zetten mislukt: $($result.Replace($password, '***'))" }

    # 4. ID ophalen en alles versleuteld afleveren
    $id = ''
    for ($i = 0; $i -lt 20 -and $id -notmatch '^\d{6,}$'; $i++) {
        if ($i) { Start-Sleep -Seconds 3 }
        $id = (Invoke-RustDesk -Exe $exe -Arguments '--get-id') -replace '\s', ''
    }
    if ($id -notmatch '^\d{6,}$') { throw 'Geen RustDesk-ID gekregen.' }
    $report = @{ id = $id; ww = $password } | ConvertTo-Json -Compress
    $body = @{
        token = $config.ReportToken
        pc    = $env:COMPUTERNAME
        data  = Protect-Report -Text $report -Modulus $config.ReportKeyModulus -Exponent $config.ReportKeyExponent
    } | ConvertTo-Json -Compress
    [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
    for ($i = 1; ; $i++) {
        try {
            [void](Invoke-RestMethod -Uri $config.ReportUrl -Method Post -Body $body -ContentType 'application/json' -TimeoutSec 30)
            break
        } catch {
            if ($i -ge 5) { throw "Afleveren mislukt: $($_.Exception.Message)" }
            Start-Sleep -Seconds (10 * $i)
        }
    }

    New-Item -Path $markerPath -Force | Out-Null
    Set-ItemProperty -Path $markerPath -Name 'Server' -Value $config.Server
    Set-ItemProperty -Path $markerPath -Name 'Reported' -Value (Get-Date -Format 'yyyy-MM-dd HH:mm:ss')
    Write-Log "ID $id en wachtwoord versleuteld afgeleverd."
    Write-Log '=== Install script succesvol afgerond ==='
    exit 0
}
catch {
    Write-Log "FOUT: $($_.Exception.Message)"
    exit 1
}
