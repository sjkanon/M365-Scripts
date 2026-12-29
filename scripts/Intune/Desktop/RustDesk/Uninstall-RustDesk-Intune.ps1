<#
.SYNOPSIS
    Intune Win32-app uninstall script voor RustDesk.

.DESCRIPTION
    Verwijdert de MSI-installatie van RustDesk, de instellingen van de service (ID, wachtwoord,
    server) en de markering voor detectie. Logt naar %ProgramData%\RustDeskDeploy\uninstall.log.
#>

$ErrorActionPreference = 'Stop'
$logDir = Join-Path $env:ProgramData 'RustDeskDeploy'
New-Item -ItemType Directory -Path $logDir -Force | Out-Null

function Write-Log {
    param([string]$Message)
    $line = "$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss') $Message"
    Add-Content -Path (Join-Path $logDir 'uninstall.log') -Value $line -Encoding UTF8
    Write-Host $line
}

try {
    # Alleen de MSI (productcode als sleutelnaam); DisplayName exact, om niets anders te raken
    $products = @(Get-ChildItem 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall' |
        Where-Object { $_.PSChildName -match '^\{[0-9A-Fa-f-]{36}\}$' -and $_.GetValue('DisplayName') -eq 'RustDesk' })
    foreach ($product in $products) {
        $proc = Start-Process -FilePath 'msiexec.exe' -ArgumentList "/x $($product.PSChildName) /qn /norestart" -Wait -PassThru
        if ($proc.ExitCode -notin 0, 3010, 1641, 1605) { throw "msiexec eindigde met code $($proc.ExitCode)." }
        Write-Log "RustDesk $($product.GetValue('DisplayVersion')) verwijderd."
    }
    if (-not $products) { Write-Log 'Geen MSI-installatie van RustDesk gevonden.' }
    $serviceConfig = Join-Path $env:SystemRoot 'ServiceProfiles\LocalService\AppData\Roaming\RustDesk'
    if (Test-Path $serviceConfig) { Remove-Item -Path $serviceConfig -Recurse -Force }
    if (Test-Path 'HKLM:\SOFTWARE\RustDeskDeploy') { Remove-Item -Path 'HKLM:\SOFTWARE\RustDeskDeploy' -Recurse -Force }
    exit 0
}
catch {
    Write-Log "FOUT: $($_.Exception.Message)"
    exit 1
}
