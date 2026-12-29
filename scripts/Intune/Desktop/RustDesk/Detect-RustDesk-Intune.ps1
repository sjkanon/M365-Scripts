<#
.SYNOPSIS
    Intune Win32-app custom detection script voor RustDesk met een eigen server.

.DESCRIPTION
    "Geïnstalleerd" (exit 0 + stdout) als rustdesk.exe en de service er zijn én het install script
    ID en wachtwoord heeft afgeleverd (markering in HKLM:\SOFTWARE\RustDeskDeploy). Een met de hand
    geïnstalleerde RustDesk telt dus niet mee: die krijgt de eigen server en een nieuw wachtwoord.
    Bewust zonder versiecontrole: Intune installeert opnieuw zodra de inhoud van de app wijzigt.
    64-bit uitvoeren.
#>

$exe = Join-Path $env:ProgramFiles 'RustDesk\rustdesk.exe'
$marker = Get-ItemProperty -Path 'HKLM:\SOFTWARE\RustDeskDeploy' -ErrorAction SilentlyContinue
if ((Test-Path $exe) -and (Get-Service -Name 'RustDesk' -ErrorAction SilentlyContinue) -and $marker.Reported) {
    Write-Output "RustDesk aanwezig, gemeld op $($marker.Reported)."
    exit 0
}
exit 1
