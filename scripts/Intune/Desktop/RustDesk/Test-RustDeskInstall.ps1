<#
.SYNOPSIS
    Test van de RustDesk-installer op een wegwerp-Windows (GitHub Actions): installeren, afleveren, detectie, verwijderen.

.DESCRIPTION
    Zet een https-ontvangstpunt op localhost met een zelfgemaakt certificaat en een eigen RSA-sleutel,
    draait Install-RustDesk-Intune.ps1 in Windows PowerShell 5.1 en controleert wat er aankomt.
    Niet op een gewone pc draaien: het installeert RustDesk en vertrouwt tijdelijk een testcertificaat.
#>
[CmdletBinding()]
param([string]$Version = '1.5.5')
$ErrorActionPreference = 'Stop'
if (-not $env:GITHUB_ACTIONS) { throw 'Alleen bedoeld voor GitHub Actions.' }
function Assert { param($Condition, [string]$Text) if (-not $Condition) { throw "MISLUKT: $Text" }; Write-Host "ok    $Text" }

$work = Join-Path $env:RUNNER_TEMP 'rustdesk-test'
New-Item -ItemType Directory -Path $work -Force | Out-Null
Copy-Item (Join-Path $PSScriptRoot '*.ps1') $work
$release = Invoke-RestMethod "https://api.github.com/repos/rustdesk/rustdesk/releases/tags/$Version" -Headers @{ Authorization = "Bearer $env:GITHUB_TOKEN" }
$asset = $release.assets | Where-Object name -eq "rustdesk-$Version-x86_64.msi"
Invoke-WebRequest $asset.browser_download_url -OutFile "$work\rustdesk.msi"
Assert ((Get-FileHash "$work\rustdesk.msi").Hash -eq $asset.digest.Substring(7)) 'SHA-256 van de MSI'
$signature = Get-AuthenticodeSignature "$work\rustdesk.msi"
Assert ($signature.Status -eq 'Valid') "handtekening van de MSI ($($signature.SignerCertificate.Subject))"

$tlsKey = [Security.Cryptography.RSA]::Create(2048)
$request = [Security.Cryptography.X509Certificates.CertificateRequest]::new('CN=localhost', $tlsKey, 'SHA256', [Security.Cryptography.RSASignaturePadding]::Pkcs1)
$san = [Security.Cryptography.X509Certificates.SubjectAlternativeNameBuilder]::new()
$san.AddDnsName('localhost')
$request.CertificateExtensions.Add($san.Build())
$cert = $request.CreateSelfSigned([DateTimeOffset]::UtcNow.AddHours(-1), [DateTimeOffset]::UtcNow.AddDays(1))
[IO.File]::WriteAllText("$work\ca.cer", $cert.ExportCertificatePem())
[IO.File]::WriteAllText("$work\tls.pem", $cert.ExportCertificatePem() + "`n" + $tlsKey.ExportPkcs8PrivateKeyPem())
Import-Certificate -FilePath "$work\ca.cer" -CertStoreLocation Cert:\LocalMachine\Root | Out-Null
@'
import http.server, ssl, sys
class H(http.server.BaseHTTPRequestHandler):
    def do_POST(self):
        with open(sys.argv[2], 'ab') as f: f.write(self.rfile.read(int(self.headers['Content-Length'])) + b'\n')
        self.send_response(200); self.end_headers(); self.wfile.write(b'{}')
s = http.server.HTTPServer(('127.0.0.1', 8443), H)
c = ssl.SSLContext(ssl.PROTOCOL_TLS_SERVER); c.load_cert_chain(sys.argv[1])
s.socket = c.wrap_socket(s.socket, server_side=True); s.serve_forever()
'@ | Set-Content "$work\server.py"
$server = Start-Process python -ArgumentList "`"$work\server.py`"", "`"$work\tls.pem`"", "`"$work\reports.txt`"" -PassThru -NoNewWindow
try {
    $rsa = [Security.Cryptography.RSA]::Create(4096)
    $public = $rsa.ExportParameters($false)
    @{ Server = '127.0.0.1'; ServerKey = 'dGVzdHNsZXV0ZWx0ZXN0c2xldXRlbHRlc3RzbGV1dGU='; ReportUrl = 'https://localhost:8443/aanmelden'; ReportToken = 'test'
        ReportKeyModulus = [Convert]::ToBase64String($public.Modulus); ReportKeyExponent = [Convert]::ToBase64String($public.Exponent) } |
        ConvertTo-Json | Set-Content "$work\rustdesk.config.json"
    $ps51 = "$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe"
    & $ps51 -NoProfile -ExecutionPolicy Bypass -File "$work\Detect-RustDesk-Intune.ps1"
    Assert ($LASTEXITCODE -eq 1) 'detectie vooraf: niet aanwezig'
    $passwords = foreach ($run in 1, 2) {
        & $ps51 -NoProfile -ExecutionPolicy Bypass -File "$work\Install-RustDesk-Intune.ps1" | Out-Host
        $installed = $LASTEXITCODE -eq 0
        if (-not $installed) {
            Write-Host '--- diagnose'
            Get-CimInstance Win32_Process -Filter "Name='rustdesk.exe'" | ForEach-Object { Write-Host "sessie $($_.SessionId): $($_.CommandLine)" }
            Get-Service RustDesk | Out-Host
            $exe = "$env:ProgramFiles\RustDesk\rustdesk.exe"
            foreach ($a in '--version', '--get-id', '--option custom-rendezvous-server') { Write-Host "$a => [$(& $exe ($a -split ' ') 2>&1 | Out-String)]" }
            Get-ChildItem "$env:SystemRoot\ServiceProfiles\LocalService\AppData\Roaming\RustDesk", "$env:APPDATA\RustDesk" -Recurse -File -ErrorAction SilentlyContinue |
                ForEach-Object { Write-Host "$($_.FullName) $($_.Length)"; if ($_.Extension -eq '.log') { Get-Content $_.FullName -Tail 15 | Out-Host } }
        }
        Assert $installed "installatie, ronde $run"
        $report = Get-Content "$work\reports.txt" | Select-Object -Last 1 | ConvertFrom-Json
        $plain = [Text.Encoding]::UTF8.GetString($rsa.Decrypt([Convert]::FromBase64String($report.data), [Security.Cryptography.RSAEncryptionPadding]::OaepSHA1)) | ConvertFrom-Json
        Assert ($report.pc -eq $env:COMPUTERNAME -and $plain.id -match '^\d{6,}$' -and $plain.ww.Length -eq 24) 'melding bevat pc, ID en wachtwoord'
        Assert (-not (Select-String -Path "$env:ProgramData\RustDeskDeploy\*.log" -Pattern $plain.ww -SimpleMatch)) 'wachtwoord staat niet in de logs'
        $plain.ww
    }
    Assert ($passwords[0] -cne $passwords[1]) 'tweede installatie geeft een nieuw wachtwoord'
    & $ps51 -NoProfile -ExecutionPolicy Bypass -File "$work\Detect-RustDesk-Intune.ps1"
    Assert ($LASTEXITCODE -eq 0) 'detectie na installatie: aanwezig'
    & $ps51 -NoProfile -ExecutionPolicy Bypass -File "$work\Uninstall-RustDesk-Intune.ps1" | Out-Host
    Assert ($LASTEXITCODE -eq 0) 'verwijderen'
    Assert (-not (Get-Service RustDesk -ErrorAction SilentlyContinue)) 'service is weg'
    & $ps51 -NoProfile -ExecutionPolicy Bypass -File "$work\Detect-RustDesk-Intune.ps1"
    Assert ($LASTEXITCODE -eq 1) 'detectie na verwijderen: niet aanwezig'
} finally { Stop-Process -Id $server.Id -Force -ErrorAction SilentlyContinue }
exit 0
