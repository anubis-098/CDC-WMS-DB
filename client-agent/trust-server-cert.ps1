# Makes THIS computer trust the HTTPS certificate of the dashboard server by installing the root CA
# that issued it (e.g. hdc-root-ca.cer) in LocalMachine\Root. Run as Administrator.
#   powershell -ExecutionPolicy Bypass -File .\trust-server-cert.ps1 -CerPath .\hdc-root-ca.cer
# To undo:
#   powershell -ExecutionPolicy Bypass -File .\trust-server-cert.ps1 -CerPath .\hdc-root-ca.cer -Remove
# Only the public certificate (.cer/.crt) belongs on client PCs. Never copy any .key file from the server.
param(
    [Parameter(Mandatory = $true)][string]$CerPath,
    [switch]$Remove
)
$ErrorActionPreference = "Stop"

$principal = New-Object Security.Principal.WindowsPrincipal([Security.Principal.WindowsIdentity]::GetCurrent())
if (-not $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
    throw "Run this script as Administrator."
}

$path = (Resolve-Path $CerPath).Path
$cert = New-Object Security.Cryptography.X509Certificates.X509Certificate2($path)
if ($cert.HasPrivateKey) { throw "This file contains a private key. Use the public root CA certificate (.cer) only." }

# Only a self-signed certificate authority belongs in Trusted Root; refuse a server or personal certificate.
$basic = $cert.Extensions | Where-Object { $_ -is [Security.Cryptography.X509Certificates.X509BasicConstraintsExtension] } | Select-Object -First 1
if (-not $basic -or -not $basic.CertificateAuthority) { throw "This certificate is not a certificate authority. Refusing to install it as a root." }
if ($cert.Subject -ne $cert.Issuer) { throw "This certificate is not a root (issued by '$($cert.Issuer)'). Use the root CA certificate." }

$location = "Cert:\LocalMachine\Root\$($cert.Thumbprint)"
if ($Remove) {
    if (Test-Path $location) { Remove-Item $location; Write-Output "Removed from LocalMachine\Root" }
    else { Write-Output "Not installed in LocalMachine\Root" }
} elseif (Test-Path $location) {
    Write-Output "Already in LocalMachine\Root"
} else {
    Import-Certificate -FilePath $path -CertStoreLocation "Cert:\LocalMachine\Root" | Out-Null
    Write-Output "Added to LocalMachine\Root"
}
Write-Output "Subject    : $($cert.Subject)"
Write-Output "Valid until: $($cert.NotAfter.ToString('yyyy-MM-dd'))"
Write-Output "Thumbprint : $($cert.Thumbprint)"
