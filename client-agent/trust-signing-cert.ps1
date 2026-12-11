# Makes THIS computer trust programs signed with the CJ WMS Excel Agent certificate.
# Run as Administrator, only on the computer that runs the agent.
#   powershell -ExecutionPolicy Bypass -File .\trust-signing-cert.ps1 -CerPath .\CJWmsAgent-signing.cer
# To undo:
#   powershell -ExecutionPolicy Bypass -File .\trust-signing-cert.ps1 -CerPath .\CJWmsAgent-signing.cer -Remove
param(
    [Parameter(Mandatory = $true)][string]$CerPath,
    [switch]$Remove
)
$ErrorActionPreference = "Stop"

$principal = New-Object Security.Principal.WindowsPrincipal([Security.Principal.WindowsIdentity]::GetCurrent())
if (-not $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
    throw "Run this script as Administrator."
}

$cert = New-Object Security.Cryptography.X509Certificates.X509Certificate2((Resolve-Path $CerPath).Path)
# Refuse anything that is not a code-signing-only certificate, so this script cannot be used
# to make the computer trust a certificate for websites or other purposes.
$usages = @($cert.Extensions | Where-Object { $_ -is [Security.Cryptography.X509Certificates.X509EnhancedKeyUsageExtension] } |
    ForEach-Object { $_.EnhancedKeyUsages } | ForEach-Object { $_.Value })
if ($usages.Count -ne 1 -or $usages[0] -ne "1.3.6.1.5.5.7.3.3") {
    throw "This certificate is not limited to code signing. Refusing to trust it."
}

# Root: Windows accepts the self-signed chain. TrustedPublisher: Windows trusts its signatures.
foreach ($store in "Root", "TrustedPublisher") {
    $location = "Cert:\LocalMachine\$store\$($cert.Thumbprint)"
    if ($Remove) {
        if (Test-Path $location) { Remove-Item $location; Write-Output "Removed from LocalMachine\$store" }
    } elseif (-not (Test-Path $location)) {
        Import-Certificate -FilePath $CerPath -CertStoreLocation "Cert:\LocalMachine\$store" | Out-Null
        Write-Output "Added to LocalMachine\$store"
    } else {
        Write-Output "Already in LocalMachine\$store"
    }
}
Write-Output "Subject    : $($cert.Subject)"
Write-Output "Thumbprint : $($cert.Thumbprint)"
