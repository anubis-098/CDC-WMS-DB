# Creates a self-signed code-signing certificate for CJWmsAgent.exe on THIS computer.
# The private key stays in this Windows account's certificate store and cannot be exported,
# so only this account on this computer can sign. The public part is saved as a .cer file
# for trust-signing-cert.ps1.
#   powershell -ExecutionPolicy Bypass -File .\new-signing-cert.ps1
param(
    [string]$Subject = "CN=CJ WMS Excel Agent Signing, O=CJ Logistics (internal)",
    [int]$Years = 3,
    [string]$CerPath = (Join-Path $PSScriptRoot "CJWmsAgent-signing.cer")
)
$ErrorActionPreference = "Stop"

$existing = Get-ChildItem Cert:\CurrentUser\My -CodeSigningCert | Where-Object { $_.Subject -eq $Subject -and $_.NotAfter -gt (Get-Date) }
if ($existing) {
    $cert = $existing | Sort-Object NotAfter -Descending | Select-Object -First 1
    Write-Output "Using the existing certificate (valid until $($cert.NotAfter))."
} else {
    $cert = New-SelfSignedCertificate -Type CodeSigningCert -Subject $Subject `
        -CertStoreLocation Cert:\CurrentUser\My -KeyAlgorithm RSA -KeyLength 3072 -HashAlgorithm SHA256 `
        -KeyExportPolicy NonExportable -NotAfter (Get-Date).AddYears($Years)
    Write-Output "Created a new certificate (valid until $($cert.NotAfter))."
}

Export-Certificate -Cert $cert -FilePath $CerPath -Type CERT | Out-Null
Write-Output "Thumbprint : $($cert.Thumbprint)"
Write-Output "Public cert: $CerPath"
Write-Output ""
Write-Output "Next:"
Write-Output "  1. As Administrator: .\trust-signing-cert.ps1 -CerPath `"$CerPath`""
Write-Output "  2. Build and sign:   .\build.ps1 -SigningThumbprint $($cert.Thumbprint)"
