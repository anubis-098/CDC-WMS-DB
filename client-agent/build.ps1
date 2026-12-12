# Builds CJWmsAgent.exe with the C# compiler that ships with Windows (.NET Framework 4.x).
# No SDK or download is needed, so IT can review the source and build it on the client PC.
#   powershell -ExecutionPolicy Bypass -File .\build.ps1
#   powershell -ExecutionPolicy Bypass -File .\build.ps1 -SigningThumbprint <thumbprint>   # build and sign
# Signing happens right after compiling, before security software looks at an unsigned file.
param(
    [string]$SigningThumbprint = "",
    [string]$TimestampServer = ""   # optional, e.g. http://timestamp.digicert.com (needs internet)
)
$ErrorActionPreference = "Stop"
$csc = Join-Path $env:WINDIR "Microsoft.NET\Framework64\v4.0.30319\csc.exe"
if (-not (Test-Path $csc)) { $csc = Join-Path $env:WINDIR "Microsoft.NET\Framework\v4.0.30319\csc.exe" }
if (-not (Test-Path $csc)) { throw "csc.exe from .NET Framework 4.x was not found." }

$cert = $null
if ($SigningThumbprint) {
    $clean = ($SigningThumbprint -replace "[^0-9A-Fa-f]", "").ToUpperInvariant()
    $cert = Get-ChildItem Cert:\CurrentUser\My -CodeSigningCert | Where-Object { $_.Thumbprint -eq $clean } | Select-Object -First 1
    if (-not $cert) { throw "Code-signing certificate $clean not found in CurrentUser\My. Run new-signing-cert.ps1 first." }
    if (-not $cert.HasPrivateKey) { throw "The certificate has no private key on this computer, so it cannot sign." }
}

$output = Join-Path $PSScriptRoot "dist\CJWmsAgent.exe"
New-Item -ItemType Directory -Force -Path (Split-Path $output) | Out-Null

$references = @(
    "System.dll", "System.Core.dll", "System.Drawing.dll", "System.Windows.Forms.dll",
    "System.Net.Http.dll", "System.Security.dll", "System.Web.Extensions.dll"
) | ForEach-Object { "/reference:$_" }

& $csc /nologo /target:winexe /optimize+ /platform:anycpu "/out:$output" @references `
    (Join-Path $PSScriptRoot "src\Agent.cs") (Join-Path $PSScriptRoot "src\Program.cs")
if ($LASTEXITCODE -ne 0) { throw "Build failed." }

if ($cert) {
    $arguments = @{ FilePath = $output; Certificate = $cert; HashAlgorithm = "SHA256" }
    if ($TimestampServer) { $arguments.TimestampServer = $TimestampServer }
    $signature = Set-AuthenticodeSignature @arguments
    if (-not $signature.SignerCertificate) { throw "Signing failed: $($signature.StatusMessage)" }
    Write-Output "Signed by $($cert.Subject). Signature status on this computer: $($signature.Status)"
    if ($signature.Status -ne "Valid") {
        Write-Output "Not 'Valid' yet: run trust-signing-cert.ps1 as Administrator on this computer."
    }
}
Write-Output "Built $output"

# Everything the client PC needs, in one folder to copy to C:\CJWMSAgent\.
$dist = Split-Path $output
foreach ($name in "trust-signing-cert.ps1", "trust-server-cert.ps1", "install-trust-cert.bat", "install-startup-task.bat", "CJWmsAgent-signing.cer", "hdc-root-ca.cer") {
    $source = Join-Path $PSScriptRoot $name
    if (Test-Path $source) { Copy-Item $source $dist -Force }
}
Write-Output "Copy the whole folder $dist to C:\CJWMSAgent\ on the client PC."
