<#
.SYNOPSIS
Creates the RSA key that signs FocusCell updates.

.DESCRIPTION
The private key is stored encrypted for the current Windows user (DPAPI) at
%USERPROFILE%\.focuscell-signing\private-key.bin, outside the repository. It never goes to GitHub.
The public key is printed; it belongs in PublicKeys in src\FocusCell\Updater.cs.

Back the key up with tools\SigningKeyBackup.ps1 -Export: if this Windows profile is lost and there is
no backup, installed copies can no longer be updated.
#>
param([string]$KeyFile)

. (Join-Path $PSScriptRoot 'Signing.ps1')
if (-not $KeyFile) { $KeyFile = $script:DefaultKeyFile }
if (Test-Path $KeyFile) { throw "A signing key already exists: $KeyFile" }

$rsa = New-Object Security.Cryptography.RSACng 3072
$private = [Text.Encoding]::UTF8.GetBytes($rsa.ToXmlString($true))
$protected = [Security.Cryptography.ProtectedData]::Protect($private, $null, 'CurrentUser')
New-Item -ItemType Directory -Force (Split-Path $KeyFile) | Out-Null
[IO.File]::WriteAllBytes($KeyFile, $protected)

"Private key saved: $KeyFile"
"Public key:"
$rsa.ToXmlString($false)
