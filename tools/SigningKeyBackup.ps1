<#
.SYNOPSIS
Exports or restores a password-protected backup of the FocusCell signing key.

.DESCRIPTION
-Export writes the key to a file encrypted with a password you type (AES-256-CBC, key from
PBKDF2-SHA256 with 600,000 iterations, HMAC-SHA256 over the ciphertext). Keep the file and the
password in separate safe places.
-Import restores such a backup as the signing key of the current Windows user.
#>
param(
    [Parameter(Mandatory)][string]$Path,
    [switch]$Export,
    [switch]$Import,
    [string]$KeyFile,
    # For scripted use; typed at a prompt when left out.
    [Security.SecureString]$Password
)

. (Join-Path $PSScriptRoot 'Signing.ps1')
if (-not $KeyFile) { $KeyFile = $script:DefaultKeyFile }
if ($Export -eq $Import) { throw 'Give exactly one of -Export or -Import.' }

$iterations = 600000

function Get-Keys([Security.SecureString]$Password, [byte[]]$Salt) {
    $plain = [Runtime.InteropServices.Marshal]::PtrToStringBSTR(
        [Runtime.InteropServices.Marshal]::SecureStringToBSTR($Password))
    $kdf = New-Object Security.Cryptography.Rfc2898DeriveBytes($plain, $Salt, $iterations,
        [Security.Cryptography.HashAlgorithmName]::SHA256)
    , $kdf.GetBytes(64)
}

if ($Export) {
    $xml = (Read-SigningKey $KeyFile).ToXmlString($true)
    $password = if ($Password) { $Password } else { Read-Host 'Backup password' -AsSecureString }
    $again = if ($Password) { $Password } else { Read-Host 'Repeat the password' -AsSecureString }
    $a = [Runtime.InteropServices.Marshal]::PtrToStringBSTR([Runtime.InteropServices.Marshal]::SecureStringToBSTR($password))
    $b = [Runtime.InteropServices.Marshal]::PtrToStringBSTR([Runtime.InteropServices.Marshal]::SecureStringToBSTR($again))
    if ($a -ne $b) { throw 'The passwords do not match.' }

    $salt = New-Object byte[] 16; $iv = New-Object byte[] 16
    $rng = [Security.Cryptography.RandomNumberGenerator]::Create(); $rng.GetBytes($salt); $rng.GetBytes($iv)
    $keys = Get-Keys $password $salt
    $aes = [Security.Cryptography.Aes]::Create(); $aes.Key = $keys[0..31]; $aes.IV = $iv
    $data = [Text.Encoding]::UTF8.GetBytes($xml)
    $cipher = $aes.CreateEncryptor().TransformFinalBlock($data, 0, $data.Length)
    $mac = (New-Object Security.Cryptography.HMACSHA256(,[byte[]]$keys[32..63])).ComputeHash([byte[]]($salt + $iv + $cipher))
    [IO.File]::WriteAllBytes($Path, [byte[]]($salt + $iv + $mac + $cipher))
    "Backup written: $Path"
}
else {
    if (Test-Path $KeyFile) { throw "A signing key already exists: $KeyFile" }
    $all = [IO.File]::ReadAllBytes($Path)
    $salt = $all[0..15]; $iv = $all[16..31]; $mac = $all[32..63]; $cipher = [byte[]]$all[64..($all.Length - 1)]
    if (-not $Password) { $Password = Read-Host 'Backup password' -AsSecureString }
    $keys = Get-Keys $Password $salt
    $check = (New-Object Security.Cryptography.HMACSHA256(,[byte[]]$keys[32..63])).ComputeHash([byte[]]($salt + $iv + $cipher))
    if ([Convert]::ToBase64String($check) -ne [Convert]::ToBase64String([byte[]]$mac)) { throw 'Wrong password or damaged file.' }
    $aes = [Security.Cryptography.Aes]::Create(); $aes.Key = $keys[0..31]; $aes.IV = $iv
    $data = $aes.CreateDecryptor().TransformFinalBlock($cipher, 0, $cipher.Length)
    $protected = [Security.Cryptography.ProtectedData]::Protect($data, $null, 'CurrentUser')
    New-Item -ItemType Directory -Force (Split-Path $KeyFile) | Out-Null
    [IO.File]::WriteAllBytes($KeyFile, $protected)
    "Signing key restored: $KeyFile"
}
