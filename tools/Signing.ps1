# Shared helpers for FocusCell update signatures. Dot-source this file.
#
# A release asset is signed over: UTF-8 "FocusCell|<version>|<asset name>|" followed by the file's
# bytes, with RSA-PSS and SHA-256. The add-in (src/FocusCell/Updater.cs) checks the same payload,
# so a signature is only valid for that exact file, version and asset name.

Add-Type -AssemblyName System.Security
Add-Type -AssemblyName System.Core

$script:DefaultKeyFile = Join-Path $env:USERPROFILE '.focuscell-signing\private-key.bin'

function Get-SigningPayload([string]$Version, [string]$AssetName, [byte[]]$Bytes) {
    $prefix = [Text.Encoding]::UTF8.GetBytes("FocusCell|$Version|$AssetName|")
    $payload = New-Object byte[] ($prefix.Length + $Bytes.Length)
    [Array]::Copy($prefix, 0, $payload, 0, $prefix.Length)
    [Array]::Copy($Bytes, 0, $payload, $prefix.Length, $Bytes.Length)
    , $payload
}

function Read-SigningKey([string]$KeyFile = $script:DefaultKeyFile) {
    if (-not (Test-Path $KeyFile)) { throw "Signing key not found: $KeyFile (create it with tools\New-SigningKey.ps1)" }
    $protected = [IO.File]::ReadAllBytes($KeyFile)
    $xml = [Text.Encoding]::UTF8.GetString(
        [Security.Cryptography.ProtectedData]::Unprotect($protected, $null, 'CurrentUser'))
    $rsa = New-Object Security.Cryptography.RSACng
    $rsa.FromXmlString($xml)
    $rsa
}

function New-UpdateSignature($Rsa, [string]$Version, [string]$AssetName, [byte[]]$Bytes) {
    $payload = Get-SigningPayload $Version $AssetName $Bytes
    $sig = $Rsa.SignData($payload, [Security.Cryptography.HashAlgorithmName]::SHA256,
        [Security.Cryptography.RSASignaturePadding]::Pss)
    [Convert]::ToBase64String($sig)
}

function Test-UpdateSignature($Rsa, [string]$Version, [string]$AssetName, [byte[]]$Bytes, [string]$Signature) {
    $payload = Get-SigningPayload $Version $AssetName $Bytes
    $Rsa.VerifyData($payload, [Convert]::FromBase64String($Signature.Trim()),
        [Security.Cryptography.HashAlgorithmName]::SHA256, [Security.Cryptography.RSASignaturePadding]::Pss)
}
