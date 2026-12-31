# FocusCell installer for Windows PowerShell 5.1 and later.
#
# Install or update:
#   irm https://fidanci.github.io/focuscell/install.ps1 | iex
# Uninstall:
#   & ([scriptblock]::Create((irm https://fidanci.github.io/focuscell/install.ps1))) -Uninstall
#
# It downloads the latest release's add-in for the installed Excel's bitness, checks its update
# signature (the same check the add-in runs before an update, see src/FocusCell/Updater.cs), puts
# it in %USERPROFILE%\FocusCell and registers it in Excel's OPEN values, so Excel loads it at every
# start. A file downloaded this way carries no "downloaded from the internet" mark, so Excel does
# not block it and the file needs no Unblock step. No administrator rights are needed.
#
# This file is kept ASCII: Invoke-RestMethod may decode it as Latin-1. Turkish text uses \u escapes.

param([switch]$Uninstall)

function Install-FocusCell([bool]$Remove) {
    $ErrorActionPreference = 'Stop'

    $turkish = (Get-UICulture).TwoLetterISOLanguageName -eq 'tr'
    function Say([string]$en, [string]$tr, [string]$color = 'Gray') {
        $text = if ($turkish) { [regex]::Unescape($tr) } else { $en }
        Write-Host $text -ForegroundColor $color
    }

    $repository = 'fidanci/focuscell'
    $folder = Join-Path $env:USERPROFILE 'FocusCell'
    $publicKey = '<RSAKeyValue><Modulus>nHKVuNJtqUJvmfZwXqrS/e8Hdzk0Lhq0cuseVnBmvkSL8uhmx6CUbNwH5UlQtT2LBjeCjgPSwkVhZ45aIQvl8Oc05YQlqMB2biQHvP98sukSDwBoY4/StM2HBKJoUuorNTZoz/zx+2+BVZSC8Av2vBkNVHaE09XfoV2S8YN8ZqRd/3t82BZP7dHgN6cxntBgQgDWdVehX6XeGrx8CaF+rU9uD05mCzSZzotQ0GbcgeMXXXNNWzPQpQGRuUhCYfOB2P5D1zMEFnWZdU3jBsvxbQhdkkD41w9+T4zXPtrJRqpfdKOyhXVyJIxuXYfg+48qhH5r7jiT3VLuGcDfy1d0CGWNGj6z8GZzWVC0q0Csq2GanzYoGayphZdXJvYZuuyK5qSpuGdk9X0OwiGzyWwQb+8OgNK1LfkndVUciF+0kKwAAFF/4666vvbvxpQ0Cp6oKZP5guySvlwgxI4DDT8/ngDqiniPibcdr1r4sPxqlHAoeSi08DCmCHj79vJvLh5J</Modulus><Exponent>AQAB</Exponent></RSAKeyValue>'

    # --- Find Excel: its version (for the registry path) and its bitness (for the file) ---
    $excel = $null
    foreach ($key in 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\excel.exe',
                     'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\App Paths\excel.exe',
                     'HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\excel.exe') {
        $path = (Get-ItemProperty -Path $key -ErrorAction SilentlyContinue).'(default)'
        if ($path) { $path = $path.Trim('"') }
        if ($path -and (Test-Path -LiteralPath $path)) { $excel = $path; break }
    }
    if (-not $excel) {
        Say 'Excel was not found on this computer.' 'Bu bilgisayarda Excel bulunamad\u0131.' Red
        return
    }
    $major = [Diagnostics.FileVersionInfo]::GetVersionInfo($excel).FileMajorPart
    $options = "HKCU:\Software\Microsoft\Office\$major.0\Excel\Options"
    $addinManager = "HKCU:\Software\Microsoft\Office\$major.0\Excel\Add-in Manager"

    # The PE header's machine field: 0x14C is 32-bit; x64 and ARM64 Excel load the 64-bit add-in.
    $stream = [IO.File]::OpenRead($excel)
    try {
        $reader = New-Object IO.BinaryReader $stream
        $stream.Position = 0x3C
        $stream.Position = $reader.ReadInt32() + 4
        $machine = $reader.ReadUInt16()
    } finally { $stream.Dispose() }
    $asset = if ($machine -eq 0x14C) { 'FocusCell32.xll' } else { 'FocusCell64.xll' }

    # --- Excel rewrites its OPEN values when it closes, so it must be closed first ---
    if (Get-Process -Name EXCEL -ErrorAction SilentlyContinue) {
        Say 'Please close Excel. Setup continues when every Excel window is closed...' `
            'L\u00fctfen Excel''i kapat\u0131n. B\u00fct\u00fcn Excel pencereleri kapan\u0131nca kurulum devam eder...' Yellow
        while (Get-Process -Name EXCEL -ErrorAction SilentlyContinue) { Start-Sleep -Seconds 1 }
    }

    # --- Excel's add-in lists, without FocusCell; every other add-in is kept ---
    # Excel reads OPEN, OPEN1, OPEN2, ... and stops at the first gap, so they are written renumbered.
    $isFocusCell = { param($value) "$value" -match 'focuscell(32|64)?\.xll' }
    $openNames = @()
    $kept = @()
    $props = Get-ItemProperty -Path $options -ErrorAction SilentlyContinue
    if ($props) {
        $open = @($props.PSObject.Properties | Where-Object { $_.Name -match '^OPEN(\d*)$' } |
            Sort-Object { if ($_.Name -eq 'OPEN') { 0 } else { [int]$_.Name.Substring(4) + 1 } })
        $openNames = @($open | ForEach-Object { $_.Name })
        $kept = @($open | Where-Object { -not (& $isFocusCell $_.Value) } | ForEach-Object { $_.Value })
    }
    function Write-OpenValues($values) {
        if (-not (Test-Path $options)) { New-Item -Path $options -Force | Out-Null }
        foreach ($name in $openNames) { Remove-ItemProperty -Path $options -Name $name }
        for ($i = 0; $i -lt $values.Count; $i++) {
            $name = if ($i -eq 0) { 'OPEN' } else { "OPEN$i" }
            New-ItemProperty -Path $options -Name $name -Value $values[$i] -PropertyType String | Out-Null
        }
        $managed = Get-ItemProperty -Path $addinManager -ErrorAction SilentlyContinue
        if ($managed) {
            foreach ($p in $managed.PSObject.Properties) {
                if (& $isFocusCell $p.Name) { Remove-ItemProperty -Path $addinManager -Name $p.Name }
            }
        }
    }

    if ($Remove) {
        Write-OpenValues $kept
        foreach ($name in 'FocusCell32.xll', 'FocusCell64.xll') {
            foreach ($suffix in '', '.old', '.new') {
                $file = Join-Path $folder ($name + $suffix)
                if (Test-Path -LiteralPath $file) { Remove-Item -LiteralPath $file -Force }
            }
        }
        if ((Test-Path -LiteralPath $folder) -and -not (Get-ChildItem -LiteralPath $folder -Force)) {
            Remove-Item -LiteralPath $folder
        }
        Say 'FocusCell was removed. It no longer loads when Excel starts.' `
            'FocusCell kald\u0131r\u0131ld\u0131. Excel a\u00e7\u0131l\u0131rken art\u0131k y\u00fcklenmez.' Green
        return
    }

    # --- Download the latest release and check its signature ---
    [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
    $web = New-Object Net.WebClient
    $web.Headers['User-Agent'] = 'FocusCell-Installer'
    Say 'Downloading FocusCell...' 'FocusCell indiriliyor...'
    try {
        $tag = (ConvertFrom-Json $web.DownloadString("https://api.github.com/repos/$repository/releases/latest")).tag_name
        if ($tag -notmatch '^v(\d+\.\d+\.\d+)$') { throw "unexpected release tag: $tag" }
        $version = $Matches[1]
        $url = "https://github.com/$repository/releases/download/$tag/$asset"
        $bytes = $web.DownloadData($url)
        $signature = [Convert]::FromBase64String($web.DownloadString("$url.sig").Trim())
    } catch {
        Say "Download failed: $($_.Exception.Message)" "\u0130ndirme ba\u015far\u0131s\u0131z: $($_.Exception.Message)" Red
        return
    }

    $prefix = [Text.Encoding]::UTF8.GetBytes("FocusCell|$version|$asset|")
    $payload = New-Object byte[] ($prefix.Length + $bytes.Length)
    [Array]::Copy($prefix, 0, $payload, 0, $prefix.Length)
    [Array]::Copy($bytes, 0, $payload, $prefix.Length, $bytes.Length)
    $rsa = New-Object Security.Cryptography.RSACng
    $rsa.FromXmlString($publicKey)
    $valid = $rsa.VerifyData($payload, $signature, [Security.Cryptography.HashAlgorithmName]::SHA256,
        [Security.Cryptography.RSASignaturePadding]::Pss)
    if (-not $valid) {
        Say 'The downloaded file failed the signature check. Nothing was installed.' `
            '\u0130ndirilen dosya imza do\u011frulamas\u0131ndan ge\u00e7emedi. Hi\u00e7bir \u015fey kurulmad\u0131.' Red
        return
    }

    # --- Install and register ---
    New-Item -ItemType Directory -Path $folder -Force | Out-Null
    $target = Join-Path $folder $asset
    foreach ($suffix in '.old', '.new') {
        if (Test-Path -LiteralPath ($target + $suffix)) { Remove-Item -LiteralPath ($target + $suffix) -Force }
    }
    # Write a staged copy first, so a failed write never leaves a broken file in place.
    [IO.File]::WriteAllBytes($target + '.new', $bytes)
    Move-Item -LiteralPath ($target + '.new') -Destination $target -Force

    Write-OpenValues ($kept + "/R `"$target`"")

    Say "FocusCell $version is installed. Open Excel: the FocusCell tab is on the ribbon." `
        "FocusCell $version kuruldu. Excel'i a\u00e7\u0131n: \u015eeritte FocusCell sekmesi g\u00f6r\u00fcn\u00fcr." Green
}

Install-FocusCell ([bool]$Uninstall)
