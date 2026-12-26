<#
.SYNOPSIS
Signs a draft FocusCell release and publishes it.

.DESCRIPTION
Pushing a v* tag makes GitHub Actions build the add-ins and create a draft release. This script:
  1. checks that the tag points at the commit checked out here,
  2. downloads the draft's add-ins and checks them against SHA256SUMS.txt,
  3. signs each add-in with the local signing key and uploads the .sig files,
  4. publishes the release.
Installed copies only accept an update whose signature matches, so nothing is offered to them until
this has run. Requires the GitHub CLI (gh), signed in.

.EXAMPLE
tools\Publish-Release.ps1 -Tag v1.0.0
#>
param(
    [Parameter(Mandatory)][ValidatePattern('^v\d+\.\d+\.\d+$')][string]$Tag,
    [string]$KeyFile,
    [string]$Repo = 'fidanci/focuscell',
    [switch]$Yes
)

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'Signing.ps1')
if (-not $KeyFile) { $KeyFile = $script:DefaultKeyFile }
$version = $Tag.Substring(1)

# 1. The tag must be the commit we have here, so we sign what we can see.
$head = (git rev-parse HEAD).Trim()
$tagCommit = (gh api "repos/$Repo/commits/$Tag" --jq .sha).Trim()
if ($tagCommit -ne $head) { throw "$Tag points at $tagCommit, but HEAD here is $head. Check out the tag first." }

$release = gh release view $Tag --repo $Repo --json isDraft,assets | ConvertFrom-Json
if (-not $release.isDraft) { throw "$Tag is already published." }

# 2. Download and check the build outputs.
$dir = Join-Path ([IO.Path]::GetTempPath()) ("focuscell-release-" + [Guid]::NewGuid())
New-Item -ItemType Directory $dir | Out-Null
try {
    gh release download $Tag --repo $Repo --dir $dir --pattern '*.xll' --pattern 'SHA256SUMS.txt'
    $sums = @{}
    Get-Content (Join-Path $dir 'SHA256SUMS.txt') | ForEach-Object {
        $hash, $name = $_ -split '\s+', 2; $sums[$name.Trim()] = $hash.ToLower()
    }
    $assets = Get-ChildItem $dir -Filter '*.xll'
    if ($assets.Count -eq 0) { throw 'The draft has no .xll files.' }

    "Release $Tag, commit $head"
    foreach ($a in $assets) {
        $hash = (Get-FileHash $a.FullName -Algorithm SHA256).Hash.ToLower()
        if ($sums[$a.Name] -ne $hash) { throw "$($a.Name) does not match SHA256SUMS.txt." }
        "  {0,-18} {1,9:N0} bytes  {2}" -f $a.Name, $a.Length, $hash
    }
    if (-not $Yes -and (Read-Host 'Sign and publish these files? (y/n)') -ne 'y') { 'Stopped.'; return }

    # 3. Sign and upload.
    $rsa = Read-SigningKey $KeyFile
    $sigs = foreach ($a in $assets) {
        $bytes = [IO.File]::ReadAllBytes($a.FullName)
        $sigFile = "$($a.FullName).sig"
        [IO.File]::WriteAllText($sigFile, (New-UpdateSignature $rsa $version $a.Name $bytes))
        if (-not (Test-UpdateSignature $rsa $version $a.Name $bytes ([IO.File]::ReadAllText($sigFile)))) { throw "Signature check failed for $($a.Name)." }
        $sigFile
    }
    gh release upload $Tag --repo $Repo --clobber @sigs

    # 4. Publish.
    gh release edit $Tag --repo $Repo --draft=false --latest
    "Published: https://github.com/$Repo/releases/tag/$Tag"
}
finally {
    Remove-Item -Recurse -Force $dir -ErrorAction SilentlyContinue
}
