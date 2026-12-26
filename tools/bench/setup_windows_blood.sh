#!/usr/bin/env bash
# Install the pinned official Windows Blood release on a reference host reached over SSH (WSL shell).
#
# Usage: VB_REF_HOST=<ssh-alias> tools/bench/setup_windows_blood.sh
#
# Installs only under %LOCALAPPDATA%\visualblood-ref and leaves PATH and the registry alone.
# Then reports which of the tools that `blood build` needs on Windows are present.
# Exit status: 0 when ready to build, 3 when blood works but build tools are missing, 1 on failure.
set -euo pipefail

HOST="${VB_REF_HOST:?Set VB_REF_HOST to the SSH alias of the Windows reference host}"
POWERSHELL=/mnt/c/Windows/System32/WindowsPowerShell/v1.0/powershell.exe

# Windows PowerShell parses a piped script line by line, so send it as one encoded command.
SCRIPT="$(cat <<'PS'
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
$version = '0.0.23'
$sha256 = '14a9f40f751ad9c623b910f37febeb1b6077b25432b237b0650890751e27f664'
$name = "blood-$version-windows-x86_64.zip"
$url = "https://github.com/anomalyco/blood/releases/download/v$version/$name"
$root = Join-Path $env:LOCALAPPDATA 'visualblood-ref'
$dest = Join-Path $root "blood-$version"
$exe = Join-Path $dest 'bin\blood.exe'

if (-not (Test-Path -LiteralPath $exe)) {
  if (Test-Path -LiteralPath $dest) { throw "Incomplete install at $dest. Remove it and run again." }
  $stage = Join-Path $root ('blood-stage-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
  New-Item -ItemType Directory -Path $stage | Out-Null
  try {
    $zip = Join-Path $stage $name
    & curl.exe -fsSL --retry 3 -o $zip $url
    if ($LASTEXITCODE -ne 0) { throw "Download failed (curl exit $LASTEXITCODE)." }
    $actual = (Get-FileHash -LiteralPath $zip -Algorithm SHA256).Hash.ToLowerInvariant()
    if ($actual -ne $sha256) { throw "SHA-256 mismatch: expected $sha256, got $actual" }
    $files = Join-Path $stage 'files'
    New-Item -ItemType Directory -Path $files | Out-Null
    & "$env:SystemRoot\System32\tar.exe" -xf $zip -C $files
    if ($LASTEXITCODE -ne 0) { throw "Extraction failed (tar exit $LASTEXITCODE)." }
    Move-Item -LiteralPath $files -Destination $dest
    Write-Output "INSTALLED sha256=$actual"
  } finally {
    Remove-Item -LiteralPath $stage -Recurse -Force -ErrorAction SilentlyContinue
  }
} else {
  Write-Output 'ALREADY_INSTALLED'
}

$reported = (& $exe --version | Out-String).Trim()
if ($LASTEXITCODE -ne 0) { throw "blood.exe --version failed (exit $LASTEXITCODE)." }
Write-Output "BLOOD=$reported"
if ($reported -notmatch ('^blood ' + [regex]::Escape($version) + '(\s|$)')) { throw 'Unexpected Blood version.' }

# `blood build` needs clang and lld-link, plus the MSVC and Windows SDK libraries.
$pf86 = ${env:ProgramFiles(x86)}
$vswhere = Join-Path $pf86 'Microsoft Visual Studio\Installer\vswhere.exe'
$vs = @()
if (Test-Path -LiteralPath $vswhere) {
  $vs = @(& $vswhere -products '*' -property installationPath)
}
$llvm = @("$env:ProgramFiles\LLVM\bin", "$env:USERPROFILE\scoop\apps\llvm\current\bin") +
  @($vs | ForEach-Object { "$_\VC\Tools\Llvm\x64\bin"; "$_\VC\Tools\Llvm\bin" })
$msvc = @($vs | ForEach-Object { "$_\VC\Tools\MSVC\*\bin\Hostx64\x64" })

function Find-Tool([string]$Tool, [string[]]$Dirs) {
  $cmd = Get-Command $Tool -CommandType Application -ErrorAction SilentlyContinue | Select-Object -First 1
  if ($cmd) { return $cmd.Source }
  foreach ($d in $Dirs) {
    $hit = Get-Item -Path (Join-Path $d $Tool) -ErrorAction SilentlyContinue | Select-Object -Last 1
    if ($hit) { return $hit.FullName }
  }
  return $null
}

$found = [ordered]@{
  'clang.exe' = Find-Tool 'clang.exe' $llvm
  'lld-link.exe' = Find-Tool 'lld-link.exe' $llvm
  'cl.exe' = Find-Tool 'cl.exe' $msvc
  'link.exe' = Find-Tool 'link.exe' $msvc
  'msvcrt.lib' = $vs | ForEach-Object { Get-Item "$_\VC\Tools\MSVC\*\lib\x64\msvcrt.lib" -ErrorAction SilentlyContinue } | Select-Object -Last 1
  'ucrt.lib' = Get-Item "$pf86\Windows Kits\10\Lib\*\ucrt\x64\ucrt.lib" -ErrorAction SilentlyContinue | Select-Object -Last 1
}
foreach ($k in $found.Keys) {
  Write-Output ("{0}={1}" -f $k, $(if ($found[$k]) { $found[$k] } else { 'missing' }))
}
$missing = @('clang.exe', 'lld-link.exe', 'msvcrt.lib', 'ucrt.lib' | Where-Object { -not $found[$_] })
if ($missing.Count) { Write-Output ('BUILD_READY=no, missing: ' + ($missing -join ', ')); exit 3 }
Write-Output 'BUILD_READY=yes'
PS
)"
{ printf '%s\n' "$SCRIPT" | iconv -f UTF-8 -t UTF-16LE | base64 -w0; echo; } |
  ssh -o BatchMode=yes -o ConnectTimeout=15 "$HOST" \
    "read -r encoded; $POWERSHELL -NoProfile -OutputFormat Text -EncodedCommand \"\$encoded\"" | tr -d '\r'
