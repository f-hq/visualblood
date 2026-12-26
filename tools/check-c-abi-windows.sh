#!/usr/bin/env bash
# Build the C library on a Windows machine, then test it there from C11 and from Rust.
#
# Usage: VB_REF_HOST=<ssh-alias> tools/check-c-abi-windows.sh [--install-rust]
#
# The machine is reached over SSH into WSL. tools/bench/setup_windows_blood.sh has put the pinned
# Blood on it, and LLVM and the Visual Studio Build Tools must be there. Everything goes into a new
# folder under %LOCALAPPDATA%\visualblood-ref, which is removed at the end.
#
# Without Rust the C part still runs. --install-rust puts it under visualblood-ref\rust and leaves
# PATH and the registry alone.
set -euo pipefail

HOST="${VB_REF_HOST:?Set VB_REF_HOST to the SSH alias of the Windows reference host}"
REPO_ROOT="$(CDPATH= cd -- "$(dirname -- "$0")/.." && pwd)"
RUST_VERSION="1.99.0"
RUSTUP_VERSION="1.28.2"
POWERSHELL=/mnt/c/Windows/System32/WindowsPowerShell/v1.0/powershell.exe
INSTALL=0
case "${1:-}" in
    "") ;;
    --install-rust) INSTALL=1 ;;
    *) echo "Unknown option $1" >&2; exit 2 ;;
esac

TMP="$(mktemp -d "${TMPDIR:-/tmp}/vb-winabi.XXXXXX")"
RUN="cabi-$(date +%s)-$$"
# The folder of this run, as WSL names it.
remote() { ssh -n -o BatchMode=yes -o ConnectTimeout=15 "$HOST" "base=\"\$($POWERSHELL -NoProfile -Command '[Console]::Write(\$env:LOCALAPPDATA)' </dev/null | tr -d '\r')\\\\visualblood-ref\\\\runs\\\\$RUN\"; folder=\"\$(wslpath -u \"\$base\")\"; $1"; }
cleanup() {
    remote '[ ! -d "$folder" ] || rm -rf -- "$folder"' || echo "The folder visualblood-ref\\runs\\$RUN could not be removed" >&2
    rm -rf -- "$TMP"
}
trap cleanup EXIT

SPACE="$TMP/space"
mkdir -p "$SPACE/pkg" "$SPACE/formats" "$SPACE/bindings" "$SPACE/data"
cd "$REPO_ROOT"
cp -R pkg/engine "$SPACE/pkg/engine"
cp -R pkg/host "$SPACE/pkg/host"
cp -R pkg/runtime "$SPACE/pkg/runtime"
cp -R formats/ovba "$SPACE/formats/ovba"
cp -R bindings/c "$SPACE/bindings/c"
mkdir -p "$SPACE/bindings/rust"
cp -R bindings/rust/{Cargo.toml,Cargo.lock,LICENSE,README.md,build.rs,src,tests,examples} "$SPACE/bindings/rust/"
cp package.lock "$SPACE/package.lock"
cat > "$SPACE/workspace.blood" <<'WORKSPACE'
Workspace {
    toolchain: "0.0.23"
    members: ["bindings/c", "formats/ovba", "pkg/engine", "pkg/host", "pkg/runtime"]
}
WORKSPACE
# The Rust tests read these by their place in the repository.
git ls-files tests/examples tests/probes tests/conformance LICENSE | tar cf - -T - | tar xf - -C "$SPACE"
python3 tools/reference/pack_xlsm.py -o "$SPACE/data/workbook.xlsm" tests/examples/hello.bas tests/examples/fibonacci.bas
python3 - "$SPACE/data" <<'PY'
import json, pathlib, sys, zipfile
data = pathlib.Path(sys.argv[1])
data.joinpath("vbaProject.bin").write_bytes(zipfile.ZipFile(data / "workbook.xlsm").read("xl/vbaProject.bin"))
# What Excel returned for VbaProbes.ProbeReport. Every row ends with CR LF.
result = json.load(open("tests/probes/observations/vba71-win64-excel-en-SG.json"))["result"]
data.joinpath("probes.txt").write_bytes("".join(row + "\r\n" for row in result["rows"]).encode())
PY

cat > "$SPACE/check.ps1" <<PS
\$installRust = $INSTALL
\$rustVersion = '$RUST_VERSION'
\$rustupVersion = '$RUSTUP_VERSION'
PS
cat >> "$SPACE/check.ps1" <<'PS'
$ErrorActionPreference = 'Continue'
$ProgressPreference = 'SilentlyContinue'
$root = Join-Path $env:LOCALAPPDATA 'visualblood-ref'
$env:PATH = "$root\blood-0.0.23\bin;$env:ProgramFiles\LLVM\bin;$env:PATH"
Set-Location $PSScriptRoot

function Step([string]$Name, [scriptblock]$Body) {
  # A program that writes to the error stream has not failed for that reason alone.
  & $Body 2>&1 | ForEach-Object { "$_" }
  if ($LASTEXITCODE -ne 0) { Write-Output "$Name failed with exit code $LASTEXITCODE"; exit 1 }
}

Write-Output '== Tools'
Step 'blood' { blood --version }
Step 'clang' { clang --version | Select-Object -First 1 }

Write-Output '== Blood package'
Step 'fetch' { blood pkg fetch }
Step 'tests' { blood test vb_cabi }
# Blood 0.0.23 builds no static library for Windows, so C and Rust both use the DLL.
New-Item -ItemType Directory -Force dll | Out-Null
Step 'DLL' { blood build bindings/c --emit cdylib --rt-prefix vb_rt --emit-header dll/visualblood_generated.h -o dll/visualblood.dll }
Get-ChildItem dll -File | ForEach-Object { "{0}: {1} bytes" -f $_.Name, $_.Length }
$exports = @(& llvm-readobj --coff-exports dll\visualblood.dll | Select-String 'Name: (\S+)' | ForEach-Object { $_.Matches[0].Groups[1].Value } | Sort-Object)
Write-Output "Exports: $($exports.Count)"
$foreign = @($exports | Where-Object { $_ -notmatch '^vb_' })
if ($foreign.Count) { Write-Output "Other names are exported: $($foreign -join ', ')" }

Write-Output '== C11 consumer'
$warnings = '-Wall', '-Wextra', '-Wpedantic', '-Werror'
$include = 'bindings/c/include'
$test = 'bindings/c/tests'
Step 'header drift' { clang -std=c23 @warnings -I $include -I dll -fsyntax-only $test/abi_drift_test.c }
Step 'header in C++' { clang -x c++ -std=c++17 @warnings -fsyntax-only $include/visualblood.h -Wno-pragma-once-outside-header }
Step 'header in C99' { clang -std=c99 @warnings -x c -fsyntax-only $include/visualblood.h }
$c = @('-std=c11') + $warnings + @('-D_CRT_SECURE_NO_WARNINGS', '-I', $include, "$test/c_consumer_test.c")
Step 'C with the DLL' { clang @c dll/visualblood.lib -o dll/consumer.exe }
Step 'C consumer' { & .\dll\consumer.exe tests/examples/hello.bas tests/examples/fibonacci.bas data/workbook.xlsm data/vbaProject.bin tests/probes/VbaProbes.bas data/probes.txt }

Write-Output '== Rust wrapper'
$own = Join-Path $root 'rust'
if ($installRust -and -not (Test-Path "$own\cargo\bin\cargo.exe")) {
  $env:RUSTUP_HOME = "$own\rustup"; $env:CARGO_HOME = "$own\cargo"
  $url = "https://static.rust-lang.org/rustup/archive/$rustupVersion/x86_64-pc-windows-msvc/rustup-init.exe"
  & curl.exe -fsSL --retry 3 -o rustup-init.exe $url
  & curl.exe -fsSL --retry 3 -o rustup-init.sha256 "$url.sha256"
  $wanted = ((Get-Content rustup-init.sha256 -Raw).Trim() -split '\s+')[0].ToLowerInvariant()
  $actual = (Get-FileHash rustup-init.exe -Algorithm SHA256).Hash.ToLowerInvariant()
  if ($wanted.Length -ne 64 -or $wanted -ne $actual) { Write-Output 'rustup-init.exe has another checksum'; exit 1 }
  & .\rustup-init.exe -y -q --no-modify-path --profile minimal --default-toolchain $rustVersion *> rustup.log
  if ($LASTEXITCODE -ne 0) { Write-Output 'Rust could not be installed'; exit 1 }
}
if (Test-Path "$own\cargo\bin\cargo.exe") {
  $env:RUSTUP_HOME = "$own\rustup"; $env:CARGO_HOME = "$own\cargo"
  $env:PATH = "$own\cargo\bin;$env:PATH"
}
if (-not (Get-Command cargo -ErrorAction SilentlyContinue)) {
  Write-Output 'Rust: left out, because this machine has no cargo'
} else {
  Step 'rustc' { rustc --version }
  $env:VISUALBLOOD_LIB_DIR = "$PSScriptRoot\dll"
  $env:PATH = "$PSScriptRoot\dll;$env:PATH"
  $env:VISUALBLOOD_TEST_XLSM = "$PSScriptRoot\data\workbook.xlsm"
  $env:VISUALBLOOD_TEST_PROBES = "$PSScriptRoot\data\probes.txt"
  Push-Location bindings/rust
  Step 'cargo test' { cargo test --locked --quiet }
  Pop-Location
}
Write-Output 'Windows C ABI check: PASS'
PS

tar czf "$TMP/space.tgz" -C "$SPACE" .
ssh -o BatchMode=yes -o ConnectTimeout=15 "$HOST" "cat > /tmp/$RUN.tgz" < "$TMP/space.tgz"
remote "mkdir -p \"\$folder\" && tar xzf /tmp/$RUN.tgz -C \"\$folder\" && rm -f /tmp/$RUN.tgz"
# The output may name folders of that machine, so they are taken out.
remote "$POWERSHELL -NoProfile -ExecutionPolicy Bypass -File \"\$base\\\\check.ps1\" </dev/null" 2>&1 |
    tr -d '\r' | sed -E 's/[A-Za-z]:[\\/]+[^ ]*visualblood-ref[\\/]+/...\//g'
