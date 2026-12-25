#!/bin/sh
# Build Visual Blood 98 as a native program: one file, no browser, no HTML and no JavaScript.
#
# Usage: tools/build-vb98-native.sh              builds target/vb98-native for this machine
#        tools/build-vb98-native.sh --check      only checks the package and its lint findings
#        VB_REF_HOST=<ssh-alias> tools/build-vb98-native.sh --windows
#            builds vb98.exe from the last commit on a Windows machine that is reached over SSH into
#            WSL, lets its graphics card draw one picture, and copies that to target/vb98-windows.png.
#            A session over SSH has no screen, so a real window has to be opened at the machine
#
# Linux needs these libraries with their headers for a window: wayland-client or xcb, xkbcommon,
# wgpu_native, freetype, harfbuzz and fontconfig. Without them the program builds, and ends with
# exit code 2 when it starts. Windows needs nothing else than Windows.
set -eu

export PATH="$HOME/.blood/bin:$HOME/.local/bin:$PATH"
REPO_ROOT="$(CDPATH= cd -- "$(dirname -- "$0")/.." && pwd)"
SPACE="$REPO_ROOT/target/vb98-native-workspace"
cd "$REPO_ROOT"

# The root workspace leaves the desktop out, because it must build without desktop libraries. So
# this makes a workspace of its own from copies. $1 is the folder.
stage() {
    for package in apps/vb98 apps/vb98-native pkg/engine pkg/runtime; do
        mkdir -p "$1/$package"
        # A source file that no longer exists must not stay in the copy.
        rm -f "$1/$package"/*.blood
        cp "$package"/*.blood "$1/$package/"
    done
    cp apps/vb98-native/package.lock "$1/package.lock"
    cat > "$1/workspace.blood" <<'WORKSPACE'
Workspace {
    toolchain: "0.0.21"
    members: ["apps/vb98", "apps/vb98-native", "pkg/engine", "pkg/runtime"]
}
WORKSPACE
}

on_windows() {
    HOST="${VB_REF_HOST:?Set VB_REF_HOST to the SSH alias of the Windows reference host}"
    [ -z "$(git status --porcelain -- apps/vb98 apps/vb98-native pkg/engine pkg/runtime)" ] || { echo "Commit the changes first" >&2; exit 1; }
    id="$(git rev-parse HEAD:apps/vb98 HEAD:apps/vb98-native HEAD:pkg/engine HEAD:pkg/runtime | sha256sum | cut -c1-16)"
    stage "$SPACE"
    cat > "$SPACE/build.ps1" <<'PS'
$ErrorActionPreference = 'Continue'
$root = Join-Path $env:LOCALAPPDATA 'visualblood-ref'
$env:PATH = "$root\blood-0.0.21\bin;$env:ProgramFiles\LLVM\bin;$env:PATH"
Set-Location $PSScriptRoot
blood pkg fetch
if ($LASTEXITCODE -ne 0) { exit 1 }
$clock = [Diagnostics.Stopwatch]::StartNew()
blood build vb98_native.main --opt 3 --lto thin -o vb98.exe
if ($LASTEXITCODE -ne 0) { exit 1 }
# A double click must not open a console next to the desktop. Blood has no option for that, so this
# sets the subsystem of the finished file from console (3) to windows (2), as Microsoft's editbin does.
$path = Join-Path $PSScriptRoot 'vb98.exe'
$bytes = [IO.File]::ReadAllBytes($path)
$field = [BitConverter]::ToInt32($bytes, 0x3C) + 24 + 68
if ($bytes[$field] -ne 3) { Write-Output 'vb98.exe: the subsystem is not where it should be'; exit 1 }
$bytes[$field] = 2
[IO.File]::WriteAllBytes($path, $bytes)
$file = Get-Item vb98.exe
Write-Output ("vb98.exe: {0} bytes, built in {1:n0} s" -f $file.Length, $clock.Elapsed.TotalSeconds)
Write-Output ("SHA-256: " + (Get-FileHash vb98.exe -Algorithm SHA256).Hash.ToLowerInvariant())
# This mode of Blood's window code draws without a window, so nobody at the machine is disturbed.
Remove-Item vb98.png -ErrorAction SilentlyContinue
$run = Start-Process -FilePath .\vb98.exe -ArgumentList '--headless-render', 'vb98.png', '--frames', '90' -NoNewWindow -PassThru -RedirectStandardOutput run.txt -RedirectStandardError errors.txt
$null = $run.Handle
if (-not $run.WaitForExit(60000)) { $run.Kill(); Write-Output 'vb98.exe did not end'; exit 1 }
Get-Content run.txt, errors.txt
Write-Output "vb98.exe ended with $($run.ExitCode)"
if ($run.ExitCode -ne 0 -or -not (Test-Path vb98.png)) { exit 1 }
$names = & "$env:ProgramFiles\LLVM\bin\llvm-readobj.exe" --coff-imports vb98.exe | Select-String 'Name: (\S+)' | ForEach-Object { $_.Matches[0].Groups[1].Value } | Sort-Object -Unique
Write-Output ("DLLs: " + ($names -join ', '))
PS
    # The folder is under %LOCALAPPDATA%\visualblood-ref, next to the pinned Blood.
    # shellcheck disable=SC2016
    remote='set -eu
powershell=/mnt/c/Windows/System32/WindowsPowerShell/v1.0/powershell.exe
base="$($powershell -NoProfile -Command "[Console]::Write(\$env:LOCALAPPDATA)" </dev/null | tr -d "\r")\\visualblood-ref\\src\\vb98-$1"
folder="$(wslpath -u "$base")"'
    tar czf - -C "$SPACE" apps pkg package.lock workspace.blood build.ps1 |
        ssh -o BatchMode=yes -o ConnectTimeout=15 "$HOST" "set -- $id; $remote; mkdir -p \"\$folder\"; tar xzf - -C \"\$folder\""
    # The output may name folders of that machine, so they are taken out.
    status=0
    ssh -n -o BatchMode=yes "$HOST" "set -- $id; $remote; \$powershell -NoProfile -ExecutionPolicy Bypass -File \"\$base\\build.ps1\"" \
        > target/vb98-windows.txt 2>&1 || status=$?
    tr -d '\r' < target/vb98-windows.txt | sed 's/[A-Z]:\\[^ ]*\\visualblood-ref\\[^ ]*\\/.../g'
    [ "$status" -eq 0 ] || { echo "The Windows build failed" >&2; exit 1; }
    echo "Folder: src/vb98-$id"
    ssh -n -o BatchMode=yes "$HOST" "set -- $id; $remote; cat \"\$folder/vb98.png\"" > target/vb98-windows.png
    echo "Picture: target/vb98-windows.png, $(wc -c < target/vb98-windows.png | tr -d ' ') bytes"
}

mkdir -p target
case "${1:-}" in
    --windows) on_windows ;;
    --check)
        stage "$SPACE"
        cd "$SPACE"
        blood check
        blood lint vb98_native
        ;;
    "")
        stage "$SPACE"
        cd "$SPACE"
        blood build vb98_native.main --opt 3 --lto thin -o "$REPO_ROOT/target/vb98-native"
        echo "target/vb98-native: $(wc -c < "$REPO_ROOT/target/vb98-native" | tr -d ' ') bytes"
        ;;
    *) echo "Unknown option $1" >&2; exit 2 ;;
esac
