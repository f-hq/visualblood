#!/usr/bin/env bash
# Build vb.exe on a Windows host and verify native AOT executables produced by `vb.exe build`.
#
# Usage: VB_REF_HOST=<ssh-alias> tools/check-native-windows.sh
#
# Reaches the Windows host over SSH into WSL. Expects the pinned Blood 0.0.23 toolchain under
# %LOCALAPPDATA%\visualblood-ref\blood-0.0.23 and LLVM under %ProgramFiles%\LLVM\bin.
# Stages everything into a fresh run directory under %LOCALAPPDATA%\visualblood-ref\runs\
# and removes that directory on exit.
set -euo pipefail

HOST="${VB_REF_HOST:?Set VB_REF_HOST to the SSH alias of the Windows reference host}"
REPO_ROOT="$(CDPATH= cd -- "$(dirname -- "$0")/.." && pwd)"
POWERSHELL=/mnt/c/Windows/System32/WindowsPowerShell/v1.0/powershell.exe

TMP="$(mktemp -d "${TMPDIR:-/tmp}/vb-winnative.XXXXXX")"
RUN="native-$(date +%s)-$$"
remote() {
    ssh -n -o BatchMode=yes -o ConnectTimeout=15 "$HOST" \
        "base=\"\$($POWERSHELL -NoProfile -Command '[Console]::Write(\$env:LOCALAPPDATA)' </dev/null | tr -d '\r')\\\\visualblood-ref\\\\runs\\\\$RUN\"; folder=\"\$(wslpath -u \"\$base\")\"; $1"
}
cleanup() {
    remote '[ ! -d "$folder" ] || rm -rf -- "$folder"' || echo "Warning: visualblood-ref\\runs\\$RUN could not be removed" >&2
    rm -rf -- "$TMP"
}
trap cleanup EXIT

SPACE="$TMP/space"
mkdir -p "$SPACE"
cd "$REPO_ROOT"
# Ship the current working tree (tracked + untracked owned files, excluding target/captures).
git ls-files -co --exclude-standard |
    grep -vE '^(target/|tests/captures/)' |
    tar cf - -T - | tar xf - -C "$SPACE"

cat > "$SPACE/check_native.ps1" <<'PS'
$ErrorActionPreference = 'Continue'
$ProgressPreference = 'SilentlyContinue'
$root = Join-Path $env:LOCALAPPDATA 'visualblood-ref'
$env:PATH = "$root\blood-0.0.23\bin;$env:ProgramFiles\LLVM\bin;$env:PATH"
Set-Location $PSScriptRoot

$failures = New-Object System.Collections.Generic.List[string]
$passed = 0

function Fail([string]$Msg) {
    Write-Output "FAIL: $Msg"
    $script:failures.Add($Msg) | Out-Null
}

function Pass([string]$Msg) {
    Write-Output "PASS: $Msg"
    $script:passed++
}

# Capture stdout, stderr, and exit code separately without PowerShell wrapping stderr.
function Invoke-Captured([string]$Exe, [string[]]$Arguments, [string]$Cwd, [bool]$StripEnv) {
    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName = $Exe
    $psi.WorkingDirectory = $Cwd
    $psi.UseShellExecute = $false
    $psi.CreateNoWindow = $true
    $psi.RedirectStandardOutput = $true
    $psi.RedirectStandardError = $true
    $quoted = foreach ($a in $Arguments) {
        if ($a -match '[\s"]') { '"' + ($a -replace '"', '\"') + '"' } else { $a }
    }
    $psi.Arguments = ($quoted -join ' ')
    if ($StripEnv) {
        $psi.EnvironmentVariables['PATH'] = ''
        $psi.EnvironmentVariables.Remove('VB_ENGINE_DIR')
        $psi.EnvironmentVariables.Remove('BLOOD_HOME')
    }
    $p = New-Object System.Diagnostics.Process
    $p.StartInfo = $psi
    [void]$p.Start()
    $outTask = $p.StandardOutput.ReadToEndAsync()
    $errTask = $p.StandardError.ReadToEndAsync()
    $p.WaitForExit()
    return @{
        ExitCode = $p.ExitCode
        StdOut = $outTask.Result.Replace("`r`n", "`n")
        StdErr = $errTask.Result.Replace("`r`n", "`n")
    }
}

Write-Output '== Tools'
$bloodVer = (& blood --version 2>&1 | Out-String).Trim()
Write-Output $bloodVer
if ($LASTEXITCODE -ne 0) { Fail 'blood --version failed'; exit 1 }
$clangVer = (& clang --version 2>&1 | Select-Object -First 1)
Write-Output $clangVer
if ($LASTEXITCODE -ne 0) { Fail 'clang --version failed'; exit 1 }

Write-Output '== Build vb.exe'
& blood pkg fetch
if ($LASTEXITCODE -ne 0) { Fail 'blood pkg fetch failed'; exit 1 }
& blood build cli.main --opt 3 --lto thin -o vb.exe
if ($LASTEXITCODE -ne 0 -or -not (Test-Path vb.exe)) { Fail 'blood build cli.main failed'; exit 1 }
$vbExe = Join-Path $PSScriptRoot 'vb.exe'
Write-Output ("vb.exe: {0} bytes" -f (Get-Item $vbExe).Length)

$work = Join-Path $PSScriptRoot '_work'
New-Item -ItemType Directory -Force $work | Out-Null

function Check-Parity(
    [string]$Label,
    [string[]]$Files,
    [string[]]$BuildOpts,
    [string[]]$RunArgs,
    [string[]]$NativeArgs,
    [string]$ExpectedOut = '',
    [int]$ExpectedExit = -1
) {
    $exe = Join-Path $work ($Label + '.exe')
    $buildArgs = @('build') + $Files + $BuildOpts + @('-o', $exe)
    $b = Invoke-Captured $vbExe $buildArgs $PSScriptRoot $false
    if ($b.ExitCode -ne 0 -or -not (Test-Path $exe)) {
        Fail "$Label build exited $($b.ExitCode): $($b.StdErr.Trim())"
        return
    }
    $runAll = @('run') + $Files + $RunArgs
    $r = Invoke-Captured $vbExe $runAll $PSScriptRoot $false

    # Execute the native binary from an empty folder with empty PATH and no vb.exe/blood.exe.
    $empty = Join-Path $work ('empty-' + $Label)
    New-Item -ItemType Directory -Force $empty | Out-Null
    $n = Invoke-Captured $exe $NativeArgs $empty $true

    if ($r.ExitCode -ne $n.ExitCode) {
        Fail "$Label exit mismatch: vb run=$($r.ExitCode) native=$($n.ExitCode)`n  run stderr: $($r.StdErr.Trim())`n  nat stderr: $($n.StdErr.Trim())"
        return
    }
    if ($r.StdOut -ne $n.StdOut) {
        Fail "$Label stdout mismatch:`n  run: $($r.StdOut.Trim())`n  nat: $($n.StdOut.Trim())"
        return
    }
    if ($r.StdErr -ne $n.StdErr) {
        Fail "$Label stderr mismatch:`n  run: $($r.StdErr.Trim())`n  nat: $($n.StdErr.Trim())"
        return
    }
    if ($ExpectedExit -ge 0 -and $n.ExitCode -ne $ExpectedExit) {
        Fail "$Label expected exit $ExpectedExit, got $($n.ExitCode)"
        return
    }
    if ($ExpectedOut -ne '' -and $n.StdOut.TrimEnd("`n") -ne $ExpectedOut) {
        Fail "$Label expected stdout '$ExpectedOut', got '$($n.StdOut.TrimEnd("`n"))'"
        return
    }
    $bytes = (Get-Item $exe).Length
    Pass "$Label (exit=$($n.ExitCode), $bytes bytes)"
}

Write-Output '== Benchmarks (parity + empty-dir/empty-PATH standalone)'
Check-Parity 'hello' @('tests\examples\hello.bas') @() @() @() 'Hello, Visual Blood' 0
Check-Parity 'fib' @('bench\cases\fib_recursive\fib_batch.bas', 'bench\windows\WindowsFib.bas') `
    @('--entry', 'WindowsFib.FibBatch', '--max-instructions', '100000000000') `
    @('--entry', 'WindowsFib.FibBatch', '--max-instructions', '100000000000') `
    @() '2029500' 0
Check-Parity 'loop' @('bench\cases\long_loop_sum\loop_sum.bas', 'bench\windows\WindowsLoop.bas') `
    @('--entry', 'WindowsLoop.LoopBatch', '--max-instructions', '100000000000') `
    @('--entry', 'WindowsLoop.LoopBatch', '--max-instructions', '100000000000') `
    @() '70658252' 0
Check-Parity 'text' @('bench\cases\text_transforms\TextTransforms.bas', 'bench\windows\WindowsText.bas') `
    @('--entry', 'WindowsText.TextBatch', '--max-instructions', '100000000000') `
    @('--entry', 'WindowsText.TextBatch', '--max-instructions', '100000000000') `
    @() '924276' 0
Check-Parity 'arrays' @('bench\cases\array_byref\ArrayWork.bas', 'bench\windows\WindowsArrays.bas') `
    @('--entry', 'WindowsArrays.ArrayBatch', '--max-instructions', '100000000000') `
    @('--entry', 'WindowsArrays.ArrayBatch', '--max-instructions', '100000000000') `
    @() '77220' 0
Check-Parity 'objects' @('bench\cases\class_collection\AccountWork.bas', 'bench\cases\class_collection\Account.cls', 'bench\windows\WindowsClasses.bas') `
    @('--entry', 'WindowsClasses.ClassBatch', '--max-instructions', '100000000000') `
    @('--entry', 'WindowsClasses.ClassBatch', '--max-instructions', '100000000000') `
    @() '435887' 0

# Build a small vbgrep log with exactly 502 NEEDLE_A matches (WindowsGrep asserts 502).
$grepLog = Join-Path $work 'grep502.txt'
$grepContent = ("ok line`n" + ("NEEDLE_A hit`n" * 502) + "tail line`n")
[IO.File]::WriteAllText($grepLog, $grepContent, [Text.Encoding]::ASCII)
$grepExe = Join-Path $work 'vbgrep.exe'
$gb = Invoke-Captured $vbExe @('build', 'bench\cases\vbgrep\vbgrep.bas', 'bench\windows\WindowsGrep.bas', '--entry', 'WindowsGrep.GrepBatch', '--max-instructions', '100000000000', '--max-storage-bytes', '1000000000', '-o', $grepExe) $PSScriptRoot $false
if ($gb.ExitCode -ne 0) {
    Fail "vbgrep build exited $($gb.ExitCode): $($gb.StdErr.Trim())"
} else {
    $gr = Invoke-Captured $vbExe @('run', 'bench\cases\vbgrep\vbgrep.bas', 'bench\windows\WindowsGrep.bas', '--entry', 'WindowsGrep.GrepBatch', '--max-instructions', '100000000000', '--max-storage-bytes', '1000000000', '--arg-file', $grepLog, '--arg', 'NEEDLE_A') $PSScriptRoot $false
    $gEmpty = Join-Path $work 'empty-vbgrep'
    New-Item -ItemType Directory -Force $gEmpty | Out-Null
    $gn = Invoke-Captured $grepExe @('--arg-file', $grepLog, '--arg', 'NEEDLE_A') $gEmpty $true
    if ($gr.ExitCode -eq 0 -and $gn.ExitCode -eq 0 -and $gr.StdOut -eq $gn.StdOut -and $gn.StdOut.TrimEnd("`n") -eq '502') {
        Pass "vbgrep (exit=0, $((Get-Item $grepExe).Length) bytes)"
    } else {
        Fail "vbgrep parity failed: run=($($gr.ExitCode),$($gr.StdOut.Trim())) nat=($($gn.ExitCode),$($gn.StdOut.Trim())) err=$($gn.StdErr.Trim())"
    }
}

Write-Output '== Standalone tasks'
$logPipeArg = Join-Path $PSScriptRoot 'tests\tasks\log-pipeline\access.log.txt'
$lpExe = Join-Path $work 'log_pipeline.exe'
$lpb = Invoke-Captured $vbExe @('build', 'tests\tasks\log-pipeline\Pipeline.bas', 'tests\tasks\log-pipeline\TextTools.bas', 'tests\tasks\log-pipeline\Service.cls', '--entry', 'Pipeline.Report', '-o', $lpExe) $PSScriptRoot $false
if ($lpb.ExitCode -ne 0) {
    Fail "log_pipeline build failed: $($lpb.StdErr.Trim())"
} else {
    $lpr = Invoke-Captured $vbExe @('run', 'tests\tasks\log-pipeline\Pipeline.bas', 'tests\tasks\log-pipeline\TextTools.bas', 'tests\tasks\log-pipeline\Service.cls', '--entry', 'Pipeline.Report', '--arg-file', $logPipeArg, '--arg', '300') $PSScriptRoot $false
    $lpEmpty = Join-Path $work 'empty-logpipe'
    New-Item -ItemType Directory -Force $lpEmpty | Out-Null
    $lpn = Invoke-Captured $lpExe @('--arg-file', $logPipeArg, '--arg', '300') $lpEmpty $true
    if ($lpr.ExitCode -eq $lpn.ExitCode -and $lpr.StdOut -eq $lpn.StdOut -and $lpr.StdErr -eq $lpn.StdErr) {
        Pass "log_pipeline (exit=$($lpn.ExitCode), $((Get-Item $lpExe).Length) bytes)"
    } else {
        Fail "log_pipeline parity failed: runExit=$($lpr.ExitCode) natExit=$($lpn.ExitCode)"
    }
}
Check-Parity 'vb6_ledger' @('tests\tasks\vb6-ledger\Ledger.vbp') @() @() @() '' 0
Check-Parity 'vbs_inventory' @('tests\tasks\vbs-inventory\inventory.vbs') @() @() @() '' 0

Write-Output '== Error and limit cases'
$ovBas = Join-Path $work 'overflow.bas'
[IO.File]::WriteAllText($ovBas, "Option Explicit`nPublic Sub Main()`n    Dim a As Integer, b As Integer, x As Long`n    a = 2000: b = 365: x = a * b`nEnd Sub`n", [Text.Encoding]::ASCII)
Check-Parity 'err_overflow' @($ovBas) @() @() @() '' 4

$loopExe = Join-Path $work 'err_loop.exe'
$lb = Invoke-Captured $vbExe @('build', 'tests\tasks\loop-forever\Forever.bas', '--max-instructions', '500', '-o', $loopExe) $PSScriptRoot $false
if ($lb.ExitCode -ne 0) {
    Fail "err_loop build failed: $($lb.StdErr.Trim())"
} else {
    $lr = Invoke-Captured $vbExe @('run', 'tests\tasks\loop-forever\Forever.bas', '--max-instructions', '500') $PSScriptRoot $false
    $ln = Invoke-Captured $loopExe @() $work $true
    if ($lr.ExitCode -eq 5 -and $ln.ExitCode -eq 5 -and $lr.StdErr -eq $ln.StdErr -and $lr.StdOut -eq $ln.StdOut) {
        Pass 'err_loop (exit=5, identical stderr)'
    } else {
        Fail "err_loop parity failed: run=($($lr.ExitCode),$($lr.StdErr.Trim())) nat=($($ln.ExitCode),$($ln.StdErr.Trim()))"
    }
}
Check-Parity 'err_recursion' @('tests\tasks\deep-recursion\Deep.bas') @() @() @() '' 5
Check-Parity 'err_memory' @('tests\tasks\memory-bomb\Bomb.bas') @() @() @() '' 5

$badUtf8 = Join-Path $work 'bad.bin'
[IO.File]::WriteAllBytes($badUtf8, [byte[]](0xFF, 0xFE, 0xFD))
Check-Parity 'err_utf8' @('tests\tasks\arg-not-utf8\Echo.bas') @() @('--arg-file', $badUtf8) @('--arg-file', $badUtf8) '' 3

Write-Output '== Windows paths, default .exe suffix, overwrite, --emit-blood, refusals'
$spDir = Join-Path $work 'dir with spaces'
New-Item -ItemType Directory -Force $spDir | Out-Null
$spSrc = Join-Path $spDir 'my hello.bas'
$spOut = Join-Path $spDir 'my hello.exe'
Copy-Item 'tests\examples\hello.bas' $spSrc
$sb = Invoke-Captured $vbExe @('build', $spSrc, '--opt', '0', '-o', $spOut) $PSScriptRoot $false
$sn = if ($sb.ExitCode -eq 0 -and (Test-Path $spOut)) { Invoke-Captured $spOut @() $spDir $true } else { @{ ExitCode = -1; StdOut = '' } }
if ($sb.ExitCode -eq 0 -and $sn.ExitCode -eq 0 -and $sn.StdOut.TrimEnd("`n") -eq 'Hello, Visual Blood') {
    Pass 'spaces_and_opt0'
} else {
    Fail "spaces_and_opt0 failed: build=$($sb.ExitCode) run=$($sn.ExitCode)"
}

# Overwrite existing output atomically.
$ow = Invoke-Captured $vbExe @('build', 'tests\examples\hello.bas', '-o', $spOut) $PSScriptRoot $false
if ($ow.ExitCode -eq 0) { Pass 'overwrite_existing_exe' } else { Fail "overwrite_existing_exe: $($ow.StdErr.Trim())" }

# Default output name gets .exe on Windows and cross-cwd find_engine works without VB_ENGINE_DIR.
$otherCwd = Join-Path $work 'other_cwd'
New-Item -ItemType Directory -Force $otherCwd | Out-Null
$df = Invoke-Captured $vbExe @('build', (Join-Path $PSScriptRoot 'tests\examples\hello.bas')) $otherCwd $false
$defExe = Join-Path $otherCwd 'hello.exe'
if ($df.ExitCode -eq 0 -and (Test-Path $defExe)) {
    $dn = Invoke-Captured $defExe @() $otherCwd $true
    if ($dn.ExitCode -eq 0 -and $dn.StdOut.TrimEnd("`n") -eq 'Hello, Visual Blood') {
        Pass 'default_exe_suffix_cross_cwd'
    } else {
        Fail "default_exe_suffix_cross_cwd run failed: $($dn.ExitCode)"
    }
} else {
    Fail "default_exe_suffix_cross_cwd build failed: $($df.StdErr.Trim())"
}

# --emit-blood and re-emit.
$emitDir = Join-Path $work 'emitted blood'
$em1 = Invoke-Captured $vbExe @('build', 'tests\examples\hello.bas', '--emit-blood', $emitDir) $PSScriptRoot $false
$em2 = Invoke-Captured $vbExe @('build', 'tests\examples\hello.bas', '--emit-blood', $emitDir) $PSScriptRoot $false
if ($em1.ExitCode -eq 0 -and $em2.ExitCode -eq 0 -and (Test-Path (Join-Path $emitDir 'vba_prog\tables.blood'))) {
    Pass 'emit_and_reemit'
} else {
    Fail "emit_and_reemit failed: em1=$($em1.ExitCode) em2=$($em2.ExitCode)"
}

# Refusal: output equals source file.
$ref1 = Invoke-Captured $vbExe @('build', 'tests\examples\hello.bas', '-o', 'tests\examples\hello.bas') $PSScriptRoot $false
if ($ref1.ExitCode -eq 2) { Pass 'refuse_overwrite_source' } else { Fail "refuse_overwrite_source: got $($ref1.ExitCode)" }

# Refusal: missing parent folder.
$ref2 = Invoke-Captured $vbExe @('build', 'tests\examples\hello.bas', '-o', (Join-Path $work 'no_such_dir\out.exe')) $PSScriptRoot $false
if ($ref2.ExitCode -eq 2) { Pass 'refuse_missing_parent' } else { Fail "refuse_missing_parent: got $($ref2.ExitCode)" }

# Refusal: non-empty foreign --emit-blood folder.
$foreign = Join-Path $work 'foreign_dir'
New-Item -ItemType Directory -Force $foreign | Out-Null
[IO.File]::WriteAllText((Join-Path $foreign 'keep.txt'), 'keep')
$ref3 = Invoke-Captured $vbExe @('build', 'tests\examples\hello.bas', '--emit-blood', $foreign) $PSScriptRoot $false
if ($ref3.ExitCode -eq 2 -and (Test-Path (Join-Path $foreign 'keep.txt'))) {
    Pass 'refuse_foreign_emit_dir'
} else {
    Fail "refuse_foreign_emit_dir: got $($ref3.ExitCode)"
}

Write-Output "SUMMARY: passed=$passed failed=$($failures.Count)"
if ($failures.Count -gt 0) {
    exit 1
}
Write-Output 'Windows native AOT check: PASS'
PS

tar czf "$TMP/space.tgz" -C "$SPACE" .
ssh -o BatchMode=yes -o ConnectTimeout=15 "$HOST" "cat > /tmp/$RUN.tgz" < "$TMP/space.tgz"
remote "mkdir -p \"\$folder\" && tar xzf /tmp/$RUN.tgz -C \"\$folder\" && rm -f /tmp/$RUN.tgz"
remote "$POWERSHELL -NoProfile -ExecutionPolicy Bypass -File \"\$base\\\\check_native.ps1\" </dev/null" 2>&1 |
    tr -d '\r' | sed -E 's/[A-Za-z]:[\\/]+[^ ]*visualblood-ref[\\/]+/...\//g'
