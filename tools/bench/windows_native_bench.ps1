<#
  windows_native_bench.ps1 - 3-way paired timing of Excel VBA 7.1 vs vb.exe run (VM) vs
  vb.exe build (Native AOT .exe) on one Windows machine.

  tools/bench/run_windows_native_bench.py stages the files and starts this with -Launch.
  Pairs alternate symmetrically (excel, vm, native then native, vm, excel). The three never run
  at the same time. Every sample verifies its exact return type/checksum.

  Safety rules:
  - Changes no registry value and no Office setting.
  - Refuses to start while another Excel runs, and stops only Excel processes it started.
  - Never touches any Word render service or desktop app.
#>
param(
  [Parameter(Mandatory = $true)][string]$RunDir,
  [switch]$Launch
)

$ErrorActionPreference = 'Stop'
$log = Join-Path $RunDir 'run.log'
$out = Join-Path $RunDir 'capture.json'
$done = Join-Path $RunDir 'done.flag'
$pidFile = Join-Path $RunDir 'owned-pids.txt'

function Write-Log([string]$Text) { $Text | Add-Content -LiteralPath $log -Encoding UTF8 }

function Stop-OwnedExcel([int]$OwnedPid, [long]$StartTicks) {
  $p = Get-Process -Id $OwnedPid -ErrorAction SilentlyContinue
  if ($p -and $p.ProcessName -eq 'EXCEL' -and $p.StartTime.ToUniversalTime().Ticks -eq $StartTicks) {
    Stop-Process -Id $OwnedPid -Force -ErrorAction SilentlyContinue
  }
}

if ($Launch) {
  $timeoutSeconds = 600
  $self = $MyInvocation.MyCommand.Path
  $psArgs = "-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File `"$self`" -RunDir `"$RunDir`""
  $taskName = 'vbnat-' + [guid]::NewGuid().ToString('N').Substring(0, 12)
  $task = $null
  $child = $null
  $finished = $false
  try {
    if ([Diagnostics.Process]::GetCurrentProcess().SessionId -eq 0) {
      $task = Register-ScheduledTask -TaskName $taskName -Force `
        -Action (New-ScheduledTaskAction -Execute 'powershell.exe' -Argument $psArgs) `
        -Principal (New-ScheduledTaskPrincipal -UserId "$env:USERDOMAIN\$env:USERNAME" -LogonType Interactive -RunLevel Limited) `
        -Settings (New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -Priority 4)
      Start-ScheduledTask -TaskName $taskName
    } else {
      $child = Start-Process powershell.exe -ArgumentList $psArgs -WindowStyle Hidden -PassThru
    }
    $deadline = (Get-Date).AddSeconds($timeoutSeconds)
    while (-not (Test-Path -LiteralPath $done) -and (Get-Date) -lt $deadline) { Start-Sleep -Seconds 1 }
    $finished = Test-Path -LiteralPath $done
    if (-not $finished) {
      if ($task) { Stop-ScheduledTask -TaskName $taskName -ErrorAction SilentlyContinue }
      if ($child -and -not $child.HasExited) { Stop-Process -Id $child.Id -Force -ErrorAction SilentlyContinue }
      if (Test-Path -LiteralPath $pidFile) {
        foreach ($line in Get-Content -LiteralPath $pidFile) {
          $f = $line -split '\|'
          Stop-OwnedExcel ([int]$f[0]) ([long]$f[1])
        }
      }
    }
  } finally {
    if ($task) { Unregister-ScheduledTask -TaskName $taskName -Confirm:$false -ErrorAction SilentlyContinue }
  }
  if (Test-Path -LiteralPath $log) { Get-Content -LiteralPath $log }
  if (-not $finished) { Write-Output "Benchmark timed out after $timeoutSeconds s."; exit 124 }
  $status = (Get-Content -LiteralPath $done -Raw).Trim()
  Write-Output "STATUS=$status"
  if ($status -ne 'OK') { exit 1 }
  exit 0
}

Add-Type -TypeDefinition @"
using System;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Threading;

public class VbNatRun {
    public long Start, Stop, PeakWorkingSet;
    public int ExitCode;
    public string Output, Error;
}

public static class VbNatBench {
    [DllImport("user32.dll", SetLastError = true)]
    public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint processId);

    [StructLayout(LayoutKind.Sequential)]
    struct Counters {
        public uint cb, PageFaultCount;
        public UIntPtr PeakWorkingSetSize, WorkingSetSize, A, B, C, D, PagefileUsage, PeakPagefileUsage;
    }
    [DllImport("kernel32.dll", SetLastError = true)]
    static extern bool K32GetProcessMemoryInfo(IntPtr process, out Counters counters, uint size);

    [DllImport("kernel32.dll")]
    static extern bool GetSystemTimes(out long idle, out long kernel, out long user);

    public static VbNatRun Run(string exe, string arguments, string folder) {
        var info = new ProcessStartInfo(exe, arguments) {
            UseShellExecute = false, CreateNoWindow = true, WorkingDirectory = folder,
            RedirectStandardOutput = true, RedirectStandardError = true
        };
        var run = new VbNatRun();
        using (var p = new Process { StartInfo = info }) {
            run.Start = Stopwatch.GetTimestamp();
            p.Start();
            run.Output = p.StandardOutput.ReadToEnd();
            p.WaitForExit();
            run.Stop = Stopwatch.GetTimestamp();
            run.Error = p.StandardError.ReadToEnd();
            run.ExitCode = p.ExitCode;
            Counters c;
            if (K32GetProcessMemoryInfo(p.Handle, out c, (uint)Marshal.SizeOf(typeof(Counters))))
                run.PeakWorkingSet = (long)c.PeakWorkingSetSize;
        }
        return run;
    }

    public static double BusyPercent(int milliseconds) {
        long i0, k0, u0, i1, k1, u1;
        GetSystemTimes(out i0, out k0, out u0);
        Thread.Sleep(milliseconds);
        GetSystemTimes(out i1, out k1, out u1);
        double all = (k1 - k0) + (u1 - u0);
        return all > 0 ? 100.0 * (all - (i1 - i0)) / all : 0;
    }
}
"@

function Start-OwnedExcel {
  $from = Get-Date
  $xl = New-Object -ComObject Excel.Application
  $id = [uint32]0
  [void][VbNatBench]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$id)
  $process = Get-Process -Id ([int]$id)
  if ($process.StartTime -lt $from.AddSeconds(-1)) { throw 'COM returned an Excel that was already running.' }
  $ticks = $process.StartTime.ToUniversalTime().Ticks
  "$id|$ticks" | Add-Content -LiteralPath $pidFile -Encoding ASCII
  $xl.DisplayAlerts = $false
  $xl.EnableEvents = $false
  return @{ xl = $xl; process = $process; ticks = $ticks }
}

function Stop-Excel($Own, $Book) {
  try { if ($Book) { $Book.Close($false) } } catch {}
  try { $Own.xl.Quit() } catch {}
  if ($Book) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($Book) }
  [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($Own.xl)
  [GC]::Collect(); [GC]::WaitForPendingFinalizers()
  if (-not $Own.process.WaitForExit(10000)) { Stop-OwnedExcel $Own.process.Id $Own.ticks }
}

function Invoke-Proc([string]$ExePath, [string]$Arguments) {
  $r = [VbNatBench]::Run($ExePath, $Arguments, $RunDir)
  if ($r.ExitCode -ne 0) { throw "$ExePath exited with $($r.ExitCode): $($r.Error)" }
  return [ordered]@{
    start = $r.Start; stop = $r.Stop; output = $r.Output; peak_working_set_bytes = $r.PeakWorkingSet
  }
}

function Assert-ExcelIsOurs([int]$Allowed) {
  $others = @(Get-Process EXCEL -ErrorAction SilentlyContinue | Where-Object { $_.Id -ne $Allowed })
  if ($others.Count) { throw 'Another Excel is running.' }
}

$status = 'FAIL'
$own = $null
$book = $null
try {
  $config = Get-Content -LiteralPath (Join-Path $RunDir 'run-config.json') -Raw -Encoding UTF8 | ConvertFrom-Json
  $exe = Join-Path $RunDir 'vb.exe'
  $capturedAt = (Get-Date).ToUniversalTime()
  Assert-ExcelIsOurs 0

  # Ensure Blood + LLVM are on PATH for vb.exe build; VB_ENGINE_DIR points at the staged engine.
  $root = Join-Path $env:LOCALAPPDATA 'visualblood-ref'
  $env:PATH = "$root\blood-0.0.21\bin;$env:ProgramFiles\LLVM\bin;$env:PATH"
  $env:VB_ENGINE_DIR = $config.engine_dir

  # Compile all native executables before starting Excel so build load never disturbs timings.
  $nativeDir = Join-Path $RunDir 'native'
  New-Item -ItemType Directory -Force $nativeDir | Out-Null
  $nativeMeta = [ordered]@{}
  foreach ($w in $config.workloads) {
    $outExe = Join-Path $nativeDir ($w.id + '.exe')
    $buildArgs = "$($w.build_arguments) -o `"$outExe`""
    $br = [VbNatBench]::Run($exe, $buildArgs, $RunDir)
    if ($br.ExitCode -ne 0 -or -not (Test-Path -LiteralPath $outExe)) {
      throw "vb.exe build $($w.id) failed ($($br.ExitCode)): $($br.Error)"
    }
    $buildMs = ($br.Stop - $br.Start) * 1000.0 / [Diagnostics.Stopwatch]::Frequency
    $nativeMeta[$w.id] = [ordered]@{
      exe = $outExe
      build_ms = [math]::Round($buildMs, 1)
      bytes = (Get-Item -LiteralPath $outExe).Length
      sha256 = (Get-FileHash -LiteralPath $outExe -Algorithm SHA256).Hash.ToLowerInvariant()
    }
    Write-Log ("Built $($w.id): {0:N0} bytes in {1:N1} ms" -f $nativeMeta[$w.id].bytes, $buildMs)
  }
  $helloExe = Join-Path $nativeDir 'hello.exe'
  $hbr = [VbNatBench]::Run($exe, "build hello.bas --opt 3 -o `"$helloExe`"", $RunDir)
  if ($hbr.ExitCode -ne 0 -or -not (Test-Path -LiteralPath $helloExe)) {
    throw "vb.exe build hello failed ($($hbr.ExitCode)): $($hbr.Error)"
  }
  $helloMeta = [ordered]@{
    build_ms = [math]::Round(($hbr.Stop - $hbr.Start) * 1000.0 / [Diagnostics.Stopwatch]::Frequency, 1)
    bytes = (Get-Item -LiteralPath $helloExe).Length
    sha256 = (Get-FileHash -LiteralPath $helloExe -Algorithm SHA256).Hash.ToLowerInvariant()
  }

  $own = Start-OwnedExcel
  $xl = $own.xl
  $book = $xl.Workbooks.Open((Join-Path $RunDir 'r02.xlsm'), 0, $true)
  $frequency = [long]$xl.Run('ExcelTimer.Frequency')
  if ($frequency -ne [Diagnostics.Stopwatch]::Frequency) { throw 'Timer frequencies differ.' }
  $length = $xl.Run('ExcelTimer.LoadTexts', (Join-Path $RunDir 'log.txt'), (Join-Path $RunDir 'source.txt'))
  if ($length -ne $config.text_bytes) { throw "Excel read $length chars instead of $($config.text_bytes)." }

  $workloads = [ordered]@{}
  foreach ($w in $config.workloads) {
    Assert-ExcelIsOurs $own.process.Id
    $natExe = $nativeMeta[$w.id].exe
    $busy = [VbNatBench]::BusyPercent(2000)
    $excel = { [string]$xl.Run('ExcelTimer.TimeBatch', $w.id) }
    $warmups = @()
    for ($i = 0; $i -lt $config.warmups; $i++) {
      $warmups += , ([ordered]@{
        excel = (& $excel)
        vm = (Invoke-Proc $exe $w.arguments)
        native = (Invoke-Proc $natExe $w.native_arguments)
      })
    }
    $pairs = @()
    for ($i = 0; $i -lt $config.pairs; $i++) {
      if ($i % 2 -eq 0) {
        $e = & $excel
        $v = Invoke-Proc $exe $w.arguments
        $n = Invoke-Proc $natExe $w.native_arguments
        $order = 'excel-vm-native'
      } else {
        $n = Invoke-Proc $natExe $w.native_arguments
        $v = Invoke-Proc $exe $w.arguments
        $e = & $excel
        $order = 'native-vm-excel'
      }
      $pairs += , ([ordered]@{ order = $order; excel = $e; vm = $v; native = $n })
    }
    $nothing = @()
    for ($i = 0; $i -lt $config.pairs; $i++) { $nothing += , (Invoke-Proc $exe $w.nothing_arguments) }
    $workloads[$w.id] = [ordered]@{
      background_busy_percent_before = $busy
      background_busy_percent_after = [VbNatBench]::BusyPercent(2000)
      build_ms = $nativeMeta[$w.id].build_ms
      native_bytes = $nativeMeta[$w.id].bytes
      native_sha256 = $nativeMeta[$w.id].sha256
      warmups = $warmups; pairs = $pairs; vb_nothing = $nothing
    }
    Write-Log "Finished $($w.id)."
  }
  $vbe7 = Join-Path (Split-Path -Parent (Split-Path -Parent $own.process.MainModule.FileName)) `
    'vfs\ProgramFilesCommonX64\Microsoft Shared\VBA\VBA7.1\VBE7.DLL'
  $office = [ordered]@{
    excel_file_version = [string]$own.process.MainModule.FileVersionInfo.FileVersion
    excel_program_bytes = (Get-Item -LiteralPath $own.process.MainModule.FileName).Length
    vbe7_file_version = if (Test-Path -LiteralPath $vbe7) { (Get-Item -LiteralPath $vbe7).VersionInfo.FileVersion } else { 'unknown' }
    operating_system = [string]$xl.OperatingSystem
  }
  Stop-Excel $own $book
  $own = $null; $book = $null

  # Cold start comparison: Excel vs vb.exe run vs native hello.exe
  $launches = @()
  $busy = [VbNatBench]::BusyPercent(2000)
  for ($i = 0; $i -lt $config.launches; $i++) {
    $order = if ($i % 2 -eq 0) { @('excel', 'vm', 'native') } else { @('native', 'vm', 'excel') }
    $sample = [ordered]@{ order = ($order -join '-') }
    foreach ($who in $order) {
      if ($who -eq 'vm') { $sample.vm = Invoke-Proc $exe $config.hello_arguments; continue }
      if ($who -eq 'native') { $sample.native = Invoke-Proc $helloExe ''; continue }
      Assert-ExcelIsOurs 0
      $t0 = [Diagnostics.Stopwatch]::GetTimestamp()
      $own = Start-OwnedExcel
      $book = $own.xl.Workbooks.Open((Join-Path $RunDir 'hello.xlsm'), 0, $true)
      $value = [string]$own.xl.Run('ExcelHello.RunHello')
      $t1 = [Diagnostics.Stopwatch]::GetTimestamp()
      $own.process.Refresh()
      $sample.excel = [ordered]@{
        start = $t0; stop = $t1; output = $value; peak_working_set_bytes = $own.process.PeakWorkingSet64
      }
      Stop-Excel $own $book
      $own = $null; $book = $null
    }
    $launches += , $sample
    Start-Sleep -Milliseconds 400
  }
  Write-Log 'Finished cold starts.'

  $cpu = Get-CimInstance Win32_Processor | Select-Object -First 1
  $os = Get-CimInstance Win32_OperatingSystem
  $battery = Get-CimInstance Win32_Battery -ErrorAction SilentlyContinue | Select-Object -First 1
  [ordered]@{
    schema = 1
    kind = 'windows_native_r02_raw'
    captured_at_utc = $capturedAt.ToString('yyyy-MM-ddTHH:mm:ssZ')
    config = $config
    timer_frequency_hz = $frequency
    environment = [ordered]@{
      cpu = $cpu.Name.Trim()
      logical_processors = [int]$cpu.NumberOfLogicalProcessors
      total_memory_bytes = [long]$os.TotalVisibleMemorySize * 1024
      windows = $os.Caption.Trim()
      os_version = $os.Version
      power_scheme = ((powercfg /getactivescheme) -join ' ').Trim()
      on_battery = [bool]($battery -and [int]$battery.BatteryStatus -eq 1)
      locale = (Get-Culture).Name
    }
    office = $office
    vb_version = [VbNatBench]::Run($exe, '--version', $RunDir).Output.Trim()
    vb_program_bytes = (Get-Item -LiteralPath $exe).Length
    hello_native = $helloMeta
    workloads = $workloads
    launch_background_busy_percent = $busy
    launches = $launches
  } | ConvertTo-Json -Depth 8 -Compress | Set-Content -LiteralPath $out -Encoding UTF8
  $status = 'OK'
} catch {
  Write-Log (($_ | Out-String) + $_.ScriptStackTrace)
} finally {
  if ($own) { Stop-Excel $own $book }
  $status | Set-Content -LiteralPath $done -Encoding ASCII
}
