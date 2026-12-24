<#
  excel_bench.ps1 - Microsoft Excel VBA 7.1 timing and launch probe for Visual Blood.

  Run with -Launch from any session: when started outside an interactive session it
  re-runs itself in the signed-in user's desktop session through a one-shot task.

  Safety rules (same as tools/reference/excel-probe.ps1):
  - Never changes Trust Center, VBAWarnings, AccessVBOM or any other registry setting.
  - Opens only the reviewed workbooks staged in -RunDir, inside the scoped Trusted Location.
  - Stops only the EXCEL process that this script created, matched by PID and start time.

  Warm samples are timed inside VBA with QueryPerformanceCounter. This script never
  times a COM round trip for them. Launch samples are timed here with Stopwatch.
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

function Stop-OwnedExcel([int]$OwnedPid, [long]$StartTicks) {
  $p = Get-Process -Id $OwnedPid -ErrorAction SilentlyContinue
  if ($p -and $p.ProcessName -eq 'EXCEL' -and $p.StartTime.ToUniversalTime().Ticks -eq $StartTicks) {
    Stop-Process -Id $OwnedPid -Force -ErrorAction SilentlyContinue
  }
}

function Stop-RecordedExcel {
  if (-not (Test-Path -LiteralPath $pidFile)) { return }
  foreach ($line in Get-Content -LiteralPath $pidFile) {
    $f = $line -split '\|'
    if ($f.Count -eq 2) { Stop-OwnedExcel ([int]$f[0]) ([long]$f[1]) }
  }
}

if ($Launch) {
  $timeoutSeconds = 150
  $self = $MyInvocation.MyCommand.Path
  $psArgs = "-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File `"$self`" -RunDir `"$RunDir`""
  $taskName = 'vbbench-' + [guid]::NewGuid().ToString('N').Substring(0, 12)
  $task = $null
  $child = $null
  try {
    if ([Diagnostics.Process]::GetCurrentProcess().SessionId -eq 0) {
      # Session 0 is not interactive; Excel cannot reliably open workbooks there.
      $task = Register-ScheduledTask -TaskName $taskName -Force `
        -Action (New-ScheduledTaskAction -Execute 'powershell.exe' -Argument $psArgs) `
        -Principal (New-ScheduledTaskPrincipal -UserId "$env:USERDOMAIN\$env:USERNAME" -LogonType Interactive -RunLevel Limited) `
        -Settings (New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -Priority 4)
      Start-ScheduledTask -TaskName $taskName
    } else {
      $child = Start-Process powershell.exe -ArgumentList $psArgs -WindowStyle Hidden -PassThru
    }
    $deadline = (Get-Date).AddSeconds($timeoutSeconds)
    while (-not (Test-Path -LiteralPath $done) -and (Get-Date) -lt $deadline) {
      Start-Sleep -Milliseconds 500
    }
    $finished = Test-Path -LiteralPath $done
    if (-not $finished) {
      if ($task) { Stop-ScheduledTask -TaskName $taskName -ErrorAction SilentlyContinue }
      if ($child -and -not $child.HasExited) { Stop-Process -Id $child.Id -Force -ErrorAction SilentlyContinue }
      Stop-RecordedExcel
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
using System.Runtime.InteropServices;
public static class VbBenchWin32 {
    [DllImport("user32.dll", SetLastError = true)]
    public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);
}
"@

# Start a new Excel, open one staged workbook, run one entry, quit, and wait for exit.
function Invoke-ExcelRun([string]$Workbook, [string]$Entry, [object[]]$EntryArgs) {
  $xl = $null; $books = $null; $wb = $null
  $ownedPid = 0; $startTicks = [long]0; $proc = $null
  $r = [ordered]@{}
  $clock = [Diagnostics.Stopwatch]::StartNew()
  try {
    $xl = New-Object -ComObject Excel.Application
    $r.create_ms = $clock.Elapsed.TotalMilliseconds

    $pidOut = [uint32]0
    [void][VbBenchWin32]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$pidOut)
    if ($pidOut -eq 0) { throw 'Could not identify the Excel process that was started.' }
    $proc = Get-Process -Id ([int]$pidOut)
    if ($proc.StartTime -lt $scriptStart) { throw 'COM returned an Excel that was already running.' }
    $ownedPid = [int]$pidOut
    $startTicks = $proc.StartTime.ToUniversalTime().Ticks
    "$ownedPid|$startTicks" | Add-Content -LiteralPath $pidFile -Encoding ASCII

    $xl.DisplayAlerts = $false
    $xl.EnableEvents = $false
    $books = $xl.Workbooks
    $wb = $books.Open((Join-Path $RunDir $Workbook), 0, $true)
    $r.opened_ms = $clock.Elapsed.TotalMilliseconds

    if ($EntryArgs.Count -eq 0) { $value = $xl.Run($Entry) }
    else { $value = $xl.Run($Entry, $EntryArgs[0], $EntryArgs[1], $EntryArgs[2], $EntryArgs[3]) }
    $r.returned_ms = $clock.Elapsed.TotalMilliseconds

    # Memory is read after the timed interval, while Excel is still alive.
    $proc.Refresh()
    $r.peak_working_set_bytes = $proc.PeakWorkingSet64
    $r.working_set_bytes = $proc.WorkingSet64
    $r.private_bytes = $proc.PrivateMemorySize64
    $r.value = [string]$value
    $r.excel_version = [string]$xl.Version
    $r.excel_build = [string]$xl.Build
    $r.excel_operating_system = [string]$xl.OperatingSystem
    # Click-to-Run Office reports a virtual VBE7.DLL path, so read the real file beside it.
    $vbe7 = Join-Path (Split-Path -Parent (Split-Path -Parent $proc.MainModule.FileName)) `
      'vfs\ProgramFilesCommonX64\Microsoft Shared\VBA\VBA7.1\VBE7.DLL'
    $r.vbe7_file_version = if (Test-Path -LiteralPath $vbe7) {
      (Get-Item -LiteralPath $vbe7).VersionInfo.FileVersion
    } else { 'unknown' }
    $r.excel_file_version = [string]$proc.MainModule.FileVersionInfo.FileVersion
  } finally {
    $quitFrom = $clock.Elapsed.TotalMilliseconds
    if ($wb) {
      try { $wb.Close($false) } catch {}
      [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($wb)
    }
    if ($books) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($books) }
    if ($xl) {
      try { $xl.Quit() } catch {}
      [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($xl)
    }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    if ($ownedPid -gt 0) {
      $r.exited_cleanly = $proc.WaitForExit(10000)
      $r.quit_ms = $clock.Elapsed.TotalMilliseconds - $quitFrom
      Stop-OwnedExcel $ownedPid $startTicks
    }
  }
  return $r
}

function Get-MachineLoad {
  return [ordered]@{
    cpu_load_percent = [int](Get-CimInstance Win32_Processor | Measure-Object LoadPercentage -Average).Average
    free_memory_bytes = [long](Get-CimInstance Win32_OperatingSystem).FreePhysicalMemory * 1024
    other_excel_processes = @(Get-Process EXCEL -ErrorAction SilentlyContinue).Count
    word_processes = @(Get-Process WINWORD -ErrorAction SilentlyContinue).Count
  }
}

$scriptStart = Get-Date
$status = 'FAIL'
try {
  $cfg = Get-Content -LiteralPath (Join-Path $RunDir 'run-config.json') -Raw -Encoding UTF8 | ConvertFrom-Json
  $cpu = Get-CimInstance Win32_Processor | Select-Object -First 1
  $os = Get-CimInstance Win32_OperatingSystem
  $battery = Get-CimInstance Win32_Battery -ErrorAction SilentlyContinue | Select-Object -First 1

  $loadBefore = Get-MachineLoad
  $warm = Invoke-ExcelRun 'fib_batch.xlsm' 'BenchTimer.RunBench' @(
    [int]$cfg.n, [int]$cfg.rounds, [int]$cfg.warmups, [int]$cfg.samples)
  "Warm run finished." | Add-Content -LiteralPath $log -Encoding UTF8

  $launches = @()
  for ($i = 1; $i -le [int]$cfg.launches; $i++) {
    Start-Sleep -Milliseconds 1000
    $launches += , (Invoke-ExcelRun 'hello.xlsm' 'HelloProbe.RunHello' @())
    "Launch $i finished." | Add-Content -LiteralPath $log -Encoding UTF8
  }

  [ordered]@{
    schema = 1
    kind = 'excel_bench_raw'
    captured_at_utc = $scriptStart.ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ')
    config = $cfg
    environment = [ordered]@{
      cpu = $cpu.Name.Trim()
      logical_processors = [int]$cpu.NumberOfLogicalProcessors
      total_memory_bytes = [long]$os.TotalVisibleMemorySize * 1024
      os_version = $os.Version
      power_scheme = ((powercfg /getactivescheme) -join ' ').Trim()
      # Win32_Battery.BatteryStatus 1 means discharging; null means no battery.
      battery_status = if ($battery) { [int]$battery.BatteryStatus } else { $null }
      locale = (Get-Culture).Name
      session_id = [Diagnostics.Process]::GetCurrentProcess().SessionId
    }
    load_before = $loadBefore
    load_after = Get-MachineLoad
    warm = $warm
    launches = $launches
  } | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $out -Encoding UTF8
  $status = 'OK'
} catch {
  ($_ | Out-String) + $_.ScriptStackTrace | Add-Content -LiteralPath $log -Encoding UTF8
} finally {
  $status | Set-Content -LiteralPath $done -Encoding ASCII
}
