<#
  word-probe.ps1 - run the reviewed Word scenarios in Microsoft Word and report the documents.

  Run with -Launch from any session: when started outside an interactive session it re-runs itself
  in the signed-in user's desktop session through a one-shot task, which it always removes.

  Safety rules:
  - Changes no registry value and no Word option, and never saves the Normal template.
  - Opens only the staged .docm. Its macros run because Word trusts files that a program opens
    through automation. The Trust Center settings stay as they are.
  - Uses a Word process only when this script started it, it has no document, and nobody else has
    claimed it. It ends only that process, matched by PID and start time.
  - ClaimName in the configuration may name a mutex, with {pid} in it, that other automation
    programs on the machine use to say which Word process is theirs. This script then takes it.
#>
param(
  [Parameter(Mandatory = $true)][string]$RunDir,
  [switch]$Launch
)

$ErrorActionPreference = 'Stop'
$log = Join-Path $RunDir 'run.log'
$out = Join-Path $RunDir 'capture.json'
$done = Join-Path $RunDir 'done.flag'
$pidFile = Join-Path $RunDir 'owned-pid.txt'

function Write-Log([string]$Text) { $Text | Add-Content -LiteralPath $log -Encoding UTF8 }

function Stop-OwnedWord([int]$OwnedPid, [long]$StartTicks) {
  $p = Get-Process -Id $OwnedPid -ErrorAction SilentlyContinue
  if ($p -and $p.ProcessName -eq 'WINWORD' -and $p.StartTime.ToUniversalTime().Ticks -eq $StartTicks) {
    Stop-Process -Id $OwnedPid -Force -ErrorAction SilentlyContinue
  }
}

if ($Launch) {
  $timeoutSeconds = 75
  $self = $MyInvocation.MyCommand.Path
  $psArgs = "-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File `"$self`" -RunDir `"$RunDir`""
  $taskName = 'vbword-' + [guid]::NewGuid().ToString('N').Substring(0, 12)
  $task = $null
  $child = $null
  $finished = $false
  try {
    if ([Diagnostics.Process]::GetCurrentProcess().SessionId -eq 0) {
      $task = Register-ScheduledTask -TaskName $taskName -Force `
        -Action (New-ScheduledTaskAction -Execute 'powershell.exe' -Argument $psArgs) `
        -Principal (New-ScheduledTaskPrincipal -UserId "$env:USERDOMAIN\$env:USERNAME" -LogonType Interactive -RunLevel Limited) `
        -Settings (New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries)
      Start-ScheduledTask -TaskName $taskName
    } else {
      $child = Start-Process powershell.exe -ArgumentList $psArgs -WindowStyle Hidden -PassThru
    }
    $deadline = (Get-Date).AddSeconds($timeoutSeconds)
    while (-not (Test-Path -LiteralPath $done) -and (Get-Date) -lt $deadline) { Start-Sleep -Milliseconds 300 }
    $finished = Test-Path -LiteralPath $done
    if (-not $finished) {
      if ($task) { Stop-ScheduledTask -TaskName $taskName -ErrorAction SilentlyContinue }
      if ($child -and -not $child.HasExited) { Stop-Process -Id $child.Id -Force -ErrorAction SilentlyContinue }
      if (Test-Path -LiteralPath $pidFile) {
        $f = (Get-Content -LiteralPath $pidFile -Raw).Trim() -split '\|'
        Stop-OwnedWord ([int]$f[0]) ([long]$f[1])
      }
    }
  } finally {
    if ($task) { Unregister-ScheduledTask -TaskName $taskName -Confirm:$false -ErrorAction SilentlyContinue }
  }
  if (Test-Path -LiteralPath $log) { Get-Content -LiteralPath $log }
  if (-not $finished) { Write-Output "Word capture timed out after $timeoutSeconds s."; exit 124 }
  $status = (Get-Content -LiteralPath $done -Raw).Trim()
  Write-Output "STATUS=$status"
  if ($status -ne 'OK') { exit 1 }
  exit 0
}

Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
public static class VbWordWin32 {
    [DllImport("user32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    public static extern IntPtr FindWindow(string className, string windowName);
    [DllImport("user32.dll", SetLastError = true)]
    public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint processId);
}
"@

# Asks COM for Word and accepts only a new process that nobody else uses.
function Get-OwnWord([string]$ClaimName) {
  for ($try = 1; $try -le 5; $try++) {
    $from = Get-Date
    $word = New-Object -ComObject Word.Application
    $caption = 'vbword-' + [guid]::NewGuid().ToString('N')
    $old = $word.Caption
    $word.Caption = $caption
    $window = [IntPtr]::Zero
    for ($i = 0; $i -lt 40 -and $window -eq [IntPtr]::Zero; $i++) {
      $window = [VbWordWin32]::FindWindow('OpusApp', $caption)
      if ($window -eq [IntPtr]::Zero) { Start-Sleep -Milliseconds 100 }
    }
    $word.Caption = $old
    $id = [uint32]0
    if ($window -ne [IntPtr]::Zero) { [void][VbWordWin32]::GetWindowThreadProcessId($window, [ref]$id) }
    $process = if ($id -gt 0) { Get-Process -Id ([int]$id) } else { $null }
    $claim = $null
    $isMine = $process -and $process.StartTime -ge $from.AddSeconds(-1) -and $word.Documents.Count -eq 0
    if ($isMine -and $ClaimName) {
      $created = $false
      $claim = New-Object System.Threading.Mutex($true, $ClaimName.Replace('{pid}', "$id"), [ref]$created)
      if (-not $created) { $claim.Dispose(); $claim = $null; $isMine = $false }
    }
    if ($isMine) { return @{ word = $word; process = $process; claim = $claim } }
    # This one belongs to somebody else. Let go of it and leave it alone.
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($word)
    Write-Log "Word try ${try}: the process is not ours."
    Start-Sleep -Seconds 2
  }
  throw 'Could not get a Word process of our own.'
}

$status = 'FAIL'
$own = $null
$startTicks = [long]0
try {
  $config = Get-Content -LiteralPath (Join-Path $RunDir 'run-config.json') -Raw -Encoding UTF8 | ConvertFrom-Json
  $capturedAt = (Get-Date).ToUniversalTime()
  $own = Get-OwnWord $config.claim_name
  $word = $own.word
  $startTicks = $own.process.StartTime.ToUniversalTime().Ticks
  "$($own.process.Id)|$startTicks" | Set-Content -LiteralPath $pidFile -Encoding ASCII
  $word.DisplayAlerts = 0
  $word.Visible = $false

  $missing = [Type]::Missing
  $driver = $word.Documents.Open((Join-Path $RunDir 'scenarios.docm'), $false, $true, $false)
  $reports = [ordered]@{}
  foreach ($s in $config.scenarios) {
    $folder = Join-Path $RunDir $s.id
    New-Item -ItemType Directory -Path $folder | Out-Null
    $arguments = @($s.entry, $s.text_utf16_hex, $s.selection, $s.mode, $folder) -join "`t"
    try { $reports[$s.id] = [string]$word.Run('WordHarness.RunScenario', [ref]$arguments) }
    catch { throw "scenario $($s.id): $($_.Exception.Message)" }
    Write-Log "Finished $($s.id)."
  }

  $culture = Get-Culture
  $vbe7 = Join-Path (Split-Path -Parent (Split-Path -Parent $own.process.MainModule.FileName)) `
    'vfs\ProgramFilesCommonX64\Microsoft Shared\VBA\VBA7.1\VBE7.DLL'
  $payload = [ordered]@{
    schema = 1
    kind = 'word_raw_capture'
    repeat_id = $config.repeat_id
    captured_at_utc = $capturedAt.ToString('yyyy-MM-ddTHH:mm:ssZ')
    environment = [ordered]@{
      host_product = 'Microsoft Word'
      office_file_version = [string]$own.process.MainModule.FileVersionInfo.FileVersion
      word_version = [string]$word.Version
      word_build = [string]$word.Build
      process_arch = if ($own.process.MainModule.FileName -match '\(x86\)') { 'x86' } else { 'x64' }
      vba_engine_version = if (Test-Path -LiteralPath $vbe7) { (Get-Item -LiteralPath $vbe7).VersionInfo.FileVersion } else { 'unknown' }
      os_version = [Environment]::OSVersion.Version.ToString()
      locale = $culture.Name
      ui_language_lcid = [string]$word.Language
      calendar = $culture.Calendar.ToString()
      time_zone = [TimeZoneInfo]::Local.Id
    }
    reports = $reports
  }
  $payload | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $out -Encoding UTF8
  $status = 'OK'
} catch {
  Write-Log (($_ | Out-String) + $_.ScriptStackTrace)
} finally {
  if ($own) {
    try {
      $own.word.NormalTemplate.Saved = $true
      $own.word.Quit([ref]0)
    } catch { Write-Log "Quit: $($_.Exception.Message)" }
    try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($own.word) } catch {}
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    if (-not $own.process.WaitForExit(10000)) {
      Write-Log 'Word did not quit in 10 s, so its process was ended.'
      Stop-OwnedWord $own.process.Id $startTicks
    }
    if ($own.claim) { $own.claim.ReleaseMutex(); $own.claim.Dispose() }
  }
  $status | Set-Content -LiteralPath $done -Encoding ASCII
}
