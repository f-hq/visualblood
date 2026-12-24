<#
  excel-probe.ps1 — isolated Microsoft Excel VBA 7.1 reference runner for Visual Blood.

  Design rules:
  - Never modifies global Office Trust Center or registry settings.
  - Never touches WINWORD or unrelated EXCEL processes; tracks and cleans up only its own PID.
  - Imports only the staged, reviewed .bas file via VBComponents.Import (matching VBE File -> Import).
  - Returns structured JSON with exact environment metadata, source digests, and raw probe output.
#>
param(
  [string]$ModulePath = "",
  [string]$WorkbookPath = "",
  [Parameter(Mandatory = $true)][string]$Entry,
  [Parameter(Mandatory = $true)][string]$OutJson,
  [Parameter(Mandatory = $true)][string]$CaseId,
  [Parameter(Mandatory = $true)][string]$RepeatId,
  [Parameter(Mandatory = $true)][string]$CanonicalSha256,
  [Parameter(Mandatory = $true)][string]$SourceRevision,
  [string]$LineEndingConversion = "unchanged"
)

$ErrorActionPreference = 'Stop'

Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
public static class Win32WindowPid {
    [DllImport("user32.dll", SetLastError = true)]
    public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);
}
"@

function Get-FileSha256([string]$Path) {
  return (Get-FileHash -LiteralPath $Path -Algorithm SHA256).Hash.ToLowerInvariant()
}

function Get-Vbe7Version {
  $candidates = @(
    "C:\Program Files\Common Files\Microsoft Shared\VBA\VBA7.1\VBE7.DLL",
    "C:\Program Files\Microsoft Office\root\vfs\ProgramFilesCommonX64\Microsoft Shared\VBA\VBA7.1\VBE7.DLL",
    "C:\Program Files (x86)\Common Files\Microsoft Shared\VBA\VBA7.1\VBE7.DLL"
  )
  foreach ($c in $candidates) {
    if (Test-Path -LiteralPath $c) {
      return (Get-Item -LiteralPath $c).VersionInfo.FileVersion
    }
  }
  return "unknown"
}

function Get-ExcelFileVersion {
  $xlPath = (Get-ItemProperty "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\excel.exe" -ErrorAction SilentlyContinue)."(default)"
  if ($xlPath -and (Test-Path -LiteralPath $xlPath)) {
    return (Get-Item -LiteralPath $xlPath).VersionInfo.FileVersion
  }
  return "unknown"
}

if (-not $ModulePath -and -not $WorkbookPath) {
  throw "Either -ModulePath or -WorkbookPath must be supplied."
}

$absInput = if ($WorkbookPath) { (Resolve-Path -LiteralPath $WorkbookPath).Path } else { (Resolve-Path -LiteralPath $ModulePath).Path }
$importedSha256 = Get-FileSha256 $absInput
$captureMethod = if ($WorkbookPath) { "excel.com.application_run.preimported_workbook" } else { "excel.com.application_run.vbcomponents_import" }
$beforePids = @(Get-Process EXCEL -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)

$xl = $null
$wb = $null
$ownedPid = 0
$outcome = "infrastructure_failure"
$rawResult = $null
$errorMessage = $null
$excelVersion = "unknown"
$excelBuild = "unknown"
$excelOs = "unknown"
$excelUiLang = "unknown"
$processArch = "unknown"

try {
  $xl = New-Object -ComObject Excel.Application
  $xl.Visible = $false
  $xl.DisplayAlerts = $false
  $xl.EnableEvents = $false

  try {
    $pidOut = [uint32]0
    [void][Win32WindowPid]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$pidOut)
    if ($pidOut -gt 0) { $ownedPid = [int]$pidOut }
  } catch {}

  $excelVersion = [string]$xl.Version
  $excelBuild = [string]$xl.Build
  $excelOs = [string]$xl.OperatingSystem
  try { $excelUiLang = [string]$xl.LanguageSettings.LanguageID(2) } catch {}
  if ($excelOs -match "64-bit") {
    $processArch = "x64"
  } elseif ($excelOs -match "32-bit") {
    $processArch = "x86"
  } else {
    $processArch = if ([Environment]::Is64BitOperatingSystem) { "x64" } else { "x86" }
  }

  if ($WorkbookPath) {
    try {
      # Open read-only without altering Trust Center settings; macros run if the workbook is trusted.
      $wb = $xl.Workbooks.Open($absInput, 0, $true)
    } catch {
      $outcome = "workbook_open_failed"
      $errorMessage = $_.Exception.Message
    }
  } else {
    $wb = $xl.Workbooks.Add()
    $vp = $null
    try {
      $vp = $wb.VBProject
    } catch {
      $outcome = "access_vbom_disabled"
      $errorMessage = $_.Exception.Message
    }
    if ($outcome -eq "infrastructure_failure" -and $null -eq $vp) {
      $outcome = "access_vbom_disabled"
      $errorMessage = "Excel VBProject is unavailable because programmatic VBA project access (AccessVBOM) is disabled. Use a pre-imported trusted workbook (-WorkbookPath) or an attended Excel session."
    } elseif ($outcome -eq "infrastructure_failure") {
      try {
        [void]$vp.VBComponents.Import($absInput)
      } catch {
        $outcome = "import_failed"
        $errorMessage = $_.Exception.Message
      }
    }
  }

  if ($outcome -eq "infrastructure_failure") {
    try {
      $val = $xl.Run($Entry)
      $rawResult = [string]$val
      $outcome = "returned"
    } catch {
      $outcome = "runtime_or_compile_error"
      $errorMessage = $_.Exception.Message
    }
  }
} catch {
  $outcome = "infrastructure_failure"
  $errorMessage = $_.Exception.Message
} finally {
  if ($wb) {
    try { $wb.Close($false) } catch {}
    try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($wb) } catch {}
  }
  if ($xl) {
    try { $xl.Quit() } catch {}
    try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) } catch {}
  }
  [GC]::Collect()
  [GC]::WaitForPendingFinalizers()
  Start-Sleep -Milliseconds 250

  if ($ownedPid -gt 0) {
    $still = Get-Process -Id $ownedPid -ErrorAction SilentlyContinue
    if ($still -and $still.ProcessName -eq "EXCEL") {
      Stop-Process -Id $ownedPid -Force -ErrorAction SilentlyContinue
    }
  } else {
    $after = @(Get-Process EXCEL -ErrorAction SilentlyContinue | Where-Object { $beforePids -notcontains $_.Id })
    foreach ($p in $after) {
      Stop-Process -Id $p.Id -Force -ErrorAction SilentlyContinue
    }
  }
}

$rows = @()
if ($null -ne $rawResult) {
  $trimmed = $rawResult
  if ($trimmed.EndsWith("`r`n")) {
    $trimmed = $trimmed.Substring(0, $trimmed.Length - 2)
  }
  if ($trimmed.Length -gt 0) {
    $rows = @($trimmed -split "`r`n")
  }
}

$culture = Get-Culture
$payload = [ordered]@{
  schema = 1
  kind = "raw_capture"
  case = $CaseId
  entry = $Entry
  repeat_id = $RepeatId
  capture_method = $captureMethod
  captured_at_utc = (Get-Date).ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ssZ")
  source = [ordered]@{
    revision = $SourceRevision
    canonical_sha256 = $CanonicalSha256
    imported_sha256 = $importedSha256
    line_ending_conversion = $LineEndingConversion
  }
  environment = [ordered]@{
    host_product = "Microsoft Excel"
    office_file_version = Get-ExcelFileVersion
    excel_version = $excelVersion
    excel_build = $excelBuild
    excel_operating_system = $excelOs
    process_arch = $processArch
    vba_engine_version = Get-Vbe7Version
    os_version = [Environment]::OSVersion.Version.ToString()
    locale = $culture.Name
    ui_language_lcid = $excelUiLang
    calendar = $culture.Calendar.ToString()
    time_zone = [TimeZoneInfo]::Local.Id
  }
  outcome = $outcome
  error_message = $errorMessage
  result = [ordered]@{
    type = if ($null -ne $rawResult) { "String" } else { "None" }
    raw_value = $rawResult
    ends_with_crlf = if ($null -ne $rawResult) { $rawResult.EndsWith("`r`n") } else { $false }
    row_count = $rows.Count
    rows = $rows
  }
}

$outDir = Split-Path -Parent $OutJson
if ($outDir -and -not (Test-Path -LiteralPath $outDir)) {
  New-Item -ItemType Directory -Force -Path $outDir | Out-Null
}
$payload | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $OutJson -Encoding UTF8
Write-Output ("OUTCOME=" + $outcome + "|ROWS=" + $rows.Count + "|EXCEL=" + $payload.environment.office_file_version + "|VBE7=" + $payload.environment.vba_engine_version + "|LOCALE=" + $payload.environment.locale)
if ($outcome -ne "returned") {
  Write-Error ("Capture failed: " + $outcome + " - " + $errorMessage)
  exit 1
}
