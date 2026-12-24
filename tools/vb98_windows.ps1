<#
  vb98_windows.ps1 - looks at a running vb98.exe on Windows. tools/check_vb98_windows.py starts it.

  -Stage headless     lets the graphics card draw scenes without a window, and measures the pictures.
  -Stage interactive  opens the real window on the desktop of the signed-in user and works with it.
                      From a session without a desktop it starts itself there through a task that runs
                      once and is always removed.

  Rules for the interactive stage:
  - Only the vb98.exe that this script started is read, used or ended.
  - Buttons are pressed through UI Automation, which needs no mouse and no focus.
  - The real keyboard and mouse are used only when nobody has touched them for a minute and the
    window has the focus. A key that goes down always goes up, and the pointer goes back.
#>
param(
  [Parameter(Mandatory = $true)][string]$Dir,
  [Parameter(Mandatory = $true)][ValidateSet('headless', 'interactive', 'desktop')][string]$Stage,
  [int]$WaitForIdleSeconds = 120
)
$ErrorActionPreference = 'Stop'
$exe = Join-Path $Dir 'vb98.exe'
$result = Join-Path $Dir "$Stage.json"

function Save($Value) { $Value | ConvertTo-Json -Depth 6 -Compress | Set-Content -LiteralPath $result -Encoding UTF8 }

if ($Stage -eq 'headless') {
  Add-Type -AssemblyName System.Drawing
  Add-Type -ReferencedAssemblies System.Drawing -TypeDefinition @"
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.Runtime.InteropServices;

public static class Look {
    // Pixels of a region by kind. The region is in points, and a picture has two pixels for each.
    public static int[] Count(string path, int x, int y, int w, int h) {
        using (var image = new Bitmap(path)) {
            var area = new Rectangle(x * 2, y * 2, w * 2, h * 2);
            var data = image.LockBits(area, ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
            var row = new int[area.Width];
            var colours = new HashSet<int>();
            int white = 0, red = 0, face = 0;
            for (int i = 0; i < area.Height; i++) {
                Marshal.Copy(System.IntPtr.Add(data.Scan0, i * data.Stride), row, 0, row.Length);
                foreach (int p in row) {
                    int r = (p >> 16) & 255, g = (p >> 8) & 255, b = p & 255;
                    colours.Add(p);
                    if (r > 200 && g > 200 && b > 200) white++;
                    if (r > 120 && g < 60 && b < 80) red++;
                    if (r == 192 && g == 192 && b == 192) face++;
                }
            }
            image.UnlockBits(data);
            return new[] { area.Width * area.Height, white, red, face, colours.Count };
        }
    }
}
"@
  $regions = Get-Content -LiteralPath (Join-Path $Dir 'regions.json') -Raw -Encoding UTF8 | ConvertFrom-Json
  $scenes = [ordered]@{}
  foreach ($scene in $regions.PSObject.Properties) {
    $picture = Join-Path $Dir "$($scene.Name).png"
    $text = Join-Path $Dir "$($scene.Name).txt"
    $errors = Join-Path $Dir "$($scene.Name).err.txt"
    $run = Start-Process -FilePath $exe -ArgumentList '--scene', $scene.Name, '--headless-render', "$($scene.Name).png", '--frames', '90' `
      -WorkingDirectory $Dir -NoNewWindow -PassThru -RedirectStandardOutput $text -RedirectStandardError $errors
    $null = $run.Handle
    $ended = $run.WaitForExit(30000)
    if (-not $ended) { $run.Kill() }
    $counts = [ordered]@{}
    if (Test-Path -LiteralPath $picture) {
      foreach ($r in $scene.Value.PSObject.Properties) {
        $v = $r.Value
        $counts[$r.Name] = [Look]::Count($picture, $v[0], $v[1], $v[2], $v[3])
      }
    }
    $scenes[$scene.Name] = [ordered]@{
      ended = $ended; exit = $(if ($ended) { $run.ExitCode } else { -1 })
      text = [string](Get-Content -LiteralPath $text -Raw); errors = [string](Get-Content -LiteralPath $errors -Raw); regions = $counts
    }
  }
  Save $scenes
  exit 0
}

if ($Stage -eq 'interactive') {
  $done = Join-Path $Dir 'desktop.json'
  $task = 'vb98-check-' + [guid]::NewGuid().ToString('N').Substring(0, 12)
  $psArgs = "-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File `"$PSCommandPath`" -Dir `"$Dir`" -Stage desktop -WaitForIdleSeconds $WaitForIdleSeconds"
  try {
    $null = Register-ScheduledTask -TaskName $task -Force `
      -Action (New-ScheduledTaskAction -Execute 'powershell.exe' -Argument $psArgs) `
      -Principal (New-ScheduledTaskPrincipal -UserId "$env:USERDOMAIN\$env:USERNAME" -LogonType Interactive -RunLevel Limited) `
      -Settings (New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -Priority 4)
    Start-ScheduledTask -TaskName $task
    $deadline = (Get-Date).AddSeconds($WaitForIdleSeconds + 90)
    while (-not (Test-Path -LiteralPath "$done.ready") -and (Get-Date) -lt $deadline) { Start-Sleep -Milliseconds 500 }
    if (-not (Test-Path -LiteralPath "$done.ready")) {
      Stop-ScheduledTask -TaskName $task -ErrorAction SilentlyContinue
      # The task is gone, so its program has to be ended here: the one from this folder and no other.
      Get-Process vb98 -ErrorAction SilentlyContinue | Where-Object { $_.Path -eq $exe } | Stop-Process -Force
      Write-Output 'The desktop stage did not finish.'
      exit 1
    }
  } finally {
    Unregister-ScheduledTask -TaskName $task -Confirm:$false -ErrorAction SilentlyContinue
  }
  exit 0
}

# ---- In the session of the desktop ----

Add-Type -AssemblyName System.Drawing, UIAutomationClient, UIAutomationTypes
Add-Type -ReferencedAssemblies System.Drawing -TypeDefinition @"
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Imaging;
using System.Runtime.InteropServices;
using System.Threading;

public static class Win {
    [StructLayout(LayoutKind.Sequential)] public struct Pt { public int X, Y; }
    [StructLayout(LayoutKind.Sequential)] public struct Rect { public int L, T, R, B; }
    [StructLayout(LayoutKind.Sequential)] struct LastInput { public uint Size, Time; }
    [DllImport("user32.dll", SetLastError = true)] static extern IntPtr SendMessageTimeoutW(IntPtr w, uint m, IntPtr a, IntPtr b, uint flags, uint ms, out IntPtr result);
    [DllImport("user32.dll")] public static extern bool IsHungAppWindow(IntPtr w);
    [DllImport("user32.dll")] public static extern bool PostMessageW(IntPtr w, uint m, IntPtr a, IntPtr b);
    [DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr w);
    [DllImport("user32.dll")] public static extern bool SetProcessDPIAware();
    [DllImport("user32.dll")] static extern bool GetLastInputInfo(ref LastInput info);
    [DllImport("user32.dll")] static extern bool GetClientRect(IntPtr w, out Rect r);
    [DllImport("user32.dll")] static extern bool ClientToScreen(IntPtr w, ref Pt p);
    [DllImport("user32.dll")] static extern bool GetCursorPos(out Pt p);
    [DllImport("user32.dll")] static extern bool SetCursorPos(int x, int y);
    [DllImport("user32.dll")] static extern void keybd_event(byte key, byte scan, uint flags, UIntPtr extra);
    [DllImport("user32.dll")] static extern void mouse_event(uint flags, int x, int y, uint data, UIntPtr extra);

    public static double IdleSeconds() {
        var info = new LastInput { Size = 8 };
        return GetLastInputInfo(ref info) ? unchecked((uint)Environment.TickCount - info.Time) / 1000.0 : 0;
    }

    public static Rectangle Client(IntPtr w) {
        Rect r; var p = new Pt();
        GetClientRect(w, out r); ClientToScreen(w, ref p);
        return new Rectangle(p.X, p.Y, r.R, r.B);
    }

    // A window that does not answer an empty message within the limit hangs.
    public class Watchdog {
        public double WorstMs; public int Looks; public string Hang = "";
        readonly IntPtr window; readonly uint limit; volatile bool stop; Thread thread;
        public Watchdog(IntPtr window, int limitMs) { this.window = window; limit = (uint)limitMs; }
        public void Start() { thread = new Thread(Loop) { IsBackground = true }; thread.Start(); }
        public void Stop() { stop = true; thread.Join(); }
        void Loop() {
            while (!stop && Hang == "") {
                var clock = Stopwatch.StartNew(); IntPtr r;
                bool answered = SendMessageTimeoutW(window, 0, IntPtr.Zero, IntPtr.Zero, 0, limit, out r) != IntPtr.Zero;
                double ms = clock.Elapsed.TotalMilliseconds;
                if (stop) return;
                Looks++; WorstMs = Math.Max(WorstMs, ms);
                if (!answered || ms > limit) Hang = "no answer for " + ms.ToString("0") + " ms";
                else if (IsHungAppWindow(window)) Hang = "Windows calls it hung";
                Thread.Sleep(10);
            }
        }
    }

    // Every fourth pixel of a part of the screen.
    static int[] Picture(Rectangle area, Bitmap image) {
        using (var g = Graphics.FromImage(image)) g.CopyFromScreen(area.Location, Point.Empty, area.Size);
        var data = image.LockBits(new Rectangle(Point.Empty, area.Size), ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
        var row = new int[area.Width]; var all = new List<int>();
        for (int y = 0; y < area.Height; y += 4) {
            Marshal.Copy(IntPtr.Add(data.Scan0, y * data.Stride), row, 0, row.Length);
            for (int x = 0; x < row.Length; x += 4) all.Add(row[x]);
        }
        image.UnlockBits(data);
        return all.ToArray();
    }

    static double Changed(int[] a, int[] b) {
        int n = 0;
        for (int i = 0; i < a.Length; i++) if (a[i] != b[i]) n++;
        return (double)n / a.Length;
    }

    // Different pictures of a part of the screen in some time. Empty without the focus.
    public static double[] Watch(IntPtr window, int ms, Rectangle area) {
        if (GetForegroundWindow() != window) return new double[0];
        using (var image = new Bitmap(area.Width, area.Height, PixelFormat.Format32bppArgb)) {
            var last = Picture(area, image); int seen = 0;
            var clock = Stopwatch.StartNew();
            while (clock.ElapsedMilliseconds < ms) {
                var now = Picture(area, image);
                if (Changed(now, last) > 0) { seen++; last = now; }
                Thread.Sleep(2);
            }
            return new double[] { seen };
        }
    }

    // Holds a key that turns the player, and watches a part of the screen: pictures seen, the longest
    // time without a new one, the median share of it that a picture changed, and the largest share
    // that changed later than 250 ms after the key went up. Torches flicker then, but nothing turns.
    public static double[] Hold(IntPtr window, byte key, int ms, Rectangle area) {
        if (GetForegroundWindow() != window) return new double[0];
        using (var image = new Bitmap(area.Width, area.Height, PixelFormat.Format32bppArgb)) {
            var last = Picture(area, image); var shares = new List<double>();
            double gap = 0, changed = 0, after = 0;
            var clock = Stopwatch.StartNew();
            keybd_event(key, 0, 1, UIntPtr.Zero);
            try {
                while (clock.ElapsedMilliseconds < ms && GetForegroundWindow() == window) {
                    var now = Picture(area, image);
                    double t = clock.Elapsed.TotalMilliseconds, share = Changed(now, last);
                    if (share > 0) { shares.Add(share); last = now; gap = Math.Max(gap, t - changed); changed = t; }
                    Thread.Sleep(2);
                }
                gap = Math.Max(gap, clock.Elapsed.TotalMilliseconds - changed);
            } finally { keybd_event(key, 0, 3, UIntPtr.Zero); }
            Thread.Sleep(250);
            last = Picture(area, image);
            for (int i = 0; i < 20; i++) { Thread.Sleep(20); var now = Picture(area, image); after = Math.Max(after, Changed(now, last)); last = now; }
            shares.Sort();
            return new double[] { shares.Count, gap, shares.Count > 0 ? shares[shares.Count / 2] : 0, after };
        }
    }

    public static bool RightClick(IntPtr window, int x, int y) {
        if (GetForegroundWindow() != window) return false;
        Pt old; GetCursorPos(out old);
        SetCursorPos(x, y); Thread.Sleep(60);
        mouse_event(8, 0, 0, 0, UIntPtr.Zero); Thread.Sleep(30); mouse_event(16, 0, 0, 0, UIntPtr.Zero);
        Thread.Sleep(60); SetCursorPos(old.X, old.Y);
        return true;
    }
}
"@

$report = [ordered]@{ steps = @(); names = @(); failure = '' }
$run = $null
$dog = $null
function Step([string]$Text) { $script:report.steps += $Text }

# Presses a button by its name through UI Automation, and waits until `$Then` is there.
function Press([string]$Name, [string]$Then) {
  $button = $null
  foreach ($e in (Buttons)) { if ($e.Current.Name -eq $Name) { $button = $e } }
  if (-not $button) { throw "UI Automation has no '$Name'" }
  $button.GetCurrentPattern([System.Windows.Automation.InvokePattern]::Pattern).Invoke()
  if ($Then) { Await $Then }
  Step "pressed $Name"
}
function Buttons {
  $is = New-Object System.Windows.Automation.PropertyCondition ([System.Windows.Automation.AutomationElement]::ProcessIdProperty), $run.Id
  @($script:root.FindAll([System.Windows.Automation.TreeScope]::Descendants, $is))
}
function Await([string]$Name) {
  for ($i = 0; $i -lt 60; $i++) {
    if (@(Buttons | ForEach-Object { $_.Current.Name }) -contains $Name) { return }
    Start-Sleep -Milliseconds 50
  }
  throw "'$Name' did not appear"
}

try {
  $null = [Win]::SetProcessDPIAware()
  $deadline = (Get-Date).AddSeconds($WaitForIdleSeconds)
  while ([Win]::IdleSeconds() -lt 60 -and (Get-Date) -lt $deadline) { Start-Sleep -Seconds 1 }
  $isFree = [Win]::IdleSeconds() -ge 60
  $report.nobody_there = $isFree

  $clock = [Diagnostics.Stopwatch]::StartNew()
  $run = Start-Process -FilePath $exe -WorkingDirectory $Dir -PassThru -RedirectStandardError (Join-Path $Dir 'desktop.err.txt') -RedirectStandardOutput (Join-Path $Dir 'desktop.out.txt')
  $null = $run.Handle
  while ($run.MainWindowHandle -eq [IntPtr]::Zero) {
    if ($run.HasExited) { throw "vb98.exe ended at once with $($run.ExitCode)" }
    if ($clock.ElapsedMilliseconds -gt 10000) { throw 'no window after 10 s' }
    Start-Sleep -Milliseconds 20
    $run.Refresh()
  }
  $window = $run.MainWindowHandle
  $report.window_ms = $clock.ElapsedMilliseconds
  $dog = New-Object Win+Watchdog $window, 500
  $dog.Start()
  $script:root = [System.Windows.Automation.AutomationElement]::FromHandle($window)
  Await 'Run Live Race'
  # The dungeon is behind the Welcome window from the start.
  Await 'Bring Dungeon 3D to the front'
  $report.ready_ms = $clock.ElapsedMilliseconds
  $report.title = $root.Current.Name
  $report.names = @(Buttons | ForEach-Object { $_.Current.Name } | Where-Object { $_ })

  if ($isFree) {
    $null = [Win]::SetForegroundWindow($window)
    Start-Sleep -Milliseconds 300
    $client = [Win]::Client($window)
    $scale = $client.Width / 1280.0
    # The part of the dungeon that the Welcome window leaves free.
    $part = New-Object Drawing.Rectangle ([int]($client.X + 120 * $scale)), ([int]($client.Y + 100 * $scale)), ([int](360 * $scale)), ([int](320 * $scale))
    $live = [Win]::Watch($window, 2000, $part)
    if ($live.Count) { $report.live_pictures = $live[0] / 2 }
  }

  Press 'Run Live Race' ''
  Start-Sleep -Milliseconds 500
  Press 'Faithfully Cursed' 'CInt(True)'
  Press 'CInt(True)' ''
  Press 'Sandbox' 'Fill the memory'
  foreach ($attack in 'Call Windows (Declare)', 'Start a program (Shell)', 'Loop forever', 'Fill the memory') { Press $attack '' }
  Press 'X-Ray' 'Fibonacci(10)'
  Press 'Fibonacci(10)' ''
  Press 'Play' 'Launch Dungeon 3D'
  Press 'Launch Dungeon 3D' 'New game'
  Press 'Start' 'Shut Down...'
  # The open menu hides everything under it, so an item closes it again.
  Press 'Dungeon 3D' 'New game'
  Start-Sleep -Milliseconds 500

  $report.real_input = 'not tried, because somebody uses the machine'
  if ($isFree) {
    $null = [Win]::SetForegroundWindow($window)
    Start-Sleep -Milliseconds 200
    $client = [Win]::Client($window)
    $scale = $client.Width / 1280.0
    # The middle of the picture of the dungeon.
    $area = New-Object Drawing.Rectangle ([int]($client.X + 200 * $scale)), ([int]($client.Y + 220 * $scale)), ([int](300 * $scale)), ([int](220 * $scale))
    $held = [Win]::Hold($window, 0x27, 1500, $area)
    if ($held.Count) {
      $report.real_input = 'used'
      $report.held = [ordered]@{ pictures = $held[0]; longest_pause_ms = $held[1]; share_changed = $held[2]; share_after_release = $held[3] }
      if ([Win]::RightClick($window, [int]($client.X + 1200 * $scale), [int]($client.Y + 700 * $scale))) {
        Await 'Arrange Icons'
        Step 'the right button opened the menu'
        $null = [Win]::PostMessageW($window, 0x100, [IntPtr]27, [IntPtr]0)
      }
    } else { $report.real_input = 'not tried, because Windows gave the focus to another window' }
  }
  Start-Sleep -Milliseconds 300
  $dog.Stop()
  $null = [Win]::PostMessageW($window, 0x10, [IntPtr]::Zero, [IntPtr]::Zero)
  if (-not $run.WaitForExit(5000)) { throw 'it did not close within 5 s' }
  $report.exit = $run.ExitCode
} catch {
  $report.failure = "$_"
} finally {
  if ($dog) { try { $dog.Stop() } catch {}; $report.watch = [ordered]@{ looks = $dog.Looks; worst_ms = $dog.WorstMs; hang = $dog.Hang } }
  if ($run -and -not $run.HasExited) { $run.Kill(); $null = $run.WaitForExit(5000) }
  $errors = Join-Path $Dir 'desktop.err.txt'
  if (Test-Path -LiteralPath $errors) { $report.stalls = [string](Get-Content -LiteralPath $errors -Raw) }
  Save $report
  'done' | Set-Content -LiteralPath "$result.ready" -Encoding ASCII
}
