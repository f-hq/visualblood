# Runs the tasks that tools/check_tasks.py put next to this file, with the vb.exe next to it.
# A program that takes too long or too much memory is killed. Only programs started here are.
$ErrorActionPreference = 'Stop'
Add-Type -TypeDefinition @"
using System;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading.Tasks;

public class TaskRun {
    public int ExitCode; public double Ms; public long PeakBytes;
    public string Stdout, Stderr, Killed = "";
}

public static class Guard {
    [StructLayout(LayoutKind.Sequential)]
    struct Counters {
        public uint Size, Faults;
        public UIntPtr PeakWorkingSet, WorkingSet, A, B, C, D, Pagefile, PeakPagefile;
    }
    [DllImport("kernel32.dll")]
    static extern bool K32GetProcessMemoryInfo(IntPtr process, out Counters counters, uint size);

    // Also works after the end of the process, as long as its handle is open.
    static long Peak(Process p) {
        Counters c;
        if (!K32GetProcessMemoryInfo(p.Handle, out c, (uint)Marshal.SizeOf(typeof(Counters)))) throw new InvalidOperationException("no memory counters");
        return (long)c.PeakWorkingSet;
    }

    public static TaskRun Run(string exe, string arguments, string folder, int timeoutMs, long maxBytes) {
        var info = new ProcessStartInfo(exe, arguments) {
            UseShellExecute = false, CreateNoWindow = true, WorkingDirectory = folder,
            RedirectStandardOutput = true, RedirectStandardError = true, RedirectStandardInput = true,
            StandardOutputEncoding = new UTF8Encoding(false), StandardErrorEncoding = new UTF8Encoding(false)
        };
        var run = new TaskRun();
        var clock = Stopwatch.StartNew();
        using (var p = Process.Start(info)) {
            p.StandardInput.Close();
            Task<string> output = p.StandardOutput.ReadToEndAsync(), error = p.StandardError.ReadToEndAsync();
            while (!p.WaitForExit(5)) {
                run.PeakBytes = Peak(p);
                if (clock.ElapsedMilliseconds > timeoutMs) run.Killed = "killed after " + timeoutMs + " ms";
                else if (run.PeakBytes > maxBytes) run.Killed = "killed at " + run.PeakBytes / 1048576 + " MiB";
                if (run.Killed != "") { try { p.Kill(); } catch (InvalidOperationException) { } break; }
            }
            p.WaitForExit();
            run.PeakBytes = Peak(p);
            run.Ms = clock.Elapsed.TotalMilliseconds;
            run.Stdout = output.Result; run.Stderr = error.Result; run.ExitCode = p.ExitCode;
        }
        return run;
    }
}
"@
$plan = Get-Content -LiteralPath (Join-Path $PSScriptRoot 'plan.json') -Raw -Encoding UTF8 | ConvertFrom-Json
$exe = Join-Path $PSScriptRoot 'vb.exe'
$results = [ordered]@{}
foreach ($task in $plan.tasks) {
  $runs = @()
  for ($i = 0; $i -lt $plan.rounds; $i++) {
    $r = [Guard]::Run($exe, $task.arguments, (Join-Path $PSScriptRoot $task.name), $task.timeout_ms, $task.max_bytes)
    $runs += , ([ordered]@{ exit = $r.ExitCode; ms = $r.Ms; peak_bytes = $r.PeakBytes; stdout = $r.Stdout; stderr = $r.Stderr; killed = $r.Killed })
  }
  $results[$task.name] = $runs
}
$results | ConvertTo-Json -Depth 6 -Compress | Set-Content -LiteralPath (Join-Path $PSScriptRoot 'results.json') -Encoding UTF8
