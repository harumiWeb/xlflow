using System.Diagnostics;
using System.Diagnostics.CodeAnalysis;
using System.Runtime.InteropServices;
using Microsoft.Win32.SafeHandles;

namespace Xlflow.ExcelBridge.Workers;

internal sealed record CaptureProcessIdentity(int Pid, long StartTicks, string Image);

// Only constructed from Process.Start's returned object. Never adopt a PID
// from a notification, a process-name scan or an elapsed-time heuristic.
[SuppressMessage("Design", "CA1031:Do not catch general exception types", Justification = "Startup identity failures may not be reported clean unless exact-handle cleanup succeeded.")]
internal sealed class CaptureOwnedProcess : IDisposable
{
    internal Process Process { get; }
    private readonly SafeProcessHandle _handle;
    internal CaptureProcessIdentity Identity { get; }

    private CaptureOwnedProcess(Process process)
    {
        Process = process;
        _handle = process.SafeHandle;
        Identity = new(process.Id, process.StartTime.ToUniversalTime().Ticks,
            Path.GetFullPath(process.StartInfo.FileName));
    }

    internal static CaptureOwnedProcess Start(ProcessStartInfo info)
    {
        info.UseShellExecute = false;
        info.CreateNoWindow = true;
        info.WindowStyle = ProcessWindowStyle.Hidden;
        var process = Process.Start(info) ?? throw new InvalidOperationException("Capture process could not start");
        try { return new CaptureOwnedProcess(process); }
        catch (Exception identityFailure)
        {
            var startedPid = process.Id;
            // This is still the exact Process.Start object/handle, not a PID
            // claimed by the child. Retire it even if identity inspection fails.
            try
            {
                using (process)
                {
                    if (!process.HasExited)
                    {
                        if (OperatingSystem.IsWindows())
                        {
                            _ = TerminateProcess(process.SafeHandle, 1);
                            if (WaitForSingleObject(process.SafeHandle, 5000) != 0) { throw new InvalidOperationException("Startup process did not exit"); }
                        }
                        else { process.Kill(false); if (!process.WaitForExit(5000)) { throw new InvalidOperationException("Startup process did not exit"); } }
                    }
                }
            }
            catch (Exception cleanupFailure)
            { throw new ReferenceCaptureException("type_db_capture_cleanup_failed", identityFailure.Message + "; startup cleanup unconfirmed for started PID " + startedPid + ": " + cleanupFailure.Message); }
            throw;
        }
    }

    internal bool Exited => OperatingSystem.IsWindows() ? WaitForSingleObject(_handle, 0) == 0 : Process.HasExited;

    internal bool Matches(CaptureProcessIdentity? identity) => identity is not null &&
        identity.Pid == Identity.Pid && identity.StartTicks == Identity.StartTicks &&
        string.Equals(identity.Image, Identity.Image, OperatingSystem.IsWindows() ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal);

    internal bool Wait(int milliseconds) => OperatingSystem.IsWindows()
        ? WaitForSingleObject(_handle, (uint)milliseconds) == 0 : Process.WaitForExit(milliseconds);

    internal bool StopAndConfirm()
    {
        if (Exited) { return true; }
        if (OperatingSystem.IsWindows())
        {
            // Use the original kernel handle so PID reuse cannot redirect Kill.
            // A process already terminating can reject TerminateProcess before
            // its handle becomes signaled. The bounded wait, not that race,
            // determines whether cleanup was actually completed.
            _ = TerminateProcess(_handle, 1);
        }
        else { Process.Kill(false); }
        return Wait(5000);
    }

    public void Dispose() => Process.Dispose();

    [DllImport("kernel32.dll", SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool TerminateProcess(SafeProcessHandle process, uint code);
    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern uint WaitForSingleObject(SafeProcessHandle process, uint milliseconds);
}
