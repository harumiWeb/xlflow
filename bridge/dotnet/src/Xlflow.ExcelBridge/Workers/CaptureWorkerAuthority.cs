using System.Diagnostics;
using Xlflow.ExcelBridge.Services;

namespace Xlflow.ExcelBridge.Workers;

// Identity comes from live OS process handles and ancestry, not the request's
// nonce/ACK. This is a cooperating local bridge boundary, not isolation from
// same-privilege process injection, executable replacement or parent spoofing.
internal static class CaptureWorkerAuthority
{
    internal static void RequireAppHost(string? path)
    {
        if (!OperatingSystem.IsWindows() || !string.Equals(Path.GetFileName(path), "xlflow-excel-bridge.exe", StringComparison.OrdinalIgnoreCase))
        { throw new ReferenceCaptureException("type_db_capture_worker_failed", "Supervised capture requires the matching xlflow-excel-bridge.exe apphost; dotnet DLL hosting is unsupported for capture (registry import is unaffected)", true); }
    }

    internal static void Validate(CaptureProcessIdentity claimedOwner)
    {
        RequireAppHost(Environment.ProcessPath);
        ValidateProcesses(claimedOwner);
    }

    internal static void ValidateProcesses(CaptureProcessIdentity claimedOwner)
    {
        using var worker = Process.GetCurrentProcess();
        var parentId = ExcelBridgeSupport.TryGetParentProcessId(worker.Id);
        if (parentId <= 0) { throw new InvalidDataException("Capture supervisor ancestry is unavailable"); }
        using var supervisor = Process.GetProcessById(parentId);
        using var owner = Process.GetProcessById(claimedOwner.Pid);
        // Pin both live process objects before reading parent IDs, and check
        // them again afterwards so an exit/PID replacement cannot be accepted.
        _ = supervisor.SafeHandle;
        _ = owner.SafeHandle;
        var supervisorIdentity = Identity(supervisor);
        var ownerIdentity = Identity(owner);
        ValidateSnapshot(claimedOwner, ownerIdentity, supervisorIdentity, Identity(worker), parentId,
            ExcelBridgeSupport.TryGetParentProcessId(owner.Id));
        if (supervisor.HasExited || owner.HasExited || Identity(supervisor) != supervisorIdentity || Identity(owner) != ownerIdentity)
        { throw new InvalidDataException("Capture supervisor or owned process changed during authorization"); }
    }

    internal static void ValidateSnapshot(CaptureProcessIdentity claimedOwner, CaptureProcessIdentity owner,
        CaptureProcessIdentity supervisor, CaptureProcessIdentity worker, int workerParent, int ownerParent)
    {
        if (claimedOwner.Pid != owner.Pid || claimedOwner.StartTicks != owner.StartTicks ||
            !string.Equals(claimedOwner.Image, owner.Image, StringComparison.OrdinalIgnoreCase) ||
            supervisor.Pid <= 0 || owner.Pid <= 0 || worker.Pid <= 0 ||
            supervisor.Pid == owner.Pid || supervisor.Pid == worker.Pid || owner.Pid == worker.Pid ||
            workerParent != supervisor.Pid || ownerParent != supervisor.Pid ||
            supervisor.StartTicks <= 0 || supervisor.StartTicks >= owner.StartTicks || owner.StartTicks >= worker.StartTicks ||
            !string.Equals(supervisor.Image, worker.Image, StringComparison.OrdinalIgnoreCase))
        { throw new InvalidDataException("Capture requires the live matching bridge supervisor to be the actual parent of both worker and owned Excel"); }
    }

    internal static CaptureProcessIdentity Identity(Process process)
    {
        if (process.HasExited) { throw new InvalidDataException("Capture authority process exited"); }
        return new(process.Id, process.StartTime.ToUniversalTime().Ticks,
            process.MainModule?.FileName ?? throw new InvalidDataException("Capture authority image is unavailable"));
    }
}
