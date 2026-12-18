using System.Diagnostics;
using System.Diagnostics.CodeAnalysis;
using System.Reflection;
using System.Text.Json;
using Xlflow.ExcelBridge.Services;

namespace Xlflow.ExcelBridge.Workers;

internal sealed record ReferenceCaptureResult(IReadOnlyList<TypeLibProjectReference> References, int OwnedPid, bool ForcedCleanup);

[SuppressMessage("Design", "CA1031:Do not catch general exception types", Justification = "Every failure is normalized only after exact owned processes are retired.")]
internal static class ReferenceCaptureSupervisor
{
    internal static readonly TimeSpan Timeout = TimeSpan.FromSeconds(60);

    internal static ReferenceCaptureResult Capture(string path, CancellationToken cancellationToken, out string hash)
    {
        using var input = ReferenceWorkbookInput.Prepare(ExcelBridgeSupport.NormalizePath(path));
        hash = input.SHA256;
        using var cancelled = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
        ConsoleCancelEventHandler handler = (_, args) => { args.Cancel = true; cancelled.Cancel(); };
        Console.CancelKeyPress += handler;
        try
        {
            return Run(input.Path, Timeout, () => CaptureOwnedProcess.Start(ReferenceCaptureLaunch.Excel()), CreateWorker, cancellationToken: cancelled.Token);
        }
        catch (ReferenceCaptureException failure) when (!failure.CleanupConfirmed)
        {
            input.RetainForRecovery();
            throw new ReferenceCaptureException(failure.Code, failure.Message + "; inspected copy retained for recovery: " + input.Path, false, failure.Owner, failure.WorkerPid);
        }
        finally { Console.CancelKeyPress -= handler; }
    }

    // Starts and owns Excel itself, before the capture worker exists. A child
    // notification is checked against that handle's identity, never adopted.
    internal static ReferenceCaptureResult Run(string path, TimeSpan timeout,
        Func<CaptureOwnedProcess> startOwner, Func<ReferenceCaptureRequest, ProcessStartInfo> workerInfo,
        Action<CaptureProcessIdentity>? ownerStarted = null, CancellationToken cancellationToken = default)
    {
        var watch = Stopwatch.StartNew();
        CaptureOwnedProcess? owner = null;
        CaptureOwnedProcess? worker = null;
        Exception? failure = null;
        ReferenceCaptureResult? result = null;
        var ownerClean = true;
        var workerClean = true;
        var forced = false;
        try
        {
            Check();
            owner = startOwner();
            ownerStarted?.Invoke(owner.Identity);
            Check();
            var request = new ReferenceCaptureRequest(Guid.NewGuid().ToString("N"), path, owner.Identity);
            worker = CaptureOwnedProcess.Start(workerInfo(request));
            worker.Process.StandardInput.AutoFlush = true;
            Write(ReferenceCaptureProtocol.Encode(request));
            var claim = Read();
            if (claim.Kind != "owner" || claim.Nonce != request.Nonce || !owner.Matches(claim.Owner) || owner.Exited)
            { throw new ReferenceCaptureException("type_db_capture_protocol_invalid", "Capture ownership handshake did not match the parent-created process"); }
            Write(request.Nonce);
            var response = Read();
            if (response.Nonce != request.Nonce) { throw new ReferenceCaptureException("type_db_capture_protocol_invalid", "Capture result nonce did not match"); }
            if (response.Kind != "result" || response.References is null)
            { throw new ReferenceCaptureException("type_db_capture_worker_failed", response.Error ?? "Capture worker did not return a complete result"); }
            // No additional output, successful child exit and actual Excel exit
            // are required. Result availability alone cannot permit publication.
            var extra = ReadText();
            if (extra is not null) { throw new ReferenceCaptureException("type_db_capture_protocol_invalid", "Unexpected capture output after result"); }
            while (!worker.Exited) { Check(); Thread.Sleep(20); }
            if (worker.Process.ExitCode != 0) { throw new ReferenceCaptureException("type_db_capture_worker_failed", "Capture worker exited unsuccessfully"); }
            Check();
            if (!owner.Wait(1500)) { forced = true; ownerClean = owner.StopAndConfirm(); }
            else { ownerClean = true; }
            if (!ownerClean) { throw new ReferenceCaptureException("type_db_capture_cleanup_failed", "Owned Excel exit could not be confirmed"); }
            var references = response.References.Select(entry => entry.Reference with { Path = entry.SourcePath }).ToArray();
            if (references.Any(reference => reference.Name is null || reference.LibID is null || reference.Path is null))
            { throw new InvalidDataException("Capture result contains incomplete reference fields"); }
            result = new(references, owner.Identity.Pid, forced);

            ReferenceCaptureMessage Read()
            {
                var line = ReadText() ?? throw new ReferenceCaptureException("type_db_capture_worker_failed", "Capture worker closed its channel without a result");
                try { return ReferenceCaptureProtocol.Decode<ReferenceCaptureMessage>(line); }
                catch (Exception ex) when (ex is JsonException or InvalidDataException)
                { throw new ReferenceCaptureException("type_db_capture_protocol_invalid", ex.Message); }
            }
            string? ReadText()
            {
                var pending = ReferenceCaptureProtocol.ReadLine(worker.Process.StandardOutput);
                while (!pending.IsCompleted) { Check(); Thread.Sleep(20); }
                try { return pending.GetAwaiter().GetResult(); }
                catch (InvalidDataException ex)
                { throw new ReferenceCaptureException("type_db_capture_protocol_invalid", ex.Message); }
            }
            void Write(string line)
            {
                var pending = worker.Process.StandardInput.WriteLineAsync(line);
                while (!pending.IsCompleted) { Check(); Thread.Sleep(20); }
                pending.GetAwaiter().GetResult();
            }
        }
        catch (Exception ex) { failure = ex; }
        finally
        {
            // Terminate child first so it cannot reconnect or make more COM
            // calls while Excel is retired. Never terminate descendants/scans.
            try { workerClean = worker is null || worker.StopAndConfirm(); } catch { workerClean = false; }
            try { if (ownerClean) { ownerClean = owner is null || owner.StopAndConfirm(); } } catch { ownerClean = false; }
            worker?.Dispose(); owner?.Dispose();
        }
        if (!ownerClean || !workerClean || failure is ReferenceCaptureException { Code: "type_db_capture_cleanup_failed", CleanupConfirmed: false })
        { throw new ReferenceCaptureException("type_db_capture_cleanup_failed", "Capture failed to confirm owned process exit; no metadata was published", owner: owner?.Identity, workerPid: worker?.Identity.Pid); }
        if (failure is not null)
        {
            var code = failure is ReferenceCaptureException known ? known.Code : "type_db_capture_worker_failed";
            throw new ReferenceCaptureException(code, failure.Message + "; owned cleanup confirmed; no metadata published", true, owner?.Identity, worker?.Identity.Pid);
        }
        return result ?? throw new ReferenceCaptureException("type_db_capture_worker_failed", "Capture produced no result", true);

        void Check()
        {
            if (cancellationToken.IsCancellationRequested) { throw new ReferenceCaptureException("type_db_capture_canceled", "Reference capture was canceled"); }
            if (watch.Elapsed >= timeout) { throw new ReferenceCaptureException("type_db_capture_timeout", "Reference capture exceeded its time limit"); }
        }
    }

    internal static ProcessStartInfo CreateWorker(ReferenceCaptureRequest request)
    {
        _ = request;
        var path = Environment.ProcessPath ?? throw new InvalidOperationException("Cannot resolve capture worker executable");
        var info = new ProcessStartInfo(path) { RedirectStandardInput = true, RedirectStandardOutput = true };
        if (string.Equals(Path.GetFileNameWithoutExtension(path), "dotnet", StringComparison.OrdinalIgnoreCase))
        { info.ArgumentList.Add(Assembly.GetExecutingAssembly().Location); }
        info.ArgumentList.Add(BridgeStartup.InternalRunFlag);
        info.ArgumentList.Add("--reference-capture-worker");
        return info;
    }
}
