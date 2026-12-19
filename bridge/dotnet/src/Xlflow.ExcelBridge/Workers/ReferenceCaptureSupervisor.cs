using System.Diagnostics;
using System.Diagnostics.CodeAnalysis;
using System.IO.Pipes;
using System.Text.Json;
using Xlflow.ExcelBridge.Services;

namespace Xlflow.ExcelBridge.Workers;

internal sealed record ReferenceCaptureResult(IReadOnlyList<TypeLibProjectReference> References, int OwnedPid, bool ForcedCleanup);

[SuppressMessage("Design", "CA1031:Do not catch general exception types", Justification = "Every failure is normalized only after exact owned processes are retired.")]
internal static class ReferenceCaptureSupervisor
{
    internal static readonly TimeSpan Timeout = TimeSpan.FromSeconds(60);

    internal static System.Runtime.InteropServices.SafeHandle InputHandle(Stream stream) => stream switch
    {
        FileStream file => file.SafeFileHandle,
        PipeStream pipe => pipe.SafePipeHandle,
        _ => throw new InvalidOperationException("Unsupported capture stdin pipe transport"),
    };

    [SuppressMessage("Reliability", "CA2000:Dispose objects before losing scope", Justification = "DisposeInput in finally owns disposal and preserves the primary capture error when deleting the inspected copy fails.")]
    internal static ReferenceCaptureResult Capture(string path, CancellationToken cancellationToken, out string hash)
    {
        var input = ReferenceWorkbookInput.Prepare(ExcelBridgeSupport.NormalizePath(path));
        hash = input.SHA256;
        return CapturePrepared(input, token =>
        {
            CaptureWorkerAuthority.RequireAppHost(Environment.ProcessPath);
            return Run(input.Path, Timeout, () => CaptureOwnedProcess.Start(ReferenceCaptureLaunch.Excel()), CreateWorker, cancellationToken: token);
        }, cancellationToken: cancellationToken);
    }

    internal static ReferenceCaptureResult CapturePrepared(ReferenceWorkbookInput input,
        Func<CancellationToken, ReferenceCaptureResult> capture, Action? beforeDispose = null, CancellationToken cancellationToken = default)
    {
        ReferenceCaptureException? captureFailure = null;
        using var cancelled = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
        ConsoleCancelEventHandler handler = (_, args) => { args.Cancel = true; cancelled.Cancel(); };
        Console.CancelKeyPress += handler;
        try
        {
            ReferenceCaptureResult result;
            try
            {
                result = capture(cancelled.Token);
            }
            catch (ReferenceCaptureException failure)
            {
                captureFailure = failure;
                if (!failure.CleanupConfirmed)
                {
                    input.RetainForRecovery();
                    throw new ReferenceCaptureException(failure.Code, failure.Message + "; inspected copy retained for recovery: " + input.Path, false, failure.Owner, failure.WorkerPid);
                }
                throw;
            }
            finally
            {
                try { beforeDispose?.Invoke(); }
                finally { DisposeInput(input, captureFailure); }
            }
            if (cancelled.IsCancellationRequested)
            { throw new ReferenceCaptureException("type_db_capture_canceled", "Reference capture was canceled during inspected-copy cleanup; owned cleanup confirmed; no metadata published", true); }
            return result;
        }
        finally { Console.CancelKeyPress -= handler; }
    }

    internal static void DisposeInput(ReferenceWorkbookInput input, ReferenceCaptureException? failure)
    {
        try { input.Dispose(); }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            throw new ReferenceCaptureException(failure?.Code ?? "type_db_capture_cleanup_failed",
                (failure?.Message ?? "Capture copy cleanup failed") + "; inspected copy remains at " + input.Path + ": " + ex.Message,
                failure?.CleanupConfirmed ?? true, failure?.Owner, failure?.WorkerPid);
        }
    }

    // Starts and owns Excel itself, before the capture worker exists. A child
    // notification is checked against that handle's identity, never adopted.
    internal static ReferenceCaptureResult Run(string path, TimeSpan timeout,
        Func<CaptureOwnedProcess> startOwner, Func<ReferenceCaptureRequest, ProcessStartInfo> workerInfo,
        Action<CaptureProcessIdentity>? ownerStarted = null, Action? ownerWaitCompleted = null,
        Action<Process>? workerStarted = null, Func<TimeSpan>? elapsed = null, Action? cleanupCompleted = null,
        CancellationToken cancellationToken = default)
    {
        var watch = Stopwatch.StartNew();
        CaptureOwnedProcess? owner = null;
        CaptureOwnedProcess? worker = null;
        Exception? failure = null;
        ReferenceCaptureResult? result = null;
        var ownerClean = true;
        var workerClean = true;
        var forced = false;
        using var ioCancellation = new CancellationTokenSource();
        StreamReader? stdout = null;
        StreamWriter? stdin = null;
        StreamReader? stderr = null;
        StreamReader? ownerOutput = null;
        StreamReader? ownerError = null;
        System.Runtime.InteropServices.SafeHandle? inputHandle = null;
        var ioTasks = new List<Task>();
        try
        {
            Check();
            owner = startOwner();
            if (owner.Process.StartInfo.RedirectStandardInput) { owner.Process.StandardInput.Dispose(); }
            if (owner.Process.StartInfo.RedirectStandardOutput) { ownerOutput = owner.Process.StandardOutput; ioTasks.Add(Drain(ownerOutput, ioCancellation.Token)); }
            if (owner.Process.StartInfo.RedirectStandardError) { ownerError = owner.Process.StandardError; ioTasks.Add(Drain(ownerError, ioCancellation.Token)); }
            ownerStarted?.Invoke(owner.Identity);
            Check();
            var request = new ReferenceCaptureRequest(Guid.NewGuid().ToString("N"), path, owner.Identity);
            worker = CaptureOwnedProcess.Start(workerInfo(request));
            workerStarted?.Invoke(worker.Process);
            stdin = worker.Process.StandardInput;
            stdout = worker.Process.StandardOutput;
            if (worker.Process.StartInfo.RedirectStandardError) { stderr = worker.Process.StandardError; ioTasks.Add(Drain(stderr, ioCancellation.Token)); }
            // Obtain the handle while the stream is empty. Asking FileStream
            // for it later can itself flush buffered bytes into a stalled pipe.
            inputHandle = InputHandle(stdin.BaseStream);
            stdin.AutoFlush = true;
            Write(ReferenceCaptureProtocol.Encode(request));
            var claim = Read();
            if (claim.Kind != "owner" || claim.Nonce != request.Nonce || !owner.Matches(claim.Owner) || owner.Exited)
            { throw new ReferenceCaptureException("type_db_capture_protocol_invalid", "Capture ownership handshake did not match the parent-created process"); }
            Write(request.Nonce);
            var response = Read();
            if (response.Nonce != request.Nonce) { throw new ReferenceCaptureException("type_db_capture_protocol_invalid", "Capture result nonce did not match"); }
            if (response.Kind == "error")
            { throw new ReferenceCaptureException("type_db_capture_worker_failed", response.Error ?? "Capture worker failed"); }
            if (response.Kind != "result" || response.References is null || response.References.Any(entry =>
                entry is null || entry.Reference is null || entry.SourcePath is null || entry.Reference.Name is null || entry.Reference.LibID is null))
            { throw new ReferenceCaptureException("type_db_capture_protocol_invalid", "Capture result contains incomplete reference fields"); }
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
            ownerWaitCompleted?.Invoke();
            Check();
            var references = response.References.Select(entry => entry.Reference with { Path = entry.SourcePath }).ToArray();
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
                var pending = ReferenceCaptureProtocol.ReadLine(stdout, ioCancellation.Token);
                ioTasks.Add(pending);
                while (!pending.IsCompleted) { Check(); Thread.Sleep(20); }
                try { return pending.GetAwaiter().GetResult(); }
                catch (InvalidDataException ex)
                { throw new ReferenceCaptureException("type_db_capture_protocol_invalid", ex.Message); }
            }
            void Write(string line)
            {
                var pending = stdin.WriteLineAsync(line.AsMemory(), ioCancellation.Token);
                ioTasks.Add(pending);
                while (!pending.IsCompleted) { Check(); Thread.Sleep(20); }
                pending.GetAwaiter().GetResult();
            }
        }
        catch (Exception ex) { failure = ex; }
        finally
        {
            ioCancellation.Cancel();
            // Terminate child first so it cannot reconnect or make more COM
            // calls while Excel is retired. Never terminate descendants/scans.
            try { workerClean = worker is null || worker.StopAndConfirm(); } catch { workerClean = false; }
            try { if (ownerClean) { ownerClean = owner is null || owner.StopAndConfirm(); } } catch { ownerClean = false; }
            // Abort the pipe handle before disposing the writer: disposing a
            // buffered writer alone can flush indefinitely on a blocked child.
            try { inputHandle?.Dispose(); } catch { workerClean = false; }
            try { stdin?.BaseStream.Dispose(); } catch (Exception ex) when (ex is IOException or ObjectDisposedException) { }
            try { stdin?.Dispose(); } catch (Exception ex) when (ex is IOException or ObjectDisposedException or InvalidOperationException) { }
            try { stdout?.Dispose(); } catch { workerClean = false; }
            try { stderr?.Dispose(); } catch { workerClean = false; }
            try { ownerOutput?.Dispose(); ownerError?.Dispose(); } catch { ownerClean = false; }
            foreach (var task in ioTasks)
            { _ = task.ContinueWith(completed => _ = completed.Exception, CancellationToken.None, TaskContinuationOptions.OnlyOnFaulted | TaskContinuationOptions.ExecuteSynchronously, TaskScheduler.Default); }
            worker?.Dispose(); owner?.Dispose();
        }
        cleanupCompleted?.Invoke();
        if (!ownerClean || !workerClean || failure is ReferenceCaptureException { Code: "type_db_capture_cleanup_failed", CleanupConfirmed: false })
        { throw new ReferenceCaptureException("type_db_capture_cleanup_failed", (failure?.Message ?? "Capture failed to confirm owned process exit") + "; no metadata was published", owner: owner?.Identity ?? (failure as ReferenceCaptureException)?.Owner, workerPid: worker?.Identity.Pid ?? (failure as ReferenceCaptureException)?.WorkerPid); }
        if (failure is null)
        {
            try { Check(); }
            catch (ReferenceCaptureException ex) { failure = ex; }
        }
        if (failure is not null)
        {
            var code = failure is ReferenceCaptureException known ? known.Code : "type_db_capture_worker_failed";
            throw new ReferenceCaptureException(code, failure.Message + "; owned cleanup confirmed; no metadata published", true, owner?.Identity, worker?.Identity.Pid);
        }
        return result ?? throw new ReferenceCaptureException("type_db_capture_worker_failed", "Capture produced no result", true);

        void Check()
        {
            if (cancellationToken.IsCancellationRequested) { throw new ReferenceCaptureException("type_db_capture_canceled", "Reference capture was canceled"); }
            if ((elapsed?.Invoke() ?? watch.Elapsed) >= timeout) { throw new ReferenceCaptureException("type_db_capture_timeout", "Reference capture exceeded its time limit"); }
        }
    }

    internal static ProcessStartInfo CreateWorker(ReferenceCaptureRequest request)
    {
        _ = request;
        var path = Environment.ProcessPath ?? throw new InvalidOperationException("Cannot resolve capture worker executable");
        var info = new ProcessStartInfo(path) { RedirectStandardInput = true, RedirectStandardOutput = true, RedirectStandardError = true };
        info.ArgumentList.Add(BridgeStartup.InternalRunFlag);
        info.ArgumentList.Add("--reference-capture-worker");
        return info;
    }

    private static async Task Drain(StreamReader reader, CancellationToken cancellationToken)
    {
        var buffer = new char[1024];
        while (await reader.ReadAsync(buffer.AsMemory(), cancellationToken).ConfigureAwait(false) != 0) { }
    }
}
