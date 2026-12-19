using System.Diagnostics;
using System.IO.Pipes;
using Xlflow.ExcelBridge.Contract;
using Xlflow.ExcelBridge.Services;
using Xlflow.ExcelBridge.Workers;
using Xunit.Abstractions;

namespace Xlflow.ExcelBridge.Tests;

public sealed class ReferenceCaptureSupervisorTests
{
    private static readonly TimeSpan ControlWatchdog = TimeSpan.FromSeconds(60);
    private readonly ITestOutputHelper _output;
    public ReferenceCaptureSupervisorTests(ITestOutputHelper output) { _output = output; }
    [Fact]
    public void AnonymousPipeTransportSupportsExplicitAbortBeforeWriterDisposal()
    {
        using var pipe = new AnonymousPipeServerStream(PipeDirection.Out);
        var handle = ReferenceCaptureSupervisor.InputHandle(pipe);
        Assert.Same(pipe.SafePipeHandle, handle);
        handle.Dispose();
        Assert.True(handle.IsClosed);
    }

    [Fact]
    public void FileTransportSupportsExplicitAbortAndOtherStreamsAreRejected()
    {
        var path = Path.Combine(Path.GetTempPath(), "xlflow-pipe-control-" + Guid.NewGuid().ToString("N"));
        try
        {
            using var file = File.Create(path);
            Assert.Same(file.SafeFileHandle, ReferenceCaptureSupervisor.InputHandle(file));
            using var memory = new MemoryStream();
            Assert.Throws<InvalidOperationException>(() => ReferenceCaptureSupervisor.InputHandle(memory));
        }
        finally { File.Delete(path); }
    }
    [Theory]
    [InlineData("pre-owner-hang", "type_db_capture_timeout")]
    [InlineData("ack-hang", "type_db_capture_timeout")]
    [InlineData("nativeom-hang", "type_db_capture_timeout")]
    [InlineData("com-hang", "type_db_capture_timeout")]
    [InlineData("result-hang", "type_db_capture_timeout")]
    [InlineData("pre-owner-crash", "type_db_capture_worker_failed")]
    [InlineData("child-crash", "type_db_capture_worker_failed")]
    [InlineData("malformed", "type_db_capture_protocol_invalid")]
    [InlineData("null", "type_db_capture_protocol_invalid")]
    [InlineData("truncated", "type_db_capture_protocol_invalid")]
    [InlineData("oversized", "type_db_capture_protocol_invalid")]
    [InlineData("null-result", "type_db_capture_protocol_invalid")]
    [InlineData("truncated-result", "type_db_capture_protocol_invalid")]
    [InlineData("wrong-pid", "type_db_capture_protocol_invalid")]
    [InlineData("reused-pid", "type_db_capture_protocol_invalid")]
    [InlineData("wrong-image", "type_db_capture_protocol_invalid")]
    [InlineData("wrong-nonce", "type_db_capture_protocol_invalid")]
    [InlineData("wrong-result", "type_db_capture_protocol_invalid")]
    [InlineData("missing-list", "type_db_capture_protocol_invalid")]
    [InlineData("null-entry", "type_db_capture_protocol_invalid")]
    [InlineData("missing-source", "type_db_capture_protocol_invalid")]
    [InlineData("worker-error", "type_db_capture_worker_failed")]
    public void FailureRetiresOnlyParentCreatedProcessesAndPreservesPublication(string mode, string code)
    {
        using var other = CaptureOwnedProcess.Start(Fixture("owned"));
        var dir = Path.Combine(Path.GetTempPath(), "xlflow-capture-control-" + Guid.NewGuid().ToString("N"));
        var ownerPid = 0;
        WithFixtureDirectory(other, dir, () =>
        {
            using var watchdog = new CancellationTokenSource(TimeSpan.FromSeconds(30));
            var phase = Path.Combine(dir, "phase-control");
            var hangs = mode.EndsWith("-hang", StringComparison.Ordinal);
            foreach (var name in new[] { "manifest.json", "old.generated.json", "reference-inventory.json" }) { File.WriteAllText(Path.Combine(dir, name), "accepted-old-generation"); }
            var service = new TypeLibImporterService((_, token) =>
            {
                var result = ReferenceCaptureSupervisor.Run("fixture", ControlWatchdog,
                    () => CaptureOwnedProcess.Start(Fixture("owned")),
                    _ => Fixture(mode, other.Identity.Pid.ToString(System.Globalization.CultureInfo.InvariantCulture), hangs ? phase : ""),
                    identity => ownerPid = identity.Pid, elapsed: hangs ? () => File.Exists(phase) && File.ReadAllText(phase) == mode ? TimeSpan.FromSeconds(60) : TimeSpan.Zero : null, cancellationToken: token);
                return (result, "fixture-hash");
            });
            var watch = Stopwatch.StartNew();
            var response = service.Execute(new BridgeRequest { Command = "type-db-import" }, new TypeDbImportArguments(dir, "test", 5, "ignored", "fixture.xlsx"), watchdog.Token);
            Assert.Equal(code, response.Error?.Code);
            Assert.True(watch.Elapsed < TimeSpan.FromSeconds(45));
            if (hangs) { Assert.Equal(mode, File.ReadAllText(phase)); File.Delete(phase); }
            Assert.Equal(true, response.Error?.Details?["cleanup_confirmed"]);
            Assert.False(other.Exited);
            AssertExited(ownerPid);
            foreach (var path in Directory.GetFiles(dir)) { Assert.Equal("accepted-old-generation", File.ReadAllText(path)); }
            Assert.Equal(3, Directory.GetFiles(dir).Length);
            Assert.True(ProbeLeaseFromAnotherThread(dir));
            _output.WriteLine($"mode={mode}; owner={ownerPid}; other={other.Identity.Pid}; otherAlive={!other.Exited}; cleanup=true; oldGenerationPreserved=true; leaseReacquired=true; elapsedMs={watch.ElapsedMilliseconds}");
        });
    }

    private static void WithFixtureDirectory(CaptureOwnedProcess other, string directory, Action action)
    {
        var existed = Directory.Exists(directory);
        var created = false;
        try { Directory.CreateDirectory(directory); created = !existed; action(); }
        finally { Assert.True(other.StopAndConfirm()); if (created) { Directory.Delete(directory, true); } }
    }

    [Fact]
    public void ProtocolErrorIsNotSatisfiedByTheOldStartupBudget()
    {
        var failure = Assert.Throws<ReferenceCaptureException>(() => ReferenceCaptureSupervisor.Run("fixture", ControlWatchdog,
            () => CaptureOwnedProcess.Start(Fixture("owned")), _ => Fixture("wrong-nonce"), elapsed: () => TimeSpan.FromSeconds(3)));
        Assert.Equal("type_db_capture_protocol_invalid", failure.Code);
        Assert.True(failure.CleanupConfirmed);
    }

    [Fact]
    public void AuthorityFixtureNeverReportsSuccessForUnconfirmedCleanupDecision()
    {
        using var fixture = CaptureOwnedProcess.Start(Fixture("authority-supervisor", "", "force-cleanup-unconfirmed"));
        try
        {
            Assert.True(fixture.Wait(10000));
            Assert.Equal(32, fixture.Process.ExitCode);
            var error = fixture.Process.StandardError.ReadToEnd();
            Assert.Contains("actual owned cleanup confirmed: True", error, StringComparison.Ordinal);
            Assert.Contains("fixture owned cleanup unconfirmed", error, StringComparison.Ordinal);
        }
        finally { StopFixtureTree(fixture); }
    }

    private static void StopFixtureTree(CaptureOwnedProcess fixture)
    {
        // Only the known synthetic fixture tree. Production Excel termination
        // continues to use exact parent-created handles without tree killing.
        if (!fixture.Exited) { fixture.Process.Kill(entireProcessTree: true); }
        Assert.True(fixture.StopAndConfirm());
    }

    [Fact]
    public async Task AuthorityFixtureTimeoutRetiresItsTestOwnedDescendant()
    {
        using var fixture = CaptureOwnedProcess.Start(Fixture("authority-supervisor", "", "force-authority-hang"));
        System.Diagnostics.Process? child = null;
        try
        {
            var line = await fixture.Process.StandardOutput.ReadLineAsync().WaitAsync(TimeSpan.FromSeconds(10));
            using var recorded = System.Text.Json.JsonDocument.Parse(line!);
            var identity = System.Text.Json.JsonSerializer.Deserialize<CaptureProcessIdentity>(recorded.RootElement.GetProperty("Identity").GetRawText())!;
            child = System.Diagnostics.Process.GetProcessById(identity.Pid);
            _ = child.SafeHandle;
            if (OperatingSystem.IsLinux())
            {
                var stat = File.ReadAllText($"/proc/{child.Id}/stat");
                var fields = stat[(stat.LastIndexOf(')') + 2)..].Split(' ');
                Assert.Equal(recorded.RootElement.GetProperty("StartToken").GetString(), fields[19]);
                Assert.Equal(fixture.Identity.Pid, int.Parse(fields[1], System.Globalization.CultureInfo.InvariantCulture));
            }
            else
            {
                Assert.Equal(identity.StartTicks, child.StartTime.ToUniversalTime().Ticks);
                if (OperatingSystem.IsWindows()) { Assert.Equal(fixture.Identity.Pid, ExcelBridgeSupport.TryGetParentProcessId(child.Id)); }
            }
            Assert.False(fixture.Wait(100));
        }
        finally
        {
            StopFixtureTree(fixture);
            if (child is not null)
            {
                using (child)
                {
                    var exited = child.WaitForExit(5000);
                    // Safety backstop also makes an isolated old-scope control
                    // fail without leaving its deliberately sleeping child.
                    if (!exited) { child.Kill(); Assert.True(child.WaitForExit(5000)); }
                    Assert.True(exited, "Fixture scope did not retire its test-owned descendant");
                }
            }
        }
    }

    [Fact]
    public void DirectoryCreationFailureStillRetiresFixture()
    {
        var blocked = Path.Combine(Path.GetTempPath(), "xlflow-blocked-directory-" + Guid.NewGuid().ToString("N"));
        using var other = CaptureOwnedProcess.Start(Fixture("owned"));
        try
        {
            File.WriteAllText(blocked, "owned file blocks directory creation");
            Assert.Throws<IOException>(() => WithFixtureDirectory(other, blocked, () => { }));
            Assert.True(other.Exited);
            Assert.True(File.Exists(blocked));
        }
        finally { Assert.True(other.StopAndConfirm()); File.Delete(blocked); }
    }

    [Fact]
    public void LeaseProbeRejectsOwnershipStillHeldByCallingThread()
    {
        var dir = Path.Combine(Path.GetTempPath(), "xlflow-lease-probe-" + Guid.NewGuid().ToString("N"));
        using var lease = TypeLibPublicationLease.Acquire(dir, CancellationToken.None);
        Assert.False(ProbeLeaseFromAnotherThread(dir));
    }

    [Fact]
    public void CancellationDuringOwnerExitWaitCannotProduceSuccessfulCapture()
    {
        using var cancel = new CancellationTokenSource();
        var failure = Assert.Throws<ReferenceCaptureException>(() => ReferenceCaptureSupervisor.Run("fixture", TimeSpan.FromSeconds(10),
            () => CaptureOwnedProcess.Start(Fixture("owned")), _ => Fixture("success"),
            cancellationToken: cancel.Token, ownerWaitCompleted: cancel.Cancel));
        Assert.Equal("type_db_capture_canceled", failure.Code);
        Assert.True(failure.CleanupConfirmed);
        AssertExited(failure.Owner!.Pid);
    }

    [Fact]
    public void CancellationDuringFinalCleanupCannotProduceSuccessfulCapture()
    {
        using var cancel = new CancellationTokenSource();
        var failure = Assert.Throws<ReferenceCaptureException>(() => ReferenceCaptureSupervisor.Run("fixture", TimeSpan.FromSeconds(10),
            () => CaptureOwnedProcess.Start(Fixture("owned")), _ => Fixture("success"),
            cancellationToken: cancel.Token, cleanupCompleted: cancel.Cancel));
        Assert.Equal("type_db_capture_canceled", failure.Code);
        Assert.True(failure.CleanupConfirmed);
        AssertExited(failure.Owner!.Pid);
    }

    [Fact]
    public void StartupCleanupFailurePreservesRecoveryDiagnosticAndKnownOwner()
    {
        var identity = new CaptureProcessIdentity(1234, 5678, "controlled-startup-image");
        var failure = Assert.Throws<ReferenceCaptureException>(() => ReferenceCaptureSupervisor.Run("fixture", TimeSpan.FromSeconds(10),
            () => throw new ReferenceCaptureException("type_db_capture_cleanup_failed", "controlled startup cleanup failure", owner: identity),
            _ => throw new InvalidOperationException("must not launch")));
        Assert.False(failure.CleanupConfirmed);
        Assert.Equal(identity, failure.Owner);
        Assert.Contains("controlled startup cleanup failure", failure.Message);
        Assert.Contains("no metadata was published", failure.Message);
    }

    [Fact]
    public void RegisteredLauncherAllowsExeInDirectoryName()
    {
        if (OperatingSystem.IsWindows())
        { Assert.Equal(@"C:\Office.exe\Bin\EXCEL.EXE", ReferenceCaptureLaunch.RegisteredExecutable(@"C:\Office.exe\Bin\EXCEL.EXE /automation")); }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void DeadlineAfterOwnerExitCannotPublishResult(bool expire)
    {
        using var watchdog = new CancellationTokenSource(TimeSpan.FromSeconds(30));
        var elapsed = TimeSpan.Zero;
        var reachedWait = false;
        var failure = Record.Exception(() => ReferenceCaptureSupervisor.Run("fixture", TimeSpan.FromSeconds(60),
            () => CaptureOwnedProcess.Start(Fixture("owned")), _ => Fixture("success"),
            ownerWaitCompleted: () => { reachedWait = true; if (expire) { elapsed = TimeSpan.FromSeconds(60); } },
            elapsed: () => elapsed, cancellationToken: watchdog.Token));
        Assert.False(watchdog.IsCancellationRequested, "Independent wall-clock watchdog fired");
        Assert.True(reachedWait);
        if (!expire) { Assert.Null(failure); }
        else
        {
            var timeout = Assert.IsType<ReferenceCaptureException>(failure);
            Assert.Equal("type_db_capture_timeout", timeout.Code);
            Assert.True(timeout.CleanupConfirmed);
            AssertExited(timeout.Owner!.Pid);
        }
    }

    [Fact]
    public void FrozenSimulatedClockStillHonorsIndependentWatchdog()
    {
        using var watchdog = new CancellationTokenSource(TimeSpan.FromMilliseconds(500));
        var failure = Assert.Throws<ReferenceCaptureException>(() => ReferenceCaptureSupervisor.Run("fixture", TimeSpan.FromSeconds(60),
            () => CaptureOwnedProcess.Start(Fixture("owned")), _ => Fixture("pre-owner-hang"), elapsed: () => TimeSpan.Zero, cancellationToken: watchdog.Token));
        Assert.Equal("type_db_capture_canceled", failure.Code);
        Assert.True(failure.CleanupConfirmed);
    }

    [Theory]
    [InlineData("success")]
    [InlineData("com-hang")]
    public void AccessedWorkerPipesAreClosedAfterSuccessOrTimeout(string mode)
    {
        StreamReader? stdout = null;
        StreamWriter? stdin = null;
        StreamReader? stderr = null;
        var phase = Path.Combine(Path.GetTempPath(), "xlflow-pipe-phase-" + Guid.NewGuid().ToString("N"));
        using var watchdog = new CancellationTokenSource(TimeSpan.FromSeconds(30));
        try
        {
            var failure = Record.Exception(() => ReferenceCaptureSupervisor.Run("fixture", ControlWatchdog,
                () => CaptureOwnedProcess.Start(Fixture("owned")), _ => Fixture(mode, "", mode == "success" ? "" : phase),
                workerStarted: process => { stdin = process.StandardInput; stdout = process.StandardOutput; stderr = process.StandardError; },
                elapsed: mode == "success" ? null : () => File.Exists(phase) ? ControlWatchdog : TimeSpan.Zero, cancellationToken: watchdog.Token));
            if (mode == "success") { Assert.Null(failure); }
            else { Assert.Equal(mode, File.ReadAllText(phase)); Assert.Equal("type_db_capture_timeout", Assert.IsType<ReferenceCaptureException>(failure).Code); }
            Assert.Throws<ObjectDisposedException>(() => stdin!.Write("closed"));
            Assert.Throws<ObjectDisposedException>(() => stdout!.Peek());
            Assert.Throws<ObjectDisposedException>(() => stderr!.Peek());
        }
        finally { File.Delete(phase); File.Delete(phase + ".ready"); }
    }

    [Fact]
    public void StalledStdinWriteCannotMakeTimeoutCleanupFlushIndefinitely()
    {
        StreamWriter? input = null;
        var phase = Path.Combine(Path.GetTempPath(), "xlflow-stdin-phase-" + Guid.NewGuid().ToString("N"));
        using var watchdog = new CancellationTokenSource(TimeSpan.FromSeconds(30));
        var watch = Stopwatch.StartNew();
        try
        {
            var failure = Assert.Throws<ReferenceCaptureException>(() => ReferenceCaptureSupervisor.Run(new string('x', 256 * 1024), ControlWatchdog,
                () => CaptureOwnedProcess.Start(Fixture("owned")), _ => Fixture("stdin-hang", "", phase),
                workerStarted: process => input = process.StandardInput, elapsed: () => File.Exists(phase) ? ControlWatchdog : TimeSpan.Zero, cancellationToken: watchdog.Token));
            Assert.Equal("stdin-hang", File.ReadAllText(phase));
            Assert.Equal("type_db_capture_timeout", failure.Code);
            Assert.True(failure.CleanupConfirmed);
            Assert.True(watch.Elapsed < TimeSpan.FromSeconds(45));
            AssertExited(failure.Owner!.Pid);
            Assert.Throws<ObjectDisposedException>(() => input!.Write("closed"));
        }
        finally { File.Delete(phase); File.Delete(phase + ".ready"); }
    }

    [System.Diagnostics.CodeAnalysis.SuppressMessage("Design", "CA1031:Do not catch general exception types", Justification = "The probe captures failures on its thread and asserts them on the test thread.")]
    private static bool ProbeLeaseFromAnotherThread(string directory)
    {
        var acquired = false;
        Exception? failure = null;
        var thread = new Thread(() =>
        {
            try
            {
                using var cancel = new CancellationTokenSource(TimeSpan.FromSeconds(1));
                using var lease = TypeLibPublicationLease.Acquire(directory, cancel.Token);
                acquired = true;
            }
            catch (OperationCanceledException) { }
            catch (Exception ex) { failure = ex; }
        })
        { IsBackground = true };
        thread.Start();
        Assert.True(thread.Join(TimeSpan.FromSeconds(10)), "Lease probe did not finish");
        Assert.Null(failure);
        return acquired;
    }

    [Fact]
    public void CancellationIsDistinctAndCleansOwnedProcesses()
    {
        using var cancel = new CancellationTokenSource();
        var ownerPid = 0;
        var error = Assert.Throws<ReferenceCaptureException>(() => ReferenceCaptureSupervisor.Run("fixture", TimeSpan.FromSeconds(10),
            () => CaptureOwnedProcess.Start(Fixture("owned")), _ => Fixture("com-hang"),
            identity => { ownerPid = identity.Pid; cancel.CancelAfter(500); }, cancellationToken: cancel.Token));
        Assert.Equal("type_db_capture_canceled", error.Code);
        Assert.True(error.CleanupConfirmed);
        AssertExited(ownerPid);
        _output.WriteLine($"canceled owner={ownerPid}; exit confirmed=true");
    }

    [Fact]
    public void EarlyChildExitRacesStillConfirmCleanup()
    {
        for (var attempt = 0; attempt < 12; attempt++)
        {
            var error = Assert.Throws<ReferenceCaptureException>(() => ReferenceCaptureSupervisor.Run("fixture", TimeSpan.FromSeconds(5),
                () => CaptureOwnedProcess.Start(Fixture("owned")), _ => Fixture("pre-owner-crash")));
            Assert.Equal("type_db_capture_worker_failed", error.Code);
            Assert.True(error.CleanupConfirmed);
            AssertExited(error.Owner!.Pid);
        }
        _output.WriteLine("12 early-exit process races confirmed cleanup");
    }

    [Fact]
    public void FailureImmediatelyAfterStartDoesNotNeedAChildNotificationToCleanOwner()
    {
        var ownerPid = 0;
        var error = Assert.Throws<ReferenceCaptureException>(() => ReferenceCaptureSupervisor.Run("fixture", TimeSpan.FromSeconds(2),
            () => CaptureOwnedProcess.Start(Fixture("owned")), _ => throw new InvalidOperationException("must not start child"),
            identity => { ownerPid = identity.Pid; throw new InvalidOperationException("fault before child/notification"); }));
        Assert.True(error.CleanupConfirmed);
        AssertExited(ownerPid);
        _output.WriteLine($"before-worker-notification owner={ownerPid}; exit confirmed=true");
    }

    [Fact]
    public void SuccessRequiresChildExitAndConfirmedOwnerExitBeforePublishing()
    {
        var dir = Path.Combine(Path.GetTempPath(), "xlflow-capture-success-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(dir);
        var ownerPid = 0;
        try
        {
            var service = new TypeLibImporterService((_, token) =>
            {
                var result = ReferenceCaptureSupervisor.Run("fixture", TimeSpan.FromSeconds(5),
                    () => CaptureOwnedProcess.Start(Fixture("owned")), _ => Fixture("success"), identity => ownerPid = identity.Pid, cancellationToken: token);
                AssertExited(ownerPid);
                Assert.False(File.Exists(Path.Combine(dir, "manifest.json")));
                return (result, "fixture-hash");
            });
            var response = service.Execute(new BridgeRequest { Command = "type-db-import" }, new TypeDbImportArguments(dir, "test", 5, "ignored", "fixture.xlsx"), CancellationToken.None);
            Assert.Null(response.Error);
            Assert.True(File.Exists(Path.Combine(dir, "manifest.json")));
            var metadata = Assert.IsType<Dictionary<string, object?>>(response.Extensions["type_db"]);
            Assert.Equal("supervised-v2", metadata["reference_capture"]);
            Assert.True(File.Exists(Assert.IsType<string>(metadata["reference_inventory_path"])));
            Assert.Equal(Path.Combine(dir, "reference-inventory." + metadata["generation"] + ".json"), metadata["reference_inventory_path"]);
            AssertExited(ownerPid);
            _output.WriteLine($"success owner={ownerPid}; result plus exit confirmed before publication=true");
        }
        finally { Directory.Delete(dir, true); }
    }

    [Fact]
    public void WorkerStartupPreservesInternalBoundaryAndDoesNotUseShell()
    {
        var request = new ReferenceCaptureRequest("nonce", "copy.xlsx", new(1, 2, "Excel.exe"));
        var info = ReferenceCaptureSupervisor.CreateWorker(request);
        Assert.Contains(BridgeStartup.InternalRunFlag, info.ArgumentList);
        Assert.Contains("--reference-capture-worker", info.ArgumentList);
        Assert.True(info.RedirectStandardInput);
        Assert.True(info.RedirectStandardOutput);
        Assert.True(info.RedirectStandardError);
    }

    [Fact]
    public void ExecutableSuffixInsideDirectoryWithSpaceIsNotTheServerBoundary()
    {
        if (OperatingSystem.IsWindows())
        { Assert.Equal(@"C:\Office.exe Backup\Bin\EXCEL.EXE", ReferenceCaptureLaunch.RegisteredExecutable(@"C:\Office.exe Backup\Bin\EXCEL.EXE /automation")); }
    }

    [Theory]
    [InlineData("EXCEL.EXE /automation")]
    [InlineData("cmd.exe /c EXCEL.EXE")]
    [InlineData("\"unclosed EXCEL.EXE")]
    [InlineData("C:\\Office\\EXCEL.EXE.old /automation")]
    [InlineData("\"C:\\Office\\EXCEL.EXE\".old")]
    public void RegisteredLauncherRejectsAmbiguousOrRelativeExecutables(string command)
    { Assert.Throws<InvalidOperationException>(() => ReferenceCaptureLaunch.RegisteredExecutable(command)); }

    [Theory]
    [InlineData("C:\\Program Files\\Office\\EXCEL.EXE /automation")]
    [InlineData("\"C:\\Program Files\\Office\\EXCEL.EXE\" /automation")]
    public void RegisteredLauncherPreservesExecutableToken(string command)
    { if (OperatingSystem.IsWindows()) { Assert.Equal("C:\\Program Files\\Office\\EXCEL.EXE", ReferenceCaptureLaunch.RegisteredExecutable(command)); } }

    private static void AssertExited(int pid)
    {
        Assert.True(pid > 0);
        try { using var process = Process.GetProcessById(pid); Assert.True(process.HasExited); }
        catch (ArgumentException) { }
    }

    private static ProcessStartInfo Fixture(string mode, string argument = "", string phase = "")
    {
        var dll = Path.Combine(AppContext.BaseDirectory, "capture-fixture", "Xlflow.CaptureFixture.dll");
        var info = new ProcessStartInfo(Environment.GetEnvironmentVariable("DOTNET_HOST_PATH") ?? "dotnet") { RedirectStandardInput = true, RedirectStandardOutput = true, RedirectStandardError = true };
        info.ArgumentList.Add(dll); info.ArgumentList.Add(mode); info.ArgumentList.Add(argument);
        info.ArgumentList.Add(phase);
        return info;
    }
}
