using System.Diagnostics;
using Xlflow.ExcelBridge.Contract;
using Xlflow.ExcelBridge.Services;
using Xlflow.ExcelBridge.Workers;
using Xunit.Abstractions;

namespace Xlflow.ExcelBridge.Tests;

public sealed class ReferenceCaptureSupervisorTests
{
    private readonly ITestOutputHelper _output;
    public ReferenceCaptureSupervisorTests(ITestOutputHelper output) { _output = output; }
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
    public void FailureRetiresOnlyParentCreatedProcessesAndPreservesPublication(string mode, string code)
    {
        using var other = CaptureOwnedProcess.Start(Fixture("owned"));
        var dir = Path.Combine(Path.GetTempPath(), "xlflow-capture-control-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(dir);
        var ownerPid = 0;
        try
        {
            foreach (var name in new[] { "manifest.json", "old.generated.json", "reference-inventory.json" }) { File.WriteAllText(Path.Combine(dir, name), "accepted-old-generation"); }
            var service = new TypeLibImporterService((_, token) =>
            {
                var result = ReferenceCaptureSupervisor.Run("fixture", TimeSpan.FromSeconds(2),
                    () => CaptureOwnedProcess.Start(Fixture("owned")),
                    _ => Fixture(mode, other.Identity.Pid.ToString(System.Globalization.CultureInfo.InvariantCulture)),
                    identity => ownerPid = identity.Pid, token);
                return (result, "fixture-hash");
            });
            var watch = Stopwatch.StartNew();
            var response = service.Execute(new BridgeRequest { Command = "type-db-import" }, new TypeDbImportArguments(dir, "test", 5, "ignored", "fixture.xlsx"), CancellationToken.None);
            Assert.Equal(code, response.Error?.Code);
            Assert.True(watch.Elapsed < TimeSpan.FromSeconds(15));
            Assert.Equal(true, response.Error?.Details?["cleanup_confirmed"]);
            Assert.False(other.Exited);
            AssertExited(ownerPid);
            foreach (var path in Directory.GetFiles(dir)) { Assert.Equal("accepted-old-generation", File.ReadAllText(path)); }
            Assert.Equal(3, Directory.GetFiles(dir).Length);
            using var cancel = new CancellationTokenSource(TimeSpan.FromSeconds(1));
            using var lease = TypeLibPublicationLease.Acquire(dir, cancel.Token);
            _output.WriteLine($"mode={mode}; owner={ownerPid}; other={other.Identity.Pid}; otherAlive={!other.Exited}; cleanup=true; oldGenerationPreserved=true; leaseReacquired=true; elapsedMs={watch.ElapsedMilliseconds}");
        }
        finally { other.StopAndConfirm(); Directory.Delete(dir, true); }
    }

    [Fact]
    public void CancellationIsDistinctAndCleansOwnedProcesses()
    {
        using var cancel = new CancellationTokenSource();
        var ownerPid = 0;
        var error = Assert.Throws<ReferenceCaptureException>(() => ReferenceCaptureSupervisor.Run("fixture", TimeSpan.FromSeconds(10),
            () => CaptureOwnedProcess.Start(Fixture("owned")), _ => Fixture("com-hang"),
            identity => { ownerPid = identity.Pid; cancel.CancelAfter(500); }, cancel.Token));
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
                    () => CaptureOwnedProcess.Start(Fixture("owned")), _ => Fixture("success"), identity => ownerPid = identity.Pid, token);
                AssertExited(ownerPid);
                Assert.False(File.Exists(Path.Combine(dir, "manifest.json")));
                return (result, "fixture-hash");
            });
            var response = service.Execute(new BridgeRequest { Command = "type-db-import" }, new TypeDbImportArguments(dir, "test", 5, "ignored", "fixture.xlsx"), CancellationToken.None);
            Assert.Null(response.Error);
            Assert.True(File.Exists(Path.Combine(dir, "manifest.json")));
            Assert.True(File.Exists(Path.Combine(dir, "reference-inventory.json")));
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
    }

    [Theory]
    [InlineData("EXCEL.EXE /automation")]
    [InlineData("cmd.exe /c EXCEL.EXE")]
    [InlineData("\"unclosed EXCEL.EXE")]
    public void RegisteredLauncherRejectsAmbiguousOrRelativeExecutables(string command)
    { Assert.Throws<InvalidOperationException>(() => ReferenceCaptureLaunch.RegisteredExecutable(command)); }

    private static void AssertExited(int pid)
    {
        Assert.True(pid > 0);
        try { using var process = Process.GetProcessById(pid); Assert.True(process.HasExited); }
        catch (ArgumentException) { }
    }

    private static ProcessStartInfo Fixture(string mode, string argument = "")
    {
        var dll = Path.Combine(AppContext.BaseDirectory, "capture-fixture", "Xlflow.CaptureFixture.dll");
        var info = new ProcessStartInfo(Environment.GetEnvironmentVariable("DOTNET_HOST_PATH") ?? "dotnet") { RedirectStandardInput = true, RedirectStandardOutput = true };
        info.ArgumentList.Add(dll); info.ArgumentList.Add(mode); info.ArgumentList.Add(argument);
        return info;
    }
}
