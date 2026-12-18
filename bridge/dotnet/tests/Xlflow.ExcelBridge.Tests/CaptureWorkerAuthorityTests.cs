using System.Diagnostics;
using Xlflow.ExcelBridge.Workers;

namespace Xlflow.ExcelBridge.Tests;

public sealed class CaptureWorkerAuthorityTests
{
    [Theory]
    [InlineData("owner-parent")]
    [InlineData("worker-parent")]
    [InlineData("owner-time")]
    [InlineData("owner-image")]
    [InlineData("supervisor-image")]
    [InlineData("supervisor-reused")]
    [InlineData("owner-reused")]
    [InlineData("parent-unavailable")]
    public void UnauthorizedSnapshotsCannotTargetExistingProcess(string change)
    {
        var owner = new CaptureProcessIdentity(2, 200, "EXCEL.EXE");
        var claimed = owner;
        var supervisor = new CaptureProcessIdentity(1, 100, "bridge.exe");
        var worker = new CaptureProcessIdentity(3, 300, "bridge.exe");
        var ownerParent = 1;
        var workerParent = 1;
        switch (change)
        {
            case "owner-parent": ownerParent = 99; break;
            case "worker-parent": workerParent = 99; break;
            case "owner-time": claimed = claimed with { StartTicks = 201 }; break;
            case "owner-image": claimed = claimed with { Image = "other.exe" }; break;
            case "supervisor-image": supervisor = supervisor with { Image = "caller.exe" }; break;
            case "supervisor-reused": supervisor = supervisor with { StartTicks = 400 }; break;
            case "owner-reused": owner = owner with { StartTicks = 400 }; break;
            case "parent-unavailable": workerParent = 0; break;
        }
        Assert.Throws<InvalidDataException>(() => CaptureWorkerAuthority.ValidateSnapshot(claimed, owner, supervisor, worker, workerParent, ownerParent));
    }

    [Theory]
    [InlineData("C:\\dotnet\\dotnet.exe")]
    [InlineData("C:\\caller.exe")]
    public void GenericHostCannotAssertBridgeAuthority(string path)
    { Assert.Contains("apphost", Assert.Throws<ReferenceCaptureException>(() => CaptureWorkerAuthority.RequireAppHost(path)).Message); }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void NativeParentChecksAcceptDedicatedSiblingsAndRejectUnrelatedOwner(bool unrelated)
    {
        if (!OperatingSystem.IsWindows()) { return; } // Native Windows ancestry contract.
        using var other = CaptureOwnedProcess.Start(Fixture("owned"));
        try
        {
            using var supervisor = CaptureOwnedProcess.Start(Fixture("authority-supervisor", unrelated ? other.Identity.Pid.ToString(System.Globalization.CultureInfo.InvariantCulture) : ""));
            try
            {
                using var output = supervisor.Process.StandardOutput;
                using var input = supervisor.Process.StandardInput;
                Assert.True(supervisor.Wait(10000));
                var text = output.ReadToEnd();
                Assert.Equal(unrelated ? 31 : 0, supervisor.Process.ExitCode);
                Assert.Contains(unrelated ? "rejected" : "authorized", text);
                Assert.False(other.Exited);
            }
            finally { supervisor.StopAndConfirm(); }
        }
        finally { other.StopAndConfirm(); }
    }

    [Fact]
    public void ExitedAuthorityProcessCannotSupplyAnIdentity()
    {
        using var process = CaptureOwnedProcess.Start(Fixture("owned"));
        try
        {
            Assert.True(process.StopAndConfirm());
            Assert.Throws<InvalidDataException>(() => CaptureWorkerAuthority.Identity(process.Process));
        }
        finally { process.StopAndConfirm(); }
    }

    [Fact]
    public void DirectWorkerCallerCannotUseSelfGeneratedAcknowledgementAsAuthority()
    {
        if (!OperatingSystem.IsWindows()) { return; } // Windows apphost boundary.
        var apphost = Path.Combine(AppContext.BaseDirectory, "xlflow-excel-bridge.exe");
        Assert.True(File.Exists(apphost));
        using var other = CaptureOwnedProcess.Start(Fixture("owned"));
        try
        {
            var start = new ProcessStartInfo(apphost) { RedirectStandardInput = true, RedirectStandardOutput = true };
            start.ArgumentList.Add("--bridge-internal-run");
            start.ArgumentList.Add("--reference-capture-worker");
            using var worker = CaptureOwnedProcess.Start(start);
            try
            {
                using var input = worker.Process.StandardInput;
                using var output = worker.Process.StandardOutput;
                input.WriteLine(ReferenceCaptureProtocol.Encode(new ReferenceCaptureRequest("caller-nonce", "unvalidated.xls", other.Identity)));
                input.WriteLine("caller-nonce"); input.Flush();
                Assert.True(worker.Wait(10000));
                var message = ReferenceCaptureProtocol.Decode<ReferenceCaptureMessage>(output.ReadLine()!);
                Assert.Equal("error", message.Kind);
                Assert.Equal(1, worker.Process.ExitCode);
                Assert.False(other.Exited);
            }
            finally { worker.StopAndConfirm(); }
        }
        finally { other.StopAndConfirm(); }
    }

    private static ProcessStartInfo Fixture(string mode, string argument = "")
    {
        var info = new ProcessStartInfo(Environment.GetEnvironmentVariable("DOTNET_HOST_PATH") ?? "dotnet") { RedirectStandardInput = true, RedirectStandardOutput = true };
        info.ArgumentList.Add(Path.Combine(AppContext.BaseDirectory, "capture-fixture", "Xlflow.CaptureFixture.dll"));
        info.ArgumentList.Add(mode); info.ArgumentList.Add(argument);
        return info;
    }
}
