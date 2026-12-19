using Xlflow.ExcelBridge.Services;

namespace Xlflow.ExcelBridge.Tests;

public sealed class TypeDbDestinationLeaseTests
{
    [Fact]
    public void CoordinationDenialDoesNotFallBackToDestinationOnlyPublication()
    {
        var dir = Path.Combine(Path.GetTempPath(), "xlflow-denied-" + Guid.NewGuid().ToString("N"));
        var namedCalled = false;
        Assert.Throws<UnauthorizedAccessException>(() => TypeDbDestinationLease.Acquire(dir, CancellationToken.None,
            () => throw new UnauthorizedAccessException("controlled coordination namespace denial"),
            () => { namedCalled = true; throw new InvalidOperationException("must not reach named-only fallback"); }));
        Assert.False(namedCalled);
        Assert.False(Directory.Exists(dir));
    }

    [Fact]
    public void PublisherUsesLeasedCanonicalDestinationAfterJunctionRetarget()
    {
        if (!OperatingSystem.IsWindows()) { return; }
        var root = Path.Combine(Path.GetTempPath(), "xlflow-canonical-publish-" + Guid.NewGuid().ToString("N"));
        var real = Path.Combine(root, "real"); var other = Path.Combine(root, "other"); var alias = Path.Combine(root, "alias");
        Directory.CreateDirectory(real); Directory.CreateDirectory(other);
        try
        {
            Junction(alias, real);
            var service = new TypeLibImporterService((_, _) =>
            {
                Directory.Delete(alias); Junction(alias, other);
                return (new Xlflow.ExcelBridge.Workers.ReferenceCaptureResult([], 0, false), "synthetic");
            });
            var response = service.Execute(new Xlflow.ExcelBridge.Contract.BridgeRequest { Command = "type-db-reference-capture-v2" },
                new TypeDbImportArguments(alias, "fixture", 6, "ignored", "unused.xlsx"), CancellationToken.None);
            Assert.Null(response.Error);
            Assert.True(File.Exists(Path.Combine(real, "manifest.json")));
            Assert.False(File.Exists(Path.Combine(other, "manifest.json")));
        }
        finally { if (Directory.Exists(alias)) { Directory.Delete(alias); } Directory.Delete(root, true); }
    }

    private static void Junction(string alias, string target)
    {
        var info = new System.Diagnostics.ProcessStartInfo("cmd.exe") { CreateNoWindow = true, UseShellExecute = false };
        foreach (var arg in new[] { "/d", "/c", "mklink", "/J", alias, target }) { info.ArgumentList.Add(arg); }
        using var process = System.Diagnostics.Process.Start(info)!;
        if (!process.WaitForExit(10000)) { process.Kill(false); Assert.True(process.WaitForExit(5000)); Assert.Fail("junction creation timed out"); }
        Assert.Equal(0, process.ExitCode);
    }
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    [System.Diagnostics.CodeAnalysis.SuppressMessage("Reliability", "CA2000:Dispose objects before losing scope", Justification = "This marker-only fixture deliberately makes lease disposal fail; finally performs explicit test-owned offline cleanup.")]
    public void AcquisitionFailurePreservesPrimaryAndReportsRetainedMarker(bool cleanupFails)
    {
        var dir = Path.Combine(Path.GetTempPath(), "xlflow-acquire-control-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(dir);
        var marker = Path.Combine(dir, "owned-marker.json");
        try
        {
            File.WriteAllText(marker, "{\"token\":\"controlled\",\"key\":\"controlled-key\"}");
            var common = new CommonFileLease
            {
                Marker = marker,
                Token = "controlled",
                Key = "controlled-key",
                RemoveMarker = path => { if (cleanupFails) { throw new IOException("controlled remove failure"); } File.Delete(path); }
            };
            var primary = new InvalidOperationException("controlled named acquisition failure");
            var failure = Record.Exception(() => TypeDbDestinationLease.Acquire(dir, CancellationToken.None, () => common, () => throw primary));
            if (cleanupFails)
            {
                Assert.Contains(marker, failure!.Message, StringComparison.Ordinal);
                Assert.Contains("recovery", failure.Message, StringComparison.Ordinal);
                Assert.Same(primary, failure.InnerException);
                Assert.True(File.Exists(marker));
            }
            else { Assert.Same(primary, failure); Assert.False(File.Exists(marker)); }
        }
        finally { Directory.Delete(dir, true); }
    }
    [Fact]
    public void UNCIsRejectedBeforeCanonicalFilesystemProbes()
    {
        if (OperatingSystem.IsWindows())
        {
            Assert.Throws<IOException>(() => TypeDbDestinationLease.Common(@"\\uncontacted-server\share\metadata", CancellationToken.None));
            Assert.Throws<IOException>(() => TypeDbDestinationLease.Common(@"\\?\UNC\uncontacted-server\share\metadata", CancellationToken.None));
        }
    }
    [Fact]
    public void CommonLeaseBlocksSameDirectoryButNotAnotherAndSurvivesDirectoryRemoval()
    {
        var root = Path.Combine(Path.GetTempPath(), "xlflow-destination-" + Guid.NewGuid().ToString("N"));
        var dir = Path.Combine(root, "metadata");
        Directory.CreateDirectory(dir);
        try
        {
            using (var owner = TypeDbDestinationLease.Common(dir, CancellationToken.None))
            {
                Assert.Throws<CommonLeaseBusyException>(() => TypeDbDestinationLease.Common(dir, CancellationToken.None));
                using var other = TypeDbDestinationLease.Common(dir + "-other", CancellationToken.None);
                Directory.Delete(dir);
                Assert.True(File.Exists(owner.Marker));
                Assert.Throws<CommonLeaseBusyException>(() => TypeDbDestinationLease.Common(dir, CancellationToken.None));
            }
            using var next = TypeDbDestinationLease.Acquire(dir, CancellationToken.None);
        }
        finally { Directory.Delete(root, true); }
    }

    [Fact]
    public void PreCanceledAcquireAndForeignMarkerNeverAcquireOrReclaim()
    {
        var root = Path.Combine(Path.GetTempPath(), "xlflow-destination-" + Guid.NewGuid().ToString("N"));
        string? testMarker = null;
        Directory.CreateDirectory(root);
        try
        {
            using var cancel = new CancellationTokenSource(); cancel.Cancel();
            Assert.Throws<OperationCanceledException>(() => TypeDbDestinationLease.Acquire(root, cancel.Token));
            var owner = TypeDbDestinationLease.Common(root, CancellationToken.None);
            testMarker = owner.Marker;
            File.WriteAllText(owner.Marker, "partial foreign marker");
            Assert.Throws<CommonLeaseBusyException>(() => TypeDbDestinationLease.Common(root, CancellationToken.None));
            Assert.ThrowsAny<System.Text.Json.JsonException>(owner.Dispose);
            Assert.True(File.Exists(owner.Marker));
            File.Delete(owner.Marker); // Explicit test-owned offline cleanup.
        }
        finally { if (testMarker is not null) { File.Delete(testMarker); } Directory.Delete(root, true); }
    }
}
