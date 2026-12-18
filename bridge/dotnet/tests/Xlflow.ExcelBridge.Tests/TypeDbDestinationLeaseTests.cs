using Xlflow.ExcelBridge.Services;

namespace Xlflow.ExcelBridge.Tests;

public sealed class TypeDbDestinationLeaseTests
{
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
