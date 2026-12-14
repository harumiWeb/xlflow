using System.Diagnostics.CodeAnalysis;
using System.Text.Json;
using Xlflow.ExcelBridge.Contract;
using Xlflow.ExcelBridge.Services;

namespace Xlflow.ExcelBridge.Tests;

public sealed class CommonFileLeaseTests
{
    [Theory]
    [InlineData("push")]
    [InlineData("PUSH")]
    [InlineData("pull")]
    [InlineData("PULL")]
    public void RequestBorrowsParentWorkbookAndProtectsSources(string command)
    {
        if (!OperatingSystem.IsWindows())
        {
            return;
        }

        var root = Path.Combine(Path.GetTempPath(), "xlflow-common-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try
        {
            var workbook = Path.Combine(root, "Book.xlsm");
            var source = Path.Combine(root, "src");
            using var parent = CommonFileLease.AcquirePath(workbook, "workbook", false, []);
            var request = new BridgeRequest
            {
                Command = command,
                Payload = JsonSerializer.SerializeToElement(new Dictionary<string, string>
                {
                    ["WorkbookPath"] = workbook,
                    ["ModulesDir"] = source,
                    ["CommonWorkbookLeases"] = JsonSerializer.Serialize(new[] { parent })
                })
            };
            using (var child = CommonFileLease.ForRequest(request))
            {
                Assert.Throws<CommonLeaseBusyException>(() => CommonFileLease.AcquirePath(source, "source_tree", false, []));
            }

            Assert.True(File.Exists(parent.Marker));
            using var sourceWriter = CommonFileLease.AcquirePath(source, "source_tree", false, []);
            Assert.Throws<CommonLeaseBusyException>(() => CommonFileLease.ForRequest(request));
            Assert.True(File.Exists(parent.Marker));
            sourceWriter.Dispose();
            // Partial failure released its ancestors; an unrelated sibling still works.
            using var independent = CommonFileLease.ForRequest(request with
            {
                Payload = JsonSerializer.SerializeToElement(new Dictionary<string, string>
                {
                    ["ModulesDir"] = Path.Combine(root, "other"),
                })
            });
        }
        finally { Directory.Delete(root, true); }
    }
    [Fact]
    public void SharedReadersAndExclusiveWriterNeverOverlap()
    {
        var root = Path.Combine(Path.GetTempPath(), "xlflow-common-" + Guid.NewGuid().ToString("N"));
        try
        {
            var key = CommonFileLease.ResourceKey("workbook", "build/Book.xlsm");
            using var first = CommonFileLease.AcquireAt(root, key, true);
            using var second = CommonFileLease.AcquireAt(root, key, true);
            Assert.Throws<CommonLeaseBusyException>(() => CommonFileLease.AcquireAt(root, key, false));
            first.Dispose(); second.Dispose();
            using var writer = CommonFileLease.AcquireAt(root, key, false);
            Assert.Throws<CommonLeaseBusyException>(() => CommonFileLease.AcquireAt(root, key, true));
            Assert.Throws<CommonLeaseBusyException>(() => CommonFileLease.AcquireAt(root, key, false));
            using var independent = CommonFileLease.AcquireAt(root, CommonFileLease.ResourceKey("workbook", "Other.xlsm"), false);
        }
        finally { Directory.Delete(root, true); }
    }

    [Fact]
    [SuppressMessage("Reliability", "CA2000:Dispose objects before losing scope", Justification = "The deliberately foreign grant must refuse disposal; the actual owner is disposed separately.")]
    public void RetainedMarkerRequiresOfflineRecoveryAndRejectsForeignCleanup()
    {
        var root = Path.Combine(Path.GetTempPath(), "xlflow-common-" + Guid.NewGuid().ToString("N"));
        try
        {
            var key = CommonFileLease.ResourceKey("workbook", "Book.xlsm");
            var lease = CommonFileLease.AcquireAt(root, key, false);
            lease.Retain(); lease.Dispose();
            Assert.Throws<CommonLeaseBusyException>(() => CommonFileLease.AcquireAt(root, key, false));
            // Offline recovery only after all holders have stopped.
            File.Delete(lease.Marker);
            using var next = CommonFileLease.AcquireAt(root, key, false);
            var foreign = new CommonFileLease { Marker = next.Marker, Key = key, Token = lease.Token };
            Assert.Throws<IOException>(() => foreign.Dispose());
            Assert.True(File.Exists(next.Marker));
        }
        finally { Directory.Delete(root, true); }
    }

    [Fact]
    public void CaseScopeAndUnicodeKeyBoundariesMatchGo()
    {
        Assert.Equal(CommonFileLease.ResourceKey("workbook", @"Project\Book.xlsm"), CommonFileLease.ResourceKey("workbook", "project/book.xlsm"));
        Assert.NotEqual(CommonFileLease.ResourceKey("workbook", "Book.xlsm"), CommonFileLease.ResourceKey("source_tree", "Book.xlsm"));
        Assert.Throws<IOException>(() => CommonFileLease.ResourceKey("workbook", "Ä.xlsm"));
        Assert.NotEmpty(CommonFileLease.ResourceKey("workbook", "資料/Book.xlsm"));
    }
}
