using System.Diagnostics;
using System.Diagnostics.CodeAnalysis;
using System.Runtime.InteropServices;
using System.Text.Json;
using Microsoft.Win32.SafeHandles;
using Xlflow.ExcelBridge.Contract;
using Xlflow.ExcelBridge.Services;

namespace Xlflow.ExcelBridge.Tests;

public sealed class CommonFileLeaseTests
{
    [Fact]
    public void DeletePendingWriterRemainsBusyForReadersUntilItsLastHandleCloses()
    {
        if (!OperatingSystem.IsWindows())
        {
            return;
        }

        var directory = Path.Combine(Path.GetTempPath(), "xlflow-delete-pending-" + Guid.NewGuid().ToString("N"));
        try
        {
            var key = CommonFileLease.ResourceKey("workbook", "Book.xlsm");
            using var writer = CommonFileLease.AcquireAt(directory, key, false);
            writer.Retain();
            using (var held = new FileStream(writer.Marker, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete, 4096, FileOptions.DeleteOnClose))
            {
                byte delete = 1;
                // Classic FileDispositionInformation retains the pending name;
                // a POSIX-style unlink would not exercise the reader probe.
                Assert.Equal(0, MarkDeletePending(held.SafeFileHandle, out _, ref delete, 1, 13));
                Assert.Throws<CommonLeaseBusyException>(() => CommonFileLease.AcquireAt(directory, key, true));
                Assert.Empty(Directory.EnumerateFileSystemEntries(Path.Combine(directory, key, "readers")));
            }
            using var reader = CommonFileLease.AcquireAt(directory, key, true);
        }
        finally { Directory.Delete(directory, true); }
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct NativeIOStatus { internal nint Status; internal nuint Information; }

    [DllImport("ntdll.dll", EntryPoint = "NtSetInformationFile", ExactSpelling = true)]
    private static extern int MarkDeletePending(SafeFileHandle handle, out NativeIOStatus status, ref byte flag, uint length, int informationClass);

    [Fact]
    public void UnixCreateCollisionSurvivesUnlinkWithoutMaskingPermissionErrors()
    {
        if (OperatingSystem.IsWindows())
        {
            return;
        }

        var directory = Path.Combine(Path.GetTempPath(), "xlflow-errno-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        var marker = Path.Combine(directory, "writer.json");
        try
        {
            File.WriteAllText(marker, "existing owner");
            var collision = Assert.Throws<IOException>(() =>
            {
                using var unexpected = new FileStream(marker, FileMode.CreateNew, FileAccess.Write);
            });
            Assert.Equal(17, collision.HResult); // native EEXIST from this runtime
            File.Delete(marker); // the other owner releases before the catch filter runs
            Assert.False(File.Exists(marker));
            Assert.True(CommonFileLease.IsUnixCreateCollision(collision));
            foreach (var errno in new[] { 1, 5, 13, 28, 80, 183 })
            {
                Assert.False(CommonFileLease.IsUnixCreateCollision(new IOException("operational failure", errno)));
            }

            // Root can bypass ordinary Unix mode denial; the raw-code checks
            // above still apply when running an elevated test container.
            if (Environment.UserName == "root")
            {
                return;
            }

            var denied = Path.Combine(directory, "denied");
            var key = CommonFileLease.ResourceKey("workbook", "Book.xlsm");
            var protectedDirectory = Path.Combine(denied, key);
            Directory.CreateDirectory(Path.Combine(protectedDirectory, "readers"));
            File.SetUnixFileMode(protectedDirectory, UnixFileMode.UserRead | UnixFileMode.UserExecute);
            try { Assert.Throws<UnauthorizedAccessException>(() => CommonFileLease.AcquireAt(denied, key, false)); }
            finally { File.SetUnixFileMode(protectedDirectory, UnixFileMode.UserRead | UnixFileMode.UserWrite | UnixFileMode.UserExecute); }
        }
        finally { Directory.Delete(directory, true); }
    }

    [Fact]
    public void ConcurrentReaderWriterAdmissionNeverOverlaps()
    {
        var directory = Path.Combine(Path.GetTempPath(), "xlflow-race-" + Guid.NewGuid().ToString("N"));
        var key = CommonFileLease.ResourceKey("workbook", "Book.xlsm");
        int readers = 0, writers = 0;
        try
        {
            Parallel.For(0, 8, worker =>
            {
                for (var attempt = 0; attempt < 100; attempt++)
                {
                    CommonFileLease lease;
                    var shared = worker % 2 == 0;
                    try { lease = CommonFileLease.AcquireAt(directory, key, shared); }
                    catch (CommonLeaseBusyException) { continue; }
                    using (lease)
                    {
                        if (shared)
                        {
                            Interlocked.Increment(ref readers);
                            Assert.Equal(0, Volatile.Read(ref writers));
                            Thread.Yield();
                            Interlocked.Decrement(ref readers);
                        }
                        else
                        {
                            Assert.Equal(1, Interlocked.Increment(ref writers));
                            Assert.Equal(0, Volatile.Read(ref readers));
                            Thread.Yield();
                            Interlocked.Decrement(ref writers);
                        }
                    }
                }
            });
        }
        finally { Directory.Delete(directory, true); }
    }

    [Fact]
    public void InvalidSourcePathRollsBackPreviouslyAcquiredWorkbook()
    {
        if (!OperatingSystem.IsWindows())
        {
            return;
        }

        var directory = Path.Combine(Path.GetTempPath(), "xlflow-invalid-path-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try
        {
            var workbook = Path.Combine(directory, "Book.xlsm");
            var request = new BridgeRequest { Command = "pull", Payload = JsonSerializer.SerializeToElement(new { WorkbookPath = workbook, ModulesDir = "invalid\0source" }) };
            Assert.Throws<ArgumentException>(() => CommonFileLease.ForRequest(request));
            using var next = CommonFileLease.AcquirePath(workbook, "workbook", false, []);
            Assert.True(File.Exists(next.Marker));
        }
        finally { Directory.Delete(directory, true); }
    }

    [Fact]
    public void SubstUsesFinalVolumeNamespaceForExistingAndMissingOutputs()
    {
        if (!OperatingSystem.IsWindows())
        {
            return;
        }

        var directory = Path.Combine(Path.GetTempPath(), "xlflow-subst-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        var existing = DriveInfo.GetDrives().Select(drive => drive.Name[..2]).ToHashSet(StringComparer.OrdinalIgnoreCase);
        var aliasDrive = Enumerable.Range('D', 'Z' - 'D' + 1).Reverse().Select(letter => ((char)letter) + ":").First(drive => !existing.Contains(drive));
        RunSubst(aliasDrive, directory);
        try
        {
            foreach (var name in new[] { "Book.xlsm", "missing/child/Output.xlsm" })
            {
                var real = Path.Combine(directory, name);
                if (name == "Book.xlsm")
                {
                    File.WriteAllText(real, "sentinel");
                }

                var alias = Path.Combine(aliasDrive + Path.DirectorySeparatorChar, name);
                string marker;
                using (var writer = CommonFileLease.AcquirePath(real, "workbook", false, []))
                {
                    marker = writer.Marker;
                    Assert.Equal(marker, Assert.Throws<CommonLeaseBusyException>(() => CommonFileLease.AcquirePath(alias, "workbook", false, [])).Marker);
                }
                using var throughAlias = CommonFileLease.AcquirePath(alias, "workbook", false, []);
                Assert.Equal(marker, throughAlias.Marker);
            }
        }
        finally { RunSubst(aliasDrive, "/D"); Directory.Delete(directory, true); }
    }

    private static void RunSubst(string drive, string target)
    {
        var start = new ProcessStartInfo(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.System), "subst.exe"))
        {
            UseShellExecute = false,
            CreateNoWindow = true,
        };
        start.ArgumentList.Add(drive); start.ArgumentList.Add(target);
        using var process = Process.Start(start) ?? throw new IOException("Could not start controlled SUBST fixture.");
        process.WaitForExit();
        Assert.Equal(0, process.ExitCode);
    }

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
            Assert.Equal("source_tree_busy", Assert.Throws<CommonAcquisitionException>(() => CommonFileLease.ForRequest(request)).Code);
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

    [Theory]
    [InlineData(false, "")]
    [InlineData(false, "{\"key\":")]
    [InlineData(true, "")]
    [InlineData(true, "{\"key\":")]
    public void IncompleteMarkersRequireExactOfflineCleanup(bool reader, string body)
    {
        var root = Path.Combine(Path.GetTempPath(), "xlflow-incomplete-" + Guid.NewGuid().ToString("N"));
        try
        {
            var key = CommonFileLease.ResourceKey("workbook", "Book.xlsm");
            var readers = Path.Combine(root, key, "readers");
            Directory.CreateDirectory(readers);
            var marker = reader ? Path.Combine(readers, "interrupted-owner.json") : Path.Combine(root, key, "writer.json");
            // Inject the durable state of a crash before JSON publication.
            File.WriteAllText(marker, body);
            var busy = Assert.Throws<CommonLeaseBusyException>(() => CommonFileLease.AcquireAt(root, key, false));
            Assert.Equal(reader ? readers : marker, busy.Marker);
            Assert.Equal(body, File.ReadAllText(marker));
            using var other = CommonFileLease.AcquireAt(root, CommonFileLease.ResourceKey("workbook", "Other.xlsm"), false);
            // All writers for key are stopped; remove only the known injected orphan.
            File.Delete(marker);
            using var next = CommonFileLease.AcquireAt(root, key, false);
            Assert.True(File.Exists(other.Marker));
            Assert.True(Directory.Exists(readers));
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
        Assert.Equal("3cf5a7045ce2ca7e4ff841d3450741e834a4211c5ba5357c2a59bc183d0adfa2", CommonFileLease.ResourceKey("workbook", "project/build/book.xlsm"));
        Assert.Equal("57203d7f6b9771fdbe77419f8fd4aca7649fd4e1ce0f2e41d50ffb8e70cec72a", CommonFileLease.ResourceKey("source_tree", "資料/部品"));
        Assert.Equal(CommonFileLease.ResourceKey("workbook", @"Project\Book.xlsm"), CommonFileLease.ResourceKey("workbook", "project/book.xlsm"));
        Assert.NotEqual(CommonFileLease.ResourceKey("workbook", "Book.xlsm"), CommonFileLease.ResourceKey("source_tree", "Book.xlsm"));
        Assert.Throws<IOException>(() => CommonFileLease.ResourceKey("workbook", "Ä.xlsm"));
        Assert.NotEmpty(CommonFileLease.ResourceKey("workbook", "資料/Book.xlsm"));
    }

    [Fact]
    public void SessionStatusRemainsAnObserverWhileMutatingActionsAreBlocked()
    {
        if (!OperatingSystem.IsWindows())
        {
            return;
        }

        var directory = Path.Combine(Path.GetTempPath(), "xlflow-status-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try
        {
            var path = Path.Combine(directory, "Book.xlsm");
            using var writer = CommonFileLease.AcquirePath(path, "workbook", false, []);
            foreach (var action in new[] { "status", "STATUS", "stop", "save" })
            {
                var request = new BridgeRequest { Command = "session", Payload = JsonSerializer.SerializeToElement(new { WorkbookPath = path, Action = action }) };
                if (action.Equals("status", StringComparison.OrdinalIgnoreCase))
                {
                    using var observer = CommonFileLease.ForRequest(request);
                    Assert.False(observer.HasLeases);
                }
                else
                {
                    Assert.Equal("workbook_busy", Assert.Throws<CommonAcquisitionException>(() => CommonFileLease.ForRequest(request)).Code);
                }
            }
            Assert.True(File.Exists(writer.Marker));
        }
        finally { Directory.Delete(directory, true); }
    }

    [Fact]
    [SuppressMessage("Reliability", "CA2000:Dispose objects before losing scope", Justification = "CommonLeaseSet owns and releases the injected leases; the denied marker is removed through its original owner.")]
    public void RollbackPreservesScopedFailureAndContinuesAfterAccessDenied()
    {
        var directory = Path.Combine(Path.GetTempPath(), "xlflow-rollback-" + Guid.NewGuid().ToString("N"));
        try
        {
            using var first = CommonFileLease.AcquireAt(directory, CommonFileLease.ResourceKey("source_tree", "a"), false);
            using var second = CommonFileLease.AcquireAt(directory, CommonFileLease.ResourceKey("source_tree", "b"), false);
            using var leases = new CommonLeaseSet();
            leases.Add(new CommonFileLease { Marker = first.Marker, Key = first.Key, Token = first.Token });
            leases.Add(new CommonFileLease { Marker = second.Marker, Key = second.Key, Token = second.Token, RemoveMarker = _ => throw new UnauthorizedAccessException("injected denial") });
            var failure = leases.Rollback(new CommonLeaseBusyException("contended", scope: "source_tree"));
            Assert.Equal("source_tree_busy", failure.Code);
            Assert.Equal(second.Marker, Assert.Single(failure.CleanupFailures).Marker);
            Assert.False(File.Exists(first.Marker));
            Assert.True(File.Exists(second.Marker));
            // The set removed first's token, so its original handle must not attempt a second removal.
            first.Retain();
        }
        finally { Directory.Delete(directory, true); }
    }
}
