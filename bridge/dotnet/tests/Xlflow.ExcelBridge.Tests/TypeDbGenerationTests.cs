using System.Security.Cryptography;
using Xlflow.ExcelBridge.Contract;
using Xlflow.ExcelBridge.Services;
using Xlflow.ExcelBridge.Workers;

namespace Xlflow.ExcelBridge.Tests;

public sealed class TypeDbGenerationTests
{
    [NonRootPermissionFact]
    public void ActualManifestRenameFailureRetainsOldAcceptedBytes()
    {
        var dir = NewDirectory();
        FileStream? blocker = null;
        try
        {
            var before = Accepted(dir);
            using var stage = new TypeDbGeneration(dir, CancellationToken.None, (point, manifest) =>
            {
                if (point != "commit") { return; }
                if (OperatingSystem.IsWindows()) { blocker = File.Open(manifest, FileMode.Open, FileAccess.Read, FileShare.Read); }
                else { File.SetUnixFileMode(dir, UnixFileMode.UserRead | UnixFileMode.UserExecute); }
            });
            Populate(stage);
            var failure = Record.Exception(() => stage.Commit([]));
            Assert.True(failure is IOException or UnauthorizedAccessException, failure?.ToString() ?? "rename unexpectedly succeeded");
            Assert.False(stage.Committed);
            foreach (var (name, hash) in before) { Assert.Equal(hash, Hash(Path.Combine(dir, name))); }
        }
        finally
        {
            blocker?.Dispose();
            if (!OperatingSystem.IsWindows()) { File.SetUnixFileMode(dir, UnixFileMode.UserRead | UnixFileMode.UserWrite | UnixFileMode.UserExecute); }
            Directory.Delete(dir, true);
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void CommittedImporterReportsCommonReleaseQuarantineWithoutFalseFailure(bool usePathAlias)
    {
        if (usePathAlias && !OperatingSystem.IsWindows()) { return; } // Windows junction identity control.
        var directory = NewDirectory();
        var dir = directory;
        string? alias = null;
        string? marker = null;
        try
        {
            if (usePathAlias)
            {
                var physical = Path.Combine(directory, "physical");
                Directory.CreateDirectory(physical);
                alias = Path.Combine(directory, "alias");
                var info = new System.Diagnostics.ProcessStartInfo("cmd.exe") { UseShellExecute = false, CreateNoWindow = true, RedirectStandardOutput = true, RedirectStandardError = true };
                foreach (var argument in new[] { "/d", "/c", "mklink", "/J", alias, physical }) { info.ArgumentList.Add(argument); }
                using var process = System.Diagnostics.Process.Start(info)!;
                var completed = process.WaitForExit(10000);
                if (!completed) { process.Kill(false); Assert.True(process.WaitForExit(5000)); }
                Assert.True(completed, "Test junction creation did not complete");
                Assert.Equal(0, process.ExitCode);
                dir = alias;
            }
            Accepted(dir);
            string key;
            using (var probe = TypeDbDestinationLease.Common(dir, CancellationToken.None))
            { marker = probe.Marker; key = probe.Key; }
            var importer = new TypeLibImporterService((_, _) => (new ReferenceCaptureResult([], 1234, false), "fixture"), (point, _) =>
            { if (point == "cleanup") { File.WriteAllText(marker, "{\"token\":\"controlled-foreign\",\"key\":\"" + key + "\"}"); } });
            var response = importer.Execute(new BridgeRequest { Command = "type-db-reference-capture-v2" }, new TypeDbImportArguments(dir, "fixture", 6, "ignored", "unused.xlsx"), CancellationToken.None);
            Assert.Null(response.Error);
            Assert.Contains(response.Logs, log => log.Contains("common marker retained", StringComparison.Ordinal));
            Assert.True(File.Exists(Path.Combine(dir, "manifest.json")));
            Assert.Throws<CommonLeaseBusyException>(() => TypeDbDestinationLease.Common(dir, CancellationToken.None));
        }
        finally { if (marker is not null && File.Exists(marker)) { File.Delete(marker); } if (alias is not null && Directory.Exists(alias)) { Directory.Delete(alias); } Directory.Delete(directory, true); }
    }

    [Theory]
    [InlineData("write", 1)]
    [InlineData("write", 2)]
    [InlineData("validate", 1)]
    [InlineData("validate", 2)]
    [InlineData("commit", 1)]
    public void ImporterFailureAfterSuccessfulCapturePreservesAcceptedGeneration(string faultStage, int occurrence)
    {
        var dir = NewDirectory();
        try
        {
            var before = Accepted(dir);
            var calls = 0;
            var importer = new TypeLibImporterService((_, _) => (new ReferenceCaptureResult([], 1234, false), "controlled-hash"),
                (point, _) => { if (point == faultStage && ++calls == occurrence) { throw new IOException("controlled publication fault"); } });
            var response = importer.Execute(new BridgeRequest { Command = "type-db-reference-capture-v2" },
                new TypeDbImportArguments(dir, "fixture", 6, "ignored", "unused.xlsx"), CancellationToken.None);
            Assert.NotNull(response.Error);
            foreach (var (name, hash) in before) { Assert.Equal(hash, Hash(Path.Combine(dir, name))); }
        }
        finally { Directory.Delete(dir, true); }
    }

    [Fact]
    public void AbortNeverDeletesAFileWhoseCreateNewFailed()
    {
        var dir = NewDirectory();
        try
        {
            string name;
            using (var stage = new TypeDbGeneration(dir, CancellationToken.None))
            {
                name = "other." + stage.Generation + ".generated.json";
                File.WriteAllText(Path.Combine(dir, name), "foreign preexisting bytes");
                Assert.Throws<IOException>(() => stage.Write(name, "new"u8.ToArray()));
            }
            Assert.Equal("foreign preexisting bytes", File.ReadAllText(Path.Combine(dir, name)));
        }
        finally { Directory.Delete(dir, true); }
    }

    [Fact]
    public void AbortCleanupFailureReportsRecoverableUnpublishedFiles()
    {
        var dir = NewDirectory();
        try
        {
            using var stage = new TypeDbGeneration(dir, CancellationToken.None, (point, _) => { if (point == "abort-cleanup") { throw new IOException("controlled cleanup fault"); } });
            Populate(stage); stage.Dispose();
            Assert.NotEmpty(stage.Warnings);
            Assert.False(File.Exists(Path.Combine(dir, "manifest.json")));
        }
        finally { Directory.Delete(dir, true); }
    }
    [Theory]
    [InlineData("write", 1)]
    [InlineData("write", 2)]
    [InlineData("write", 3)]
    [InlineData("write", 4)]
    [InlineData("written", 1)]
    [InlineData("written", 2)]
    [InlineData("written", 3)]
    [InlineData("written", 4)]
    [InlineData("validate", 1)]
    [InlineData("validate", 2)]
    [InlineData("validate", 3)]
    [InlineData("validate", 4)]
    [InlineData("commit", 1)]
    public void EveryPrecommitFaultRetainsAllAcceptedBytes(string faultStage, int occurrence)
    {
        var dir = NewDirectory();
        try
        {
            var before = Accepted(dir);
            var calls = 0;
            Assert.Throws<IOException>(() =>
            {
                using var stage = new TypeDbGeneration(dir, CancellationToken.None, (point, _) =>
                { if (point == faultStage && ++calls == occurrence) { throw new IOException("controlled fault"); } });
                Populate(stage);
                stage.Commit([]);
            });
            foreach (var (name, hash) in before) { Assert.Equal(hash, Hash(Path.Combine(dir, name))); }
        }
        finally { Directory.Delete(dir, true); }
    }

    [Theory]
    [InlineData("write")]
    [InlineData("validate")]
    [InlineData("commit")]
    public void CancellationBeforeCommitPreservesOldGeneration(string point)
    {
        var dir = NewDirectory();
        try
        {
            var before = Accepted(dir);
            using var cancel = new CancellationTokenSource();
            Assert.Throws<OperationCanceledException>(() =>
            {
                using var stage = new TypeDbGeneration(dir, cancel.Token, (name, _) => { if (name == point) { cancel.Cancel(); } });
                Populate(stage); stage.Commit([]);
            });
            foreach (var (name, hash) in before) { Assert.Equal(hash, Hash(Path.Combine(dir, name))); }
        }
        finally { Directory.Delete(dir, true); }
    }

    [Theory]
    [InlineData("cleanup")]
    [InlineData("enumerate-cleanup")]
    public void PostcommitCleanupFailureIsSuccessfulWithRecoverableOrphans(string faultStage)
    {
        var dir = NewDirectory();
        try
        {
            Accepted(dir);
            using (var stage = new TypeDbGeneration(dir, CancellationToken.None, (name, _) => { if (name == faultStage) { throw new IOException("held orphan"); } }))
            {
                Populate(stage); stage.Commit([]);
                Assert.True(stage.Committed);
                Assert.NotEmpty(stage.Warnings);
                Assert.Contains(stage.Generation, File.ReadAllText(Path.Combine(dir, "manifest.json")));
                Assert.True(File.Exists(Path.Combine(dir, "old.generated.json")));
            }
            using (var recovery = new TypeDbGeneration(dir, CancellationToken.None))
            {
                Populate(recovery); recovery.Commit([]);
                Assert.False(File.Exists(Path.Combine(dir, "old.generated.json")));
                Assert.False(File.Exists(Path.Combine(dir, "reference-inventory.json")));
                Assert.True(File.Exists(Path.Combine(dir, "keep.txt")));
            }
        }
        finally { Directory.Delete(dir, true); }
    }

    [Fact]
    public void ChangedStagedBytesCannotCommit()
    {
        var dir = NewDirectory();
        try
        {
            var before = Accepted(dir);
            using var stage = new TypeDbGeneration(dir, CancellationToken.None, (point, path) =>
            { if (point == "validate") { File.WriteAllText(path, "replacement"); } });
            Populate(stage);
            Assert.Throws<InvalidDataException>(() => stage.Commit([]));
            foreach (var (name, hash) in before) { Assert.Equal(hash, Hash(Path.Combine(dir, name))); }
        }
        finally { Directory.Delete(dir, true); }
    }

    private static void Populate(TypeDbGeneration stage)
    {
        stage.Write("one." + stage.Generation + ".generated.json", "one"u8.ToArray());
        stage.Write("two." + stage.Generation + ".generated.json", "two"u8.ToArray());
        stage.Write("reference-inventory." + stage.Generation + ".json", "inventory"u8.ToArray());
    }
    private static string NewDirectory()
    { var path = Path.Combine(Path.GetTempPath(), "xlflow-generation-" + Guid.NewGuid().ToString("N")); Directory.CreateDirectory(path); return path; }
    private static Dictionary<string, string> Accepted(string dir)
    {
        var result = new Dictionary<string, string>();
        foreach (var name in new[] { "manifest.json", "old.generated.json", "reference-inventory.json", "keep.txt" })
        { File.WriteAllText(Path.Combine(dir, name), "accepted-" + name); result[name] = Hash(Path.Combine(dir, name)); }
        return result;
    }
    private static string Hash(string path) => Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(path)));
}
