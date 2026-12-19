using Xlflow.ExcelBridge.Services;

namespace Xlflow.ExcelBridge.Tests;

public sealed class RegisteredTypeLibSourceTests
{
    private static readonly Guid ID = Guid.Parse("00020430-0000-0000-C000-000000000046");
    private const string Local = @"C:\Registered\Library.dll";
    [Fact]
    public void OmittedResourceWithMultipleExactRegistrationsIsAmbiguousBeforeAccess()
    {
        var probes = 0;
        var gate = new RegisteredTypeLibSource((_, _, _) => [new(ID, 1, 0, 0, Local + @"\1"), new(ID, 1, 0, 9, Local + @"\2")], _ => { probes++; return new Lease(); });
        Assert.Throws<InvalidOperationException>(() => TypeLibReferenceSnapshot.ResolveReferenceSource(Local, ID.ToString(), 1, 0, gate, _ => new(ID, 1, 0, 0)));
        Assert.Equal(0, probes);
        // Explicit registered suffix disambiguates without guessing a locale.
        var chosen = TypeLibReferenceSnapshot.ResolveReferenceSource(Local + @"\2", ID.ToString(), 1, 0, gate, _ => new(ID, 1, 0, 9));
        Assert.Equal((Local + @"\2", 9), chosen);
        Assert.Equal(1, probes);
    }

    [Fact]
    public void CapturedMajorZeroIsRefusedBeforeAccessButRegistryZeroRemainsSupported()
    {
        var loads = 0;
        var probes = 0;
        var gate = new RegisteredTypeLibSource((_, _, _) => { probes++; return [new(ID, 0, 0, 0, Local)]; }, _ => { probes++; return new Lease(); });
        Assert.Throws<InvalidOperationException>(() => TypeLibReferenceSnapshot.ResolveReferenceSource(Local, ID.ToString(), 0, 0, gate, _ => { loads++; return new(ID, 0, 0, 0); }));
        Assert.Throws<InvalidOperationException>(() => TypeLibImporterService.WithRegisteredSource(new(ID.ToString(), 0, 0, 0, Local), gate, _ => { loads++; return "must not load"; }));
        Assert.Equal(0, loads); Assert.Equal(0, probes);
        var fields = new Dictionary<string, object> { ["IsBroken"] = false, ["Name"] = "Zero", ["GUID"] = ID.ToString(), ["Major"] = 0, ["Minor"] = 0, ["FullPath"] = Local };
        var rejected = TypeLibReferenceSnapshot.ReadReference(1, name => fields[name], (path, id, major, minor) => TypeLibReferenceSnapshot.ResolveReferenceSource(path, id, major, minor, gate, _ => { loads++; return new(ID, 0, 0, 0); }));
        Assert.True(rejected.SourceUnavailable); Assert.Null(rejected.LCID); Assert.False(rejected.CanImport);
        Assert.Equal(0, loads); Assert.Equal(0, probes);
        var registry = TypeLibImporterService.WithRegisteredSource(new(ID.ToString(), 0, 0, 0), gate, _ => { loads++; return "registry positive"; });
        Assert.Equal("registry positive", registry); Assert.Equal(1, loads);
    }

    private sealed class Lease : IDisposable
    {
        internal bool Disposed;
        public void Dispose() => Disposed = true;
    }

    [Theory]
    [InlineData(@"\\server\share\library.dll")]
    [InlineData(@"\\?\C:\Registered\Library.dll")]
    [InlineData(@"\\.\C:\Registered\Library.dll")]
    [InlineData(@"C:Library.dll")]
    [InlineData("Library.dll")]
    [InlineData(@"C:\Registered\..\Library.dll")]
    [InlineData(@"C:\Registered\Library.dll:stream")]
    [InlineData(@"C:\Registered\Library.dll ")]
    [InlineData(@"C:\Registered\NUL.dll")]
    [InlineData(@"C:\Registered\COM1.tlb")]
    [InlineData(@"C:\Registered\LPT3")]
    public void BothParticipantsRejectInvalidPathsBeforeRegistryFileOrNativeAccess(string path)
    {
        var calls = 0;
        var gate = new RegisteredTypeLibSource((_, _, _) => { calls++; throw new Exception("registry must not run"); }, _ => { calls++; throw new Exception("file must not run"); });
        Assert.Throws<InvalidOperationException>(() => TypeLibReferenceSnapshot.ResolveReferenceSource(path, ID.ToString(), 1, 0, gate, _ => { calls++; throw new Exception("native must not run"); }));
        Assert.Throws<InvalidOperationException>(() => TypeLibImporterService.WithRegisteredSource(new(ID.ToString(), 1, 0, 0, path), gate, _ => { calls++; return 1; }));
        Assert.Equal(0, calls);
    }

    [Fact]
    public void WorkerNullSourceIsUnavailableRatherThanRegistrySelection()
    {
        var gate = new RegisteredTypeLibSource((_, _, _) => throw new Exception("must not query registry"), _ => throw new Exception("must not probe"));
        Assert.Throws<InvalidOperationException>(() => TypeLibReferenceSnapshot.ResolveReferenceSource(null!, ID.ToString(), 1, 0, gate, _ => throw new Exception("must not load")));
    }

    [Theory]
    [InlineData("missing")]
    [InlineData("identity")]
    [InlineData("version")]
    [InlineData("path")]
    [InlineData("remote-registration")]
    [InlineData("other-suffix")]
    public void BothParticipantsRejectUnregisteredOrMismatchedSourcesWithoutFileProbes(string failure)
    {
        var probes = 0;
        var entry = new RegisteredTypeLibPath(ID, 1, 0, 0, Local);
        entry = failure switch
        {
            "identity" => entry with { LibID = Guid.NewGuid() },
            "version" => entry with { Minor = 1 },
            "path" => entry with { Path = @"C:\Elsewhere\Library.dll" },
            "remote-registration" => entry with { Path = @"\\server\share\Library.dll" },
            "other-suffix" => entry with { Path = Local + @"\2" },
            _ => entry,
        };
        var gate = new RegisteredTypeLibSource((_, _, _) => failure == "missing" ? [] : [entry], _ => { probes++; throw new Exception("file must not run"); });
        var source = failure == "other-suffix" ? Local + @"\3" : Local;
        Assert.Throws<InvalidOperationException>(() => TypeLibReferenceSnapshot.ResolveReferenceSource(source, ID.ToString(), 1, 0, gate, _ => throw new Exception("native must not run")));
        Assert.Throws<InvalidOperationException>(() => TypeLibImporterService.WithRegisteredSource<int>(new(ID.ToString(), 1, 0, 0, source), gate, _ => throw new Exception("native must not run")));
        Assert.Equal(0, probes);
    }

    [Theory]
    [InlineData("")]
    [InlineData(@"\3")]
    public void ExactHostRegistrationSupportsCaseAndResourceOmissionWithLease(string suffix)
    {
        var leases = new List<Lease>();
        var entry = new RegisteredTypeLibPath(ID, 1, 0, 9, Local + suffix);
        var gate = new RegisteredTypeLibSource((id, major, minor) => { Assert.Equal(ID, id); Assert.Equal(1, major); Assert.Equal(0, minor); return [entry, entry with { Path = entry.Path.ToLowerInvariant() }]; }, path =>
        { Assert.Equal(Local, path); var lease = new Lease(); leases.Add(lease); return lease; });
        var observed = TypeLibReferenceSnapshot.ResolveReferenceSource(Local.ToLowerInvariant(), ID.ToString("B"), 1, 0, gate, path =>
        { Assert.False(leases[^1].Disposed); Assert.Equal(entry.Path, path); return new(ID, 1, 0, 9); });
        Assert.Equal((entry.Path, 9), observed);
        var published = TypeLibImporterService.WithRegisteredSource(new(ID.ToString(), 1, 0, 9, observed.Path), gate, path =>
        { Assert.False(leases[^1].Disposed); return path; });
        Assert.Equal(entry.Path, published);
        Assert.All(leases, lease => Assert.True(lease.Disposed));
        // Registry-only import also uses this exact locale/local path gate.
        Assert.Equal(entry.Path, TypeLibImporterService.WithRegisteredSource(new(ID.ToString(), 1, 0, 9), gate, path => path));
    }

    [Fact]
    public void PublisherRechecksChangedRegistrationAndWorkerWithholdsUnavailableIdentity()
    {
        var entry = new RegisteredTypeLibPath(ID, 1, 0, 0, Local);
        var probes = 0;
        var gate = new RegisteredTypeLibSource((_, _, _) => [entry], _ => { probes++; return new Lease(); });
        var captured = TypeLibReferenceSnapshot.ResolveReferenceSource(Local, ID.ToString(), 1, 0, gate, _ => new(ID, 1, 0, 0));
        entry = entry with { Path = @"C:\Changed\Library.dll" };
        Assert.Throws<InvalidOperationException>(() => TypeLibImporterService.WithRegisteredSource(new(ID.ToString(), 1, 0, 0, captured.Path), gate, _ => 1));
        Assert.Equal(1, probes);
        var fields = new Dictionary<string, object> { ["IsBroken"] = false, ["Name"] = "Library", ["GUID"] = ID.ToString(), ["Major"] = 1, ["Minor"] = 0, ["FullPath"] = Local };
        var reference = TypeLibReferenceSnapshot.ReadReference(1, name => fields[name], (path, id, major, minor) => TypeLibReferenceSnapshot.ResolveReferenceSource(path, id, major, minor, gate, _ => new(ID, 1, 0, 0)));
        Assert.True(reference.SourceUnavailable); Assert.Null(reference.LCID); Assert.False(reference.CanImport); Assert.False(reference.Broken);
        Assert.Equal(1, probes);
    }

    [Fact]
    public void WrongLocaleAndActualIdentityAreRefusedAndLeaseIsReleased()
    {
        using var lease = new Lease();
        var gate = new RegisteredTypeLibSource((_, _, _) => [new(ID, 1, 0, 9, Local)], _ => lease);
        Assert.Throws<InvalidOperationException>(() => TypeLibImporterService.WithRegisteredSource(new(ID.ToString(), 1, 0, 0, Local), gate, _ => 1));
        Assert.Throws<InvalidOperationException>(() => TypeLibReferenceSnapshot.ResolveReferenceSource(Local, ID.ToString(), 1, 0, gate, _ => new(ID, 1, 0, 0)));
        Assert.True(lease.Disposed);
    }

    [Fact]
    public void LocalFileFailureCannotReachNativeLoad()
    {
        var gate = new RegisteredTypeLibSource((_, _, _) => [new(ID, 1, 0, 0, Local)], _ => throw new IOException("missing/alias/nonfixed controlled"));
        Assert.Throws<IOException>(() => TypeLibReferenceSnapshot.ResolveReferenceSource(Local, ID.ToString(), 1, 0, gate, _ => throw new Exception("native must not run")));
        Assert.Throws<IOException>(() => TypeLibImporterService.WithRegisteredSource<int>(new(ID.ToString(), 1, 0, 0, Local), gate, _ => throw new Exception("native must not run")));
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    [InlineData(true, true)]
    public void PublisherSourceRejectionKeepsKnownPositiveButNeverCompleteAndFaultNeverPublishes(bool commitFault, bool majorZero)
    {
        var dir = Path.Combine(Path.GetTempPath(), "xlflow-source-gate-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(dir);
        try
        {
            var oldFiles = new[] { "manifest.json", "old.generated.json", "reference-inventory.json" };
            foreach (var name in oldFiles) { File.WriteAllText(Path.Combine(dir, name), "accepted-" + name); }
            var second = Guid.Parse("22222222-3333-4444-5555-666666666666");
            var gate = new RegisteredTypeLibSource((id, major, minor) => [new(id, major, minor, 0, id == ID || majorZero ? Local : @"C:\Changed\Library.dll")], _ => new Lease());
            var refs = new[] { new TypeLibProjectReference("Known", ID.ToString(), 1, 0, 0, false, Local), new TypeLibProjectReference("Changed", second.ToString(), majorZero ? 0 : 1, 0, 0, false, Local) };
            var importer = new TypeLibImporterService((_, _) => (new Xlflow.ExcelBridge.Workers.ReferenceCaptureResult(refs, 1234, false), "fixture"),
                (point, _) => { if (commitFault && point == "commit") { throw new IOException("controlled commit fault"); } },
                (_, registration) => TypeLibImporterService.WithRegisteredSource(registration, gate, _ => new Dictionary<string, object?> { ["schema_version"] = 2, ["audit"] = null, ["constants"] = new[] { new { name = "KnownPositive", library = "Known" } } }));
            var response = importer.Execute(new Xlflow.ExcelBridge.Contract.BridgeRequest { Command = "type-db-reference-capture-v2" }, new TypeDbImportArguments(dir, "fixture", 6, "ignored", "unused.xlsx"), CancellationToken.None);
            if (commitFault)
            {
                Assert.NotNull(response.Error);
                foreach (var name in oldFiles) { Assert.Equal("accepted-" + name, File.ReadAllText(Path.Combine(dir, name))); }
                Assert.Equal(oldFiles.Order(), Directory.GetFiles(dir).Select(Path.GetFileName).Order());
            }
            else
            {
                Assert.Null(response.Error);
                using var manifest = System.Text.Json.JsonDocument.Parse(File.ReadAllText(Path.Combine(dir, "manifest.json")));
                Assert.Equal(1, manifest.RootElement.GetProperty("libraries").GetArrayLength());
                var inventoryName = manifest.RootElement.GetProperty("reference_inventory").GetProperty("output").GetString()!;
                using var inventory = System.Text.Json.JsonDocument.Parse(File.ReadAllText(Path.Combine(dir, inventoryName)));
                Assert.False(inventory.RootElement.GetProperty("complete").GetBoolean());
                var references = inventory.RootElement.GetProperty("references");
                Assert.False(references[0].GetProperty("source_unavailable").GetBoolean());
                Assert.True(references[1].GetProperty("source_unavailable").GetBoolean());
                Assert.Equal(System.Text.Json.JsonValueKind.Null, references[1].GetProperty("lcid").ValueKind);
            }
        }
        finally { Directory.Delete(dir, true); }
    }

    [Fact]
    public void WindowsLocalLeasePreventsOrdinaryWritesAndRejectsExistingJunction()
    {
        if (!OperatingSystem.IsWindows()) { return; } // Actual Windows file-share and reparse policy control.
        var dir = Path.Combine(Path.GetTempPath(), "xlflow-source-file-" + Guid.NewGuid().ToString("N"));
        var physical = Path.Combine(dir, "physical"); var alias = Path.Combine(dir, "alias");
        Directory.CreateDirectory(physical);
        var file = Path.Combine(physical, "synthetic.tlb"); File.WriteAllText(file, "synthetic bytes, never loaded");
        try
        {
            using (RegisteredTypeLibSource.AcquireLocalFile(file))
            { Assert.Throws<IOException>(() => File.WriteAllText(file, "replacement")); Assert.Throws<IOException>(() => File.Delete(file)); }
            var info = new System.Diagnostics.ProcessStartInfo("cmd.exe") { UseShellExecute = false, CreateNoWindow = true, RedirectStandardOutput = true, RedirectStandardError = true };
            foreach (var argument in new[] { "/d", "/c", "mklink", "/J", alias, physical }) { info.ArgumentList.Add(argument); }
            using var process = System.Diagnostics.Process.Start(info)!;
            var completed = process.WaitForExit(10000);
            if (!completed) { process.Kill(false); Assert.True(process.WaitForExit(5000)); }
            Assert.True(completed); Assert.Equal(0, process.ExitCode);
            Assert.Throws<InvalidOperationException>(() => RegisteredTypeLibSource.AcquireLocalFile(Path.Combine(alias, "synthetic.tlb")));
            Assert.Equal("synthetic bytes, never loaded", File.ReadAllText(file));
        }
        finally { if (Directory.Exists(alias)) { Directory.Delete(alias); } Directory.Delete(dir, true); }
    }
}
