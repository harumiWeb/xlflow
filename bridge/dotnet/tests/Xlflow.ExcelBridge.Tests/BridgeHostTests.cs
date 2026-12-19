using System.Text.Json;
using Xlflow.ExcelBridge.Commands;
using Xlflow.ExcelBridge.Contract;
using Xlflow.ExcelBridge.Diagnostics;
using Xlflow.ExcelBridge.Services;

namespace Xlflow.ExcelBridge.Tests;

public sealed class BridgeHostTests
{
    [Fact]
    public void LegacyCaptureCommandRejectsBeforeCallingCapture()
    {
        var called = false;
        var service = new TypeLibImporterService((_, _) => { called = true; throw new InvalidOperationException("must not capture"); });
        var handler = new TypeDbImportCommand(service, referenceCapture: true, legacy: true);
        var response = handler.Handle(new BridgeRequest { Command = "type-db-reference-capture", Payload = JsonSerializer.SerializeToElement(new { ReferenceWorkbook = "unused.xlsx" }) }, CancellationToken.None);
        Assert.Equal("type_db_args_invalid", response.Error?.Code);
        Assert.Equal("Capture requires the generation-v1 v2 command and matching CLI", response.Error!.Message);
        Assert.False(called);
        Assert.True(new TypeDbImportCommand(legacy: true).Supports(new BridgeRequest { Command = "type-db-import" }));
    }
    [Fact]
    public void LegacyRegistryCommandRejectsWorkbookSelectorWithoutCallingCapture()
    {
        var called = false;
        var service = new TypeLibImporterService((_, _) => { called = true; throw new InvalidOperationException("capture must not start"); });
        var handler = new TypeDbImportCommand(service);
        var response = handler.Handle(new BridgeRequest { Command = "type-db-import", Payload = JsonSerializer.SerializeToElement(new { OutputDir = "unused", ReferenceWorkbook = "fixture.xlsx" }) }, CancellationToken.None);
        Assert.Equal("type_db_args_invalid", response.Error?.Code);
        Assert.False(called);
    }
    [Fact]
    public void PublishedSuccessSurvivesCleanupFailureAndReportsMarker()
    {
        if (!OperatingSystem.IsWindows())
        {
            return;
        }

        var directory = Path.Combine(Path.GetTempPath(), "xlflow-release-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        string? marker = null;
        try
        {
            var path = Path.Combine(directory, "Book.xlsm");
            using (var canonical = CommonFileLease.AcquirePath(path, "workbook", false, []))
            {
                marker = canonical.Marker;
            }
            var request = new BridgeRequest { Command = "new", Payload = JsonSerializer.SerializeToElement(new { WorkbookPath = path }) };
            var registry = CommandRegistry.Create(probeExcel: null, newService: new FakeNewService((req, _) =>
            {
                // Simulate failed ownership verification at release without deleting another token.
                File.WriteAllText(marker!, "{\"token\":\"foreign\",\"key\":\"foreign\"}");
                return BridgeResponse.Ok(req, new Dictionary<string, object?> { ["publication"] = new { published = true } });
            }));
            using var stdin = new StringReader(JsonSerializer.Serialize(request));
            using var stdout = new StringWriter();
            using var stderr = new StringWriter();
            Assert.Equal(0, BridgeHost.Run([], stdin, stdout, stderr, registry));
            using var response = JsonDocument.Parse(stdout.ToString());
            Assert.True(response.RootElement.GetProperty("publication").GetProperty("published").GetBoolean());
            var warning = Assert.Single(response.RootElement.GetProperty("warnings").EnumerateArray());
            Assert.Equal("coordination_cleanup_failed", warning.GetProperty("code").GetString());
            Assert.Equal(marker, warning.GetProperty("marker").GetString());
            Assert.True(File.Exists(marker));
        }
        finally
        {
            if (marker is not null)
            {
                File.Delete(marker); // Controlled offline cleanup of this test's simulated token.
            }

            Directory.Delete(directory, true);
        }
    }

    [Fact]
    public void HandlerIOExceptionWithoutLeasesIsFatalRatherThanAcquisitionFailure()
    {
        using var stdin = new StringReader("{\"protocol_version\":1,\"command\":\"doctor\",\"payload\":{}}");
        using var stdout = new StringWriter();
        using var stderr = new StringWriter();
        var registry = CommandRegistry.Create(() => throw new IOException("handler failure"));
        Assert.Equal(1, BridgeHost.Run([], stdin, stdout, stderr, registry));
        using var response = JsonDocument.Parse(stdout.ToString());
        Assert.Equal("BRIDGE_FATAL", response.RootElement.GetProperty("error").GetProperty("code").GetString());
    }

    [Fact]
    public void VersionJsonWritesBridgeInfo()
    {
        using var stdout = new StringWriter();
        using var stderr = new StringWriter();

        var code = BridgeHost.Run(["--version-json"], TextReader.Null, stdout, stderr);

        Assert.Equal(0, code);
        using var json = JsonDocument.Parse(stdout.ToString());
        Assert.Equal("xlflow-excel-bridge", json.RootElement.GetProperty("name").GetString());
        Assert.Equal(ProtocolVersion.Current, json.RootElement.GetProperty("protocol_version").GetInt32());
    }

    [Fact]
    public void CapabilitiesJsonIncludesSupportedCommands()
    {
        using var stdout = new StringWriter();
        using var stderr = new StringWriter();

        var code = BridgeHost.Run(["--capabilities-json"], TextReader.Null, stdout, stderr);

        Assert.Equal(0, code);
        using var json = JsonDocument.Parse(stdout.ToString());
        var commands = json.RootElement.GetProperty("commands").EnumerateArray().Select(item => item.GetString()).ToArray();
        Assert.Contains("attach", commands);
        Assert.Contains("doctor", commands);
        Assert.Contains("edit", commands);
        Assert.Contains("export-image", commands);
        Assert.Contains("form-export-image", commands);
        Assert.Contains("form-write", commands);
        Assert.Contains("inspect", commands);
        Assert.Contains("inspect-form", commands);
        Assert.Contains("list", commands);
        Assert.Contains("macros", commands);
        Assert.Contains("new", commands);
        Assert.Contains("pull", commands);
        Assert.Contains("process", commands);
        Assert.Contains("push", commands);
        Assert.Contains("run", commands);
        Assert.Contains("runner", commands);
        Assert.Contains("session", commands);
        Assert.Contains("test", commands);
        Assert.Contains("type-db-import", commands);
        Assert.Contains("type-db-reference-capture", commands);
        Assert.Contains("type-db-import-v2", commands);
        Assert.Contains("type-db-reference-capture-v2", commands);
        Assert.Contains("ui", commands);
        Assert.Contains("vbe-oracle", commands);
    }

    [Fact]
    public void StdinDoctorRequestWritesBridgeResponse()
    {
        var probeResult = new ExcelDiagnosticsResult(
            ComActivation: true,
            Version: "16.0",
            Build: "17726.20160",
            VbideAccess: true,
            VbProjectAccess: true,
            VbProjectAccessError: null,
            AutomationSecurity: 1,
            TrustVbaAccess: null,
            Error: null,
            SystemProfileDesktop: new SystemProfileDesktopDiagnostics(System32: true, SysWow64: true));

        const string request = """
            {
              "protocol_version": 1,
              "request_id": "req-1",
              "command": "doctor",
              "payload": {}
            }
            """;
        using var stdin = new StringReader(request);
        using var stdout = new StringWriter();
        using var stderr = new StringWriter();

        var registry = CommandRegistry.Create(() => probeResult);
        var code = BridgeHost.Run([], stdin, stdout, stderr, registry);

        Assert.Equal(0, code);
        using var json = JsonDocument.Parse(stdout.ToString());
        Assert.Equal("req-1", json.RootElement.GetProperty("request_id").GetString());
        Assert.Equal("ok", json.RootElement.GetProperty("status").GetString());
        Assert.Equal("doctor", json.RootElement.GetProperty("command").GetString());
        Assert.Equal(ProtocolVersion.Current, json.RootElement.GetProperty("bridge").GetProperty("protocol_version").GetInt32());
        var diagnostics = json.RootElement.GetProperty("diagnostics");
        Assert.Equal("dotnet", diagnostics.GetProperty("requested_bridge").GetString());
        Assert.Equal("dotnet", diagnostics.GetProperty("selected_bridge").GetString());
        Assert.False(diagnostics.GetProperty("fallback").GetBoolean());
        Assert.False(diagnostics.GetProperty("legacy").GetBoolean());
        Assert.Equal(ProtocolVersion.Current, diagnostics.GetProperty("protocol_version").GetInt32());
        var excel = diagnostics.GetProperty("excel");
        Assert.True(excel.GetProperty("com_activation").GetBoolean());
        Assert.Equal("16.0", excel.GetProperty("version").GetString());
        Assert.Equal("17726.20160", excel.GetProperty("build").GetString());
        Assert.True(excel.GetProperty("vbide_access").GetBoolean());
        Assert.Equal(1, excel.GetProperty("automation_security").GetInt32());
        Assert.Equal(JsonValueKind.Null, excel.GetProperty("trust_vba_access").ValueKind);
        var systemProfileDesktop = excel.GetProperty("systemprofile_desktop");
        Assert.Equal("exists", systemProfileDesktop.GetProperty("system32").GetProperty("status").GetString());
        Assert.Equal("exists", systemProfileDesktop.GetProperty("syswow64").GetProperty("status").GetString());
        Assert.True(systemProfileDesktop.GetProperty("ok").GetBoolean());
    }

    [Fact]
    public void UnsupportedCommandReturnsStructuredErrorWithoutFallback()
    {
        const string request = """
            {
              "protocol_version": 1,
              "request_id": "req-2",
              "command": "unknown-command",
              "payload": {}
            }
            """;
        using var stdin = new StringReader(request);
        using var stdout = new StringWriter();
        using var stderr = new StringWriter();

        var code = BridgeHost.Run([], stdin, stdout, stderr);

        Assert.Equal(3, code);
        using var json = JsonDocument.Parse(stdout.ToString());
        Assert.Equal("failed", json.RootElement.GetProperty("status").GetString());
        Assert.Equal("BRIDGE_COMMAND_UNSUPPORTED", json.RootElement.GetProperty("error").GetProperty("code").GetString());
    }

    [Fact]
    public void RunRequestIsHandledByDefaultRegistryWithoutUnsupportedFallback()
    {
        const string request = """
            {
              "protocol_version": 1,
              "request_id": "req-run",
              "command": "run",
              "payload": {}
            }
            """;
        using var stdin = new StringReader(request);
        using var stdout = new StringWriter();
        using var stderr = new StringWriter();

        var code = BridgeHost.Run([], stdin, stdout, stderr);

        Assert.NotEqual(3, code);
        using var json = JsonDocument.Parse(stdout.ToString());
        Assert.Equal("run", json.RootElement.GetProperty("command").GetString());
        if (json.RootElement.GetProperty("status").GetString() == "failed")
        {
            Assert.NotEqual("BRIDGE_COMMAND_UNSUPPORTED", json.RootElement.GetProperty("error").GetProperty("code").GetString());
        }
    }

    [Fact]
    public void MacrosRequestIsHandledByDefaultRegistryWithoutUnsupportedFallback()
    {
        const string request = """
            {
              "protocol_version": 1,
              "request_id": "req-macros",
              "command": "macros",
              "payload": {}
            }
            """;
        using var stdin = new StringReader(request);
        using var stdout = new StringWriter();
        using var stderr = new StringWriter();

        var code = BridgeHost.Run([], stdin, stdout, stderr);

        Assert.NotEqual(3, code);
        using var json = JsonDocument.Parse(stdout.ToString());
        Assert.Equal("macros", json.RootElement.GetProperty("command").GetString());
        if (json.RootElement.GetProperty("status").GetString() == "failed")
        {
            Assert.NotEqual("BRIDGE_COMMAND_UNSUPPORTED", json.RootElement.GetProperty("error").GetProperty("code").GetString());
        }
    }

    [Fact]
    public void TestRequestIsHandledByDefaultRegistryWithoutUnsupportedFallback()
    {
        const string request = """
            {
              "protocol_version": 1,
              "request_id": "req-test",
              "command": "test",
              "payload": {}
            }
            """;
        using var stdin = new StringReader(request);
        using var stdout = new StringWriter();
        using var stderr = new StringWriter();

        var code = BridgeHost.Run([], stdin, stdout, stderr);

        Assert.NotEqual(3, code);
        using var json = JsonDocument.Parse(stdout.ToString());
        Assert.Equal("test", json.RootElement.GetProperty("command").GetString());
        if (json.RootElement.GetProperty("status").GetString() == "failed")
        {
            Assert.NotEqual("BRIDGE_COMMAND_UNSUPPORTED", json.RootElement.GetProperty("error").GetProperty("code").GetString());
        }
    }

    [Fact]
    public void EmptyStdinReturnsStructuredRequestEmptyError()
    {
        using var stdin = new StringReader(string.Empty);
        using var stdout = new StringWriter();
        using var stderr = new StringWriter();

        var code = BridgeHost.Run([], stdin, stdout, stderr);

        Assert.Equal(2, code);
        using var json = JsonDocument.Parse(stdout.ToString());
        Assert.Equal("failed", json.RootElement.GetProperty("status").GetString());
        Assert.Equal("BRIDGE_REQUEST_EMPTY", json.RootElement.GetProperty("error").GetProperty("code").GetString());
    }

    [Fact]
    public void StdinNewRequestPreservesNonAsciiWorkbookPath()
    {
        const string workbookPath = @"C:\work\てすと\sources\帳票.xlsm";
        const string request = """
            {
              "protocol_version": 1,
              "request_id": "req-new-nonascii",
              "command": "new",
              "payload": {
                "WorkbookPath": "C:\\work\\てすと\\sources\\帳票.xlsm"
              }
            }
            """;
        using var stdin = new StringReader(request);
        using var stdout = new StringWriter();
        using var stderr = new StringWriter();

        var registry = CommandRegistry.Create(
            probeExcel: null,
            newService: new FakeNewService((bridgeRequest, args) =>
            {
                Assert.Equal(workbookPath, args.WorkbookPath);
                return BridgeResponse.Ok(bridgeRequest, new Dictionary<string, object?>
                {
                    ["target"] = new Dictionary<string, object?>
                    {
                        ["path"] = args.WorkbookPath,
                    },
                });
            }));

        var code = BridgeHost.Run([], stdin, stdout, stderr, registry);

        Assert.Equal(0, code);
        using var json = JsonDocument.Parse(stdout.ToString());
        Assert.Equal("ok", json.RootElement.GetProperty("status").GetString());
        Assert.Equal(workbookPath, json.RootElement.GetProperty("target").GetProperty("path").GetString());
    }

    [Fact]
    public void InvalidJsonReturnsStructuredRequestInvalidJsonError()
    {
        using var stdin = new StringReader("{");
        using var stdout = new StringWriter();
        using var stderr = new StringWriter();

        var code = BridgeHost.Run([], stdin, stdout, stderr);

        Assert.Equal(2, code);
        using var json = JsonDocument.Parse(stdout.ToString());
        Assert.Equal("failed", json.RootElement.GetProperty("status").GetString());
        Assert.Equal("BRIDGE_REQUEST_INVALID_JSON", json.RootElement.GetProperty("error").GetProperty("code").GetString());
    }

    [Fact]
    public void UnknownHandlerFailureNotifiesBorrowingParentToQuarantine()
    {
        if (!OperatingSystem.IsWindows())
        {
            return;
        }

        var directory = Path.Combine(Path.GetTempPath(), "xlflow-borrow-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try
        {
            var path = Path.Combine(directory, "Book.xlsm");
            using var parent = CommonFileLease.AcquirePath(path, "workbook", false, []);
            var request = new BridgeRequest
            {
                Command = "new",
                Payload = JsonSerializer.SerializeToElement(new Dictionary<string, string>
                {
                    ["WorkbookPath"] = path,
                    ["CommonWorkbookLeases"] = JsonSerializer.Serialize(new[] { parent })
                })
            };
            using var stdin = new StringReader(JsonSerializer.Serialize(request));
            using var stdout = new StringWriter();
            using var stderr = new StringWriter();
            var registry = CommandRegistry.Create(probeExcel: null,
                newService: new FakeNewService((_, _) => throw new InvalidOperationException("unknown cleanup")));
            Assert.Equal(1, BridgeHost.Run([], stdin, stdout, stderr, registry));
            using var response = JsonDocument.Parse(stdout.ToString());
            Assert.True(response.RootElement.GetProperty("recovery").GetProperty("required").GetBoolean());
            Assert.False(response.RootElement.GetProperty("recovery").GetProperty("cleanup_confirmed").GetBoolean());
            Assert.True(File.Exists(parent.Marker));
        }
        finally { Directory.Delete(directory, true); }
    }

    private sealed class FakeNewService(Func<BridgeRequest, NewCommandArguments, BridgeResponse> handler) : INewService
    {
        public BridgeResponse Execute(BridgeRequest request, NewCommandArguments args, CancellationToken cancellationToken) => handler(request, args);
    }
}
