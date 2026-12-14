using System.Diagnostics.CodeAnalysis;
using System.Text.Json;
using Xlflow.ExcelBridge.Commands;
using Xlflow.ExcelBridge.Contract;
using Xlflow.ExcelBridge.Serialization;
using Xlflow.ExcelBridge.Services;

namespace Xlflow.ExcelBridge;

public static class BridgeHost
{
    [SuppressMessage("Design", "CA1031:Do not catch general exception types", Justification = "The bridge host must translate unexpected failures into structured JSON responses on stdout.")]
    public static int Run(string[] args, TextReader stdin, TextWriter stdout, TextWriter stderr, CommandRegistry? registry = null)
    {
        try
        {
            registry ??= CommandRegistry.CreateDefault();

            if (args.Contains("--version-json", StringComparer.OrdinalIgnoreCase))
            {
                StdinStdoutTransport.Write(stdout, BridgeInfo.Current());
                return 0;
            }

            if (args.Contains("--capabilities-json", StringComparer.OrdinalIgnoreCase))
            {
                StdinStdoutTransport.Write(stdout, new BridgeCapabilities(registry.CommandNames));
                return 0;
            }

            var request = StdinStdoutTransport.Read<BridgeRequest>(stdin);
            if (request is null)
            {
                StdinStdoutTransport.Write(stdout, BridgeResponse.Failed(
                    BridgeRequest.Unknown,
                    BridgeError.Create("BRIDGE_REQUEST_EMPTY", "No bridge request JSON was provided.", "transport.read")));
                return 2;
            }

            var handler = registry.Resolve(request.Command);
            if (handler is null || !handler.Supports(request))
            {
                StdinStdoutTransport.Write(stdout, BridgeResponse.Failed(
                    request,
                    BridgeError.Create("BRIDGE_COMMAND_UNSUPPORTED", $"Command '{request.Command}' is not supported by the .NET bridge.", "bridge.capability")));
                return 3;
            }

            BridgeResponse response;
            try { response = HandleCoordinated(request, handler, stderr); }
            catch (CommonAcquisitionException ex)
            {
                var failure = BridgeResponse.Failed(request, BridgeError.Create(ex.Code, ex.Message, "coordination.acquire"));
                StdinStdoutTransport.Write(stdout, AttachCleanupFailures(failure, ex.CleanupFailures));
                return 3;
            }
            StdinStdoutTransport.Write(stdout, response);
            return response.Status == BridgeStatus.Ok ? 0 : 1;
        }
        catch (JsonException ex)
        {
            StdinStdoutTransport.Write(stdout, BridgeResponse.Failed(
                BridgeRequest.Unknown,
                BridgeError.Create("BRIDGE_REQUEST_INVALID_JSON", ex.Message, "transport.read")));
            return 2;
        }
        catch (Exception ex)
        {
            stderr.WriteLine(ex);
            var failure = BridgeResponse.Failed(
                BridgeRequest.Unknown,
                BridgeError.Create("BRIDGE_FATAL", ex.Message, "bridge.host"));
            StdinStdoutTransport.Write(stdout, AttachCleanupFailures(failure,
                ex.Data["CommonCleanupFailures"] as IReadOnlyList<CommonCleanupFailure> ?? []));
            return 1;
        }
    }

    [SuppressMessage("Design", "CA1031:Do not catch general exception types", Justification = "Unknown handler failures must quarantine the shared resources and notify the parent before returning JSON.")]
    private static BridgeResponse HandleCoordinated(BridgeRequest request, ICommandHandler handler, TextWriter stderr)
    {
        using var commonLeases = CommonFileLease.ForRequest(request);
        BridgeResponse response;
        try { response = handler.Handle(request, CancellationToken.None); }
        catch (Exception ex) when (commonLeases.HasLeases)
        {
            stderr.WriteLine(ex);
            commonLeases.Retain();
            response = BridgeResponse.Failed(request, BridgeError.Create("BRIDGE_FATAL", ex.Message, "bridge.host")) with
            {
                Recovery = new BridgeRecovery { Required = true, Reason = "bridge_failure", Operation = request.Command, CleanupConfirmed = false }
            };
        }
        if (response.Recovery?.Required == true)
        {
            commonLeases.Retain();
        }

        return AttachCleanupFailures(response, commonLeases.ReleaseFailures());
    }

    private static BridgeResponse AttachCleanupFailures(BridgeResponse response, IReadOnlyList<CommonCleanupFailure> failures)
    {
        if (failures.Count == 0)
        {
            return response;
        }

        var extensions = new Dictionary<string, object?>(response.Extensions);
        var warnings = new List<object>();
        if (extensions.TryGetValue("warnings", out var existing))
        {
            var json = JsonSerializer.SerializeToElement(existing);
            if (json.ValueKind == JsonValueKind.Array)
            {
                warnings.AddRange(json.EnumerateArray().Select(item => (object)item.Clone()));
            }
        }
        warnings.AddRange(failures.Select(failure => (object)new Dictionary<string, object?>
        {
            ["code"] = "coordination_cleanup_failed",
            ["marker"] = failure.Marker,
            ["message"] = "Could not release common coordination marker: " + failure.Marker + ": " + failure.Error
        }));
        extensions["warnings"] = warnings;
        return response with { Extensions = extensions };
    }
}
