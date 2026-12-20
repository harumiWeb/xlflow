using System.Diagnostics;
using System.Diagnostics.CodeAnalysis;
using Xlflow.ExcelBridge.Services;

namespace Xlflow.ExcelBridge.Workers;

[SuppressMessage("Design", "CA1031:Do not catch general exception types", Justification = "Child reports failure; the supervising parent owns process cleanup.")]
internal static class ReferenceCaptureWorker
{
    internal static int Run(TextReader input, TextWriter output)
    {
        var nonce = "";
        object? excel = null;
        try
        {
            var line = ReferenceCaptureProtocol.ReadLine(input).GetAwaiter().GetResult() ?? throw new InvalidDataException("Missing capture request");
            var request = ReferenceCaptureProtocol.Decode<ReferenceCaptureRequest>(line);
            nonce = request.Nonce;
            CaptureWorkerAuthority.Validate(request.Owner);
            ValidateIdentity(request.Owner);
            ReferenceCaptureProtocol.Write(output, new ReferenceCaptureMessage("owner", nonce, request.Owner));
            if (input.ReadLine() != nonce) { throw new InvalidDataException("Capture ownership acknowledgement was not received"); }
            using var inspected = ReferenceWorkbookInput.InspectPrepared(request.Path);
            while (excel is null)
            {
                CaptureWorkerAuthority.Validate(request.Owner);
                ValidateIdentity(request.Owner);
                excel = ExcelBridgeSupport.TryGetExcelByProcessId(request.Owner.Pid);
                if (excel is null) { Thread.Sleep(50); }
            }
            ValidateIdentity(request.Owner);
            CaptureWorkerAuthority.Validate(request.Owner);
            if (ExcelBridgeSupport.GetExcelProcessId(excel) != request.Owner.Pid)
            { throw new InvalidOperationException("NativeOM returned another Excel instance"); }
            var attached = excel;
            excel = null; // CaptureAttached owns only this verified proxy.
            var references = TypeLibReferenceSnapshot.CaptureAttached(request.Path, attached, request.Owner.Pid);
            ReferenceCaptureProtocol.Write(output, new ReferenceCaptureMessage("result", nonce, References:
                references.Select(reference => new ReferenceCaptureEntry(reference, reference.Path)).ToArray()));
            return 0;
        }
        catch (Exception ex)
        {
            ReferenceCaptureProtocol.Write(output, new ReferenceCaptureMessage("error", nonce, Error: ex.Message));
            return 1;
        }
        finally
        {
            // A proxy failing identity checks must not receive Quit or mutations.
            ExcelBridgeSupport.ReleaseComObject(excel);
        }
    }

    private static void ValidateIdentity(CaptureProcessIdentity identity)
    {
        if (identity.Pid <= 0 || identity.StartTicks <= 0) { throw new InvalidDataException("Invalid capture process identity"); }
        using var process = Process.GetProcessById(identity.Pid);
        if (process.StartTime.ToUniversalTime().Ticks != identity.StartTicks || process.HasExited ||
            !string.Equals(process.MainModule?.FileName, identity.Image, StringComparison.OrdinalIgnoreCase))
        { throw new InvalidOperationException("Dedicated Excel identity changed"); }
    }
}
