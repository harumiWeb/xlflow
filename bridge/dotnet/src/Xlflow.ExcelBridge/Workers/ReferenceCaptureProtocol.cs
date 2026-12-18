using System.Text;
using System.Text.Json;
using Xlflow.ExcelBridge.Services;

namespace Xlflow.ExcelBridge.Workers;

internal sealed record ReferenceCaptureRequest(string Nonce, string Path, CaptureProcessIdentity Owner);
internal sealed record ReferenceCaptureEntry(TypeLibProjectReference Reference, string SourcePath);
internal sealed record ReferenceCaptureMessage(string Kind, string Nonce, CaptureProcessIdentity? Owner = null,
    IReadOnlyList<ReferenceCaptureEntry>? References = null, string? Error = null);

internal static class ReferenceCaptureProtocol
{
    internal static readonly JsonSerializerOptions JSON = new();
    internal static string Encode<T>(T value) => JsonSerializer.Serialize(value, JSON);
    internal static T Decode<T>(string line) => JsonSerializer.Deserialize<T>(line, JSON) ?? throw new InvalidDataException("Empty capture protocol message");
    internal static void Write<T>(TextWriter output, T value) { output.WriteLine(Encode(value)); output.Flush(); }

    internal static async Task<string?> ReadLine(TextReader input, CancellationToken cancellationToken = default)
    {
        var text = new StringBuilder();
        var buffer = new char[1];
        while (await input.ReadAsync(buffer.AsMemory(), cancellationToken).ConfigureAwait(false) > 0)
        {
            if (buffer[0] == '\n') { return text.ToString().TrimEnd('\r'); }
            if (text.Length >= 1024 * 1024) { throw new InvalidDataException("Capture protocol message exceeds limit"); }
            text.Append(buffer[0]);
        }
        return text.Length == 0 ? null : throw new InvalidDataException("Truncated capture protocol message");
    }
}

internal sealed class ReferenceCaptureException(string code, string message, bool cleanupConfirmed = false, CaptureProcessIdentity? owner = null, int? workerPid = null) : Exception(message)
{
    internal string Code { get; } = code;
    internal bool CleanupConfirmed { get; } = cleanupConfirmed;
    internal CaptureProcessIdentity? Owner { get; } = owner;
    internal int? WorkerPid { get; } = workerPid;
}
