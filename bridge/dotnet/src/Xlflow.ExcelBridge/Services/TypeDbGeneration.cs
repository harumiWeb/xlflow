using System.Security.Cryptography;
using System.Text.Json;

namespace Xlflow.ExcelBridge.Services;

// Only immutable generation files are prepared before the one manifest rename.
// The fault hook is internal and used only by controlled filesystem tests.
internal sealed class TypeDbGeneration(string directory, CancellationToken cancellationToken, Action<string, string>? fault = null) : IDisposable
{
    internal string Generation { get; } = Guid.NewGuid().ToString("N");
    internal bool Committed { get; private set; }
    internal List<string> Warnings { get; } = [];
    private readonly Dictionary<string, string> _written = new(StringComparer.Ordinal);
    private static readonly JsonSerializerOptions JSON = new() { WriteIndented = true };

    internal string Write(string name, byte[] bytes)
    {
        if (Path.GetFileName(name) != name || name.Contains('\\')) { throw new InvalidDataException("Invalid generation filename"); }
        cancellationToken.ThrowIfCancellationRequested();
        var path = Path.Combine(directory, name);
        fault?.Invoke("write", path);
        var digest = Convert.ToHexString(SHA256.HashData(bytes)).ToLowerInvariant();
        using var output = new FileStream(path, FileMode.CreateNew, FileAccess.Write, FileShare.Read);
        _written.Add(path, digest);
        output.Write(bytes);
        fault?.Invoke("written", path);
        return digest;
    }

    internal void Commit(Dictionary<string, object?> manifest)
    {
        manifest["publication"] = "generation-v1";
        manifest["generation"] = Generation;
        var temporary = ".manifest." + Generation + ".tmp";
        Write(temporary, JsonSerializer.SerializeToUtf8Bytes(manifest, JSON));
        foreach (var (path, digest) in _written)
        {
            cancellationToken.ThrowIfCancellationRequested();
            fault?.Invoke("validate", path);
            if (!string.Equals(Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(path))), digest, StringComparison.OrdinalIgnoreCase))
            { throw new InvalidDataException("Staged generation bytes changed: " + path); }
        }
        fault?.Invoke("commit", Path.Combine(directory, "manifest.json"));
        cancellationToken.ThrowIfCancellationRequested();
        File.Move(Path.Combine(directory, temporary), Path.Combine(directory, "manifest.json"), true);
        Committed = true;
        // Past the commit point a cleanup/cancellation cannot undo publication.
        try
        {
            fault?.Invoke("enumerate-cleanup", directory);
            foreach (var path in Directory.EnumerateFiles(directory))
            {
                if (_written.ContainsKey(path) || !OwnedOrphan(Path.GetFileName(path))) { continue; }
                try { fault?.Invoke("cleanup", path); File.Delete(path); }
                catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or OperationCanceledException)
                { Warnings.Add("publication committed; orphan cleanup requires recovery: " + path + ": " + ex.Message); }
            }
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or OperationCanceledException)
        { Warnings.Add("publication committed; orphan enumeration requires recovery: " + ex.Message); }
    }

    internal static bool OwnedOrphan(string name) => name.EndsWith(".generated.json", StringComparison.OrdinalIgnoreCase) ||
        name.Equals("reference-inventory.json", StringComparison.OrdinalIgnoreCase) ||
        IsGenerationName(name, "reference-inventory.", ".json") || IsGenerationName(name, ".manifest.", ".tmp");

    private static bool IsGenerationName(string name, string prefix, string suffix) => name.StartsWith(prefix, StringComparison.Ordinal) &&
        name.EndsWith(suffix, StringComparison.Ordinal) && name.Length == prefix.Length + 32 + suffix.Length &&
        name.Substring(prefix.Length, 32).All(c => c is >= '0' and <= '9' or >= 'a' and <= 'f');

    public void Dispose()
    {
        if (Committed) { return; }
        foreach (var path in _written.Keys)
        {
            try { fault?.Invoke("abort-cleanup", path); File.Delete(path); }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            { Warnings.Add("unpublished generation remains for recovery: " + path + ": " + ex.Message); }
        }
    }
}
