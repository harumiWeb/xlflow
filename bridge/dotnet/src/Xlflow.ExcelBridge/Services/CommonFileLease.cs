using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Text.Json.Serialization;
using Xlflow.ExcelBridge.Contract;

namespace Xlflow.ExcelBridge.Services;

// Atomic create-new markers are shared by Windows and DrvFS. Native Windows
// byte-range locks and Linux flock do not exclude each other on that boundary.
internal sealed class CommonFileLease : IDisposable
{
    private static readonly string[] WorkbookFields = ["WorkbookPath", "BaseWorkbookPath", "OutputWorkbookPath", "SaveAsPath"];
    private static readonly string[] SourceFields = ["ModulesDir", "ClassesDir", "FormsDir", "WorkbookDir"];
    [JsonPropertyName("marker")]
    public string Marker { get; init; } = "";
    [JsonPropertyName("token")]
    public string Token { get; init; } = "";
    [JsonPropertyName("key")]
    public string Key { get; init; } = "";
    private bool _borrowed;
    private bool _disposed;
    private bool _retained;

    internal static string ResourceKey(string scope, string relative)
    {
        var key = new StringBuilder();
        foreach (var rune in relative.Replace('\\', '/').EnumerateRunes())
        {
            if (rune.Value > 127 && Rune.ToUpperInvariant(rune) != Rune.ToLowerInvariant(rune))
            {
                throw new IOException("Common coordination does not support non-ASCII case aliases.");
            }

            key.Append(rune.Value is >= 'A' and <= 'Z' ? ((char)(rune.Value + 32)).ToString() : rune.ToString());
        }
        return Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes("xlflow/common/v1\0" + scope + "\0" + key))).ToLowerInvariant();
    }

    internal static CommonFileLease AcquireAt(string stateRoot, string key, bool shared)
    {
        if (key.Length != 64 || key.Any(c => !char.IsAsciiHexDigit(c)))
        {
            throw new IOException("Invalid common coordination key.");
        }

        var root = Path.Combine(stateRoot, key);
        var readers = Path.Combine(root, "readers");
        Directory.CreateDirectory(readers);
        var token = Guid.NewGuid().ToString("N");
        var marker = shared ? Path.Combine(readers, token + ".json") : Path.Combine(root, "writer.json");
        var lease = new CommonFileLease { Marker = marker, Key = key, Token = token };
        FileStream file;
        try
        {
            file = new FileStream(marker, FileMode.CreateNew, FileAccess.Write, FileShare.ReadWrite | FileShare.Delete);
        }
        catch (IOException ex) when (MarkerExists(marker))
        {
            throw new CommonLeaseBusyException(marker, ex);
        }
        try
        {
            using (file)
            {
                var owner = JsonSerializer.SerializeToUtf8Bytes(new { token, key, host = "windows", pid = Environment.ProcessId });
                file.Write(owner);
            }
        }
        catch
        {
            // Only this create-new caller owns this marker, including when
            // publication of the diagnostic JSON failed midway.
            File.Delete(marker);
            throw;
        }
        try
        {
            if (shared ? MarkerExists(Path.Combine(root, "writer.json")) : Directory.EnumerateFileSystemEntries(readers).Any())
            {
                throw new CommonLeaseBusyException(shared ? Path.Combine(root, "writer.json") : readers);
            }

            return lease;
        }
        catch
        {
            lease.Dispose();
            throw;
        }
    }

    private static bool MarkerExists(string marker)
    {
        try { _ = File.GetAttributes(marker); return true; }
        catch (FileNotFoundException) { return false; }
        catch (DirectoryNotFoundException) { return false; }
    }

    private static string CanonicalPath(string value)
    {
        var full = Path.GetFullPath(value);
        var volume = Path.GetPathRoot(full) ?? throw new IOException("Missing common coordination volume.");
        var current = volume;
        foreach (var component in full[volume.Length..].Split(Path.DirectorySeparatorChar, StringSplitOptions.RemoveEmptyEntries))
        {
            current = Path.Combine(current, component);
            if (File.Exists(current) || Directory.Exists(current))
            {
                FileSystemInfo info = Directory.Exists(current) ? new DirectoryInfo(current) : new FileInfo(current);
                var target = info.ResolveLinkTarget(true);
                if (target is not null)
                {
                    current = target.FullName;
                }
            }
        }
        return current;
    }

    internal static CommonFileLease AcquirePath(string value, string scope, bool shared, IReadOnlyList<CommonFileLease> grants)
    {
        var canonical = CanonicalPath(value);
        var volume = Path.GetPathRoot(canonical) ?? "";
        if (volume.Length != 3 || volume[1] != ':')
        {
            throw new IOException("Common coordination requires a local Windows drive; UNC/WSL network aliases are unsupported.");
        }

        if (new DriveInfo(volume).DriveType != DriveType.Fixed)
        {
            throw new IOException("Common coordination requires a fixed local Windows drive.");
        }

        var stateRoot = Path.Combine(volume, ".xlflow-coordination-v1");
        var key = ResourceKey(scope, canonical[volume.Length..]);
        foreach (var grant in grants)
        {
            var expected = Path.Combine(stateRoot, key, "writer.json");
            if (grant.Key != key || !string.Equals(grant.Marker, expected, StringComparison.OrdinalIgnoreCase))
            {
                continue;
            }

            using var owner = JsonDocument.Parse(File.ReadAllText(expected));
            if (owner.RootElement.GetProperty("token").GetString() != grant.Token || owner.RootElement.GetProperty("key").GetString() != key)
            {
                throw new IOException("Common coordination borrow grant does not match its owner.");
            }

            return new CommonFileLease { Marker = expected, Token = grant.Token, Key = key, _borrowed = true };
        }
        try { return AcquireAt(stateRoot, key, shared); }
        catch (CommonLeaseBusyException ex) { throw new CommonLeaseBusyException(ex.Marker, ex, scope); }
    }

    internal static CommonLeaseSet ForRequest(BridgeRequest request)
    {
        var leases = new CommonLeaseSet();
        if (!OperatingSystem.IsWindows())
        {
            return leases;
        }

        try
        {
            var rawGrants = BridgePayload.GetString(request.Payload, "CommonWorkbookLeases");
            var grants = string.IsNullOrEmpty(rawGrants) ? [] : JsonSerializer.Deserialize<CommonFileLease[]>(rawGrants) ?? [];
            var workbooks = WorkbookFields
                .Select(key => BridgePayload.GetString(request.Payload, key)).Where(value => !string.IsNullOrWhiteSpace(value))
                .Select(value => CanonicalPath(value!)).Distinct(StringComparer.OrdinalIgnoreCase).Order(StringComparer.OrdinalIgnoreCase);
            foreach (var workbook in workbooks)
            {
                leases.Add(AcquirePath(workbook, "workbook", false, grants));
            }

            var command = request.Command.ToLowerInvariant();
            if (command is "pull" or "push")
            {
                var roots = new Dictionary<string, bool>(StringComparer.OrdinalIgnoreCase);
                foreach (var name in SourceFields)
                {
                    var value = BridgePayload.GetString(request.Payload, name);
                    if (string.IsNullOrWhiteSpace(value))
                    {
                        continue;
                    }

                    var source = CanonicalPath(value);
                    var current = source;
                    while (!string.IsNullOrEmpty(current))
                    {
                        var exclusive = current == source && command == "pull";
                        roots[current] = exclusive || roots.GetValueOrDefault(current);
                        current = Path.GetDirectoryName(current);
                    }
                }
                foreach (var entry in roots.OrderBy(pair => pair.Key, StringComparer.OrdinalIgnoreCase))
                {
                    leases.Add(AcquirePath(entry.Key, "source_tree", !entry.Value, []));
                }
            }
            return leases;
        }
        catch { leases.Dispose(); throw; }
    }

    internal void Retain()
    {
        if (!_borrowed)
        {
            _retained = true;
        }
    }

    public void Dispose()
    {
        if (_disposed || _borrowed || _retained)
        {
            return;
        }

        using var owner = JsonDocument.Parse(File.ReadAllText(Marker));
        if (owner.RootElement.GetProperty("token").GetString() != Token || owner.RootElement.GetProperty("key").GetString() != Key)
        {
            throw new IOException("Common coordination owner changed; refusing foreign-token cleanup.");
        }

        File.Delete(Marker);
        _disposed = true;
    }
}

internal sealed class CommonLeaseBusyException(string marker, Exception? inner = null, string scope = "workbook")
    : IOException("Common resource is busy or quarantined: " + marker, inner)
{
    internal string Marker { get; } = marker;
    internal string Scope { get; } = scope;
}

internal sealed class CommonLeaseSet : IDisposable
{
    private readonly List<CommonFileLease> _leases = [];
    internal bool HasLeases => _leases.Count != 0;
    internal void Add(CommonFileLease lease) => _leases.Add(lease);
    internal void Retain()
    {
        foreach (var lease in _leases)
        {
            lease.Retain();
        }
    }
    public void Dispose()
    {
        List<Exception> errors = [];
        for (var index = _leases.Count - 1; index >= 0; index--)
        {
            try { _leases[index].Dispose(); }
            catch (IOException ex) { errors.Add(ex); }
        }
        _leases.Clear();
        if (errors.Count != 0)
        {
            throw new AggregateException(errors);
        }
    }
}
