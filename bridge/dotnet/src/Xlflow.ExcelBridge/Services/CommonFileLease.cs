using System.ComponentModel;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Text.Json.Serialization;
using Microsoft.Win32.SafeHandles;
using Xlflow.ExcelBridge.Contract;

namespace Xlflow.ExcelBridge.Services;

// Atomic create-new markers are shared by Windows and DrvFS. Native Windows
// byte-range locks and Linux flock do not exclude each other on that boundary.
internal sealed partial class CommonFileLease : IDisposable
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
    internal Action<string> RemoveMarker { get; init; } = File.Delete;
    internal string CanonicalResourcePath { get; set; } = "";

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
        var file = CreateMarker(marker);
        try
        {
            using (file)
            {
                var owner = JsonSerializer.SerializeToUtf8Bytes(new { token, key, host = "windows", pid = Environment.ProcessId });
                file.Write(owner);
            }
        }
        catch (Exception original)
        {
            // Only this create-new caller owns this marker, including when
            // publication of the diagnostic JSON failed midway.
            try { File.Delete(marker); }
            catch (Exception cleanup) when (cleanup is IOException or UnauthorizedAccessException)
            {
                throw new CommonAcquisitionException(original, [new(marker, cleanup.Message)]);
            }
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
        catch (Exception original)
        {
            try { lease.Dispose(); }
            catch (Exception cleanup) when (cleanup is IOException or UnauthorizedAccessException or JsonException)
            {
                throw new CommonAcquisitionException(original, [new(marker, cleanup.Message)]);
            }
            throw;
        }
    }

    private static bool MarkerExists(string marker)
    {
        try { _ = File.GetAttributes(marker); return true; }
        catch (FileNotFoundException) { return false; }
        catch (DirectoryNotFoundException) { return false; }
    }

    private static unsafe FileStream CreateMarker(string path)
    {
        if (!OperatingSystem.IsWindows())
        {
            try { return new FileStream(path, FileMode.CreateNew, FileAccess.Write, FileShare.ReadWrite | FileShare.Delete); }
            catch (IOException ex) when (IsUnixCreateCollision(ex)) { throw new CommonLeaseBusyException(path, ex); }
        }
        // Preserve NT status: Win32 Access Denied conflates ACL denial with
        // delete-pending. A second existence probe can also race with release.
        var full = Path.GetFullPath(path);
        var native = @"\??\" + (full.StartsWith(@"\\?\", StringComparison.Ordinal) ? full[4..] : full.StartsWith(@"\\", StringComparison.Ordinal) ? @"UNC\" + full[2..] : full);
        if (native.Length > 32766)
        {
            throw new PathTooLongException("Common marker path exceeds the NT Unicode limit.");
        }

        var buffer = Marshal.StringToHGlobalUni(native);
        SafeFileHandle? handle = null;
        try
        {
            var name = new NativeUnicodeString { Length = (ushort)(native.Length * 2), MaximumLength = (ushort)((native.Length + 1) * 2), Buffer = buffer };
            var attributes = new NativeObjectAttributes { Length = (uint)sizeof(NativeObjectAttributes), ObjectName = (nint)(&name), Attributes = 0x40 };
            var status = CreateNativeFile(out handle, 0x00120116, &attributes, out _, 0, 0x80, 7, 2, 0x60, 0, 0);
            if (status < 0)
            {
                if ((uint)status is 0xc0000035 or 0xc0000043 or 0xc0000056)
                {
                    throw new CommonLeaseBusyException(path);
                }

                var error = new Win32Exception((int)NativeStatusToDosError(status));
                throw new IOException("Could not create common marker " + path + ": " + error.Message, error);
            }
            var stream = new FileStream(handle, FileAccess.Write);
            handle = null; // FileStream owns the handle after successful construction.
            return stream;
        }
        finally { handle?.Dispose(); Marshal.FreeHGlobal(buffer); }
    }

    // .NET Unix IO exceptions preserve raw errno, not a Win32 HRESULT. EEXIST
    // is definitive even if the previous owner unlinks before we handle it.
    // Never classify access denial or an unrelated IO failure by probing a name.
    internal static bool IsUnixCreateCollision(IOException error) => error.HResult == 17;

    [StructLayout(LayoutKind.Sequential)]
    private struct NativeUnicodeString { internal ushort Length; internal ushort MaximumLength; internal nint Buffer; }
    [StructLayout(LayoutKind.Sequential)]
    private struct NativeObjectAttributes { internal uint Length; internal nint RootDirectory; internal nint ObjectName; internal uint Attributes; internal nint SecurityDescriptor; internal nint SecurityQualityOfService; }
    [StructLayout(LayoutKind.Sequential)]
    private struct NativeIOStatus { internal nint Status; internal nuint Information; }

    [LibraryImport("ntdll.dll", EntryPoint = "NtCreateFile")]
    private static unsafe partial int CreateNativeFile(out SafeFileHandle handle, uint access, NativeObjectAttributes* attributes, out NativeIOStatus ioStatus, nint allocationSize, uint fileAttributes, uint share, uint disposition, uint options, nint ea, uint eaLength);
    [LibraryImport("ntdll.dll", EntryPoint = "RtlNtStatusToDosError")]
    private static partial uint NativeStatusToDosError(int status);

    private static string CanonicalPath(string value)
    {
        var full = Path.GetFullPath(value);
        var tail = new Stack<string>();
        var candidate = full;
        while (true)
        {
            using var handle = OpenPath(candidate, 0, 7, IntPtr.Zero, 3, 0x02000000, IntPtr.Zero);
            if (!handle.IsInvalid)
            {
                var final = FinalPath(handle);
                foreach (var component in tail)
                {
                    final = Path.Combine(final, component);
                }
                return Path.GetFullPath(final);
            }
            var error = Marshal.GetLastPInvokeError();
            if (error is not (2 or 3))
            {
                throw new IOException("Could not resolve common coordination final path: " + candidate, new Win32Exception(error));
            }

            var parent = Path.GetDirectoryName(candidate);
            if (string.IsNullOrEmpty(parent))
            {
                throw new IOException("Could not resolve common coordination volume: " + full);
            }

            tail.Push(Path.GetFileName(candidate));
            candidate = parent;
        }
    }

    [LibraryImport("kernel32.dll", EntryPoint = "CreateFileW", StringMarshalling = StringMarshalling.Utf16, SetLastError = true)]
    private static partial SafeFileHandle OpenPath(string path, uint access, uint share, IntPtr security, uint creation, uint flags, IntPtr template);

    [LibraryImport("kernel32.dll", EntryPoint = "GetFinalPathNameByHandleW", SetLastError = true)]
    private static unsafe partial uint GetFinalPath(SafeFileHandle handle, char* buffer, uint length, uint flags);

    private static unsafe string FinalPath(SafeFileHandle handle)
    {
        var buffer = new char[512];
        while (true)
        {
            uint length;
            fixed (char* pointer = buffer) { length = GetFinalPath(handle, pointer, (uint)buffer.Length, 0); }
            if (length == 0)
            {
                throw new IOException("Could not resolve common coordination final path", new Win32Exception(Marshal.GetLastPInvokeError()));
            }

            if (length >= buffer.Length) { buffer = new char[length + 1]; continue; }
            var path = new string(buffer, 0, (int)length);
            if (path.StartsWith(@"\\?\UNC\", StringComparison.OrdinalIgnoreCase))
            {
                return @"\\" + path[8..];
            }

            return path.StartsWith(@"\\?\", StringComparison.OrdinalIgnoreCase) ? path[4..] : path;
        }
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
            if (!OwnerMatches(owner.RootElement, grant.Token, key))
            {
                throw new IOException("Common coordination borrow grant does not match its owner.");
            }

            return new CommonFileLease { Marker = expected, Token = grant.Token, Key = key, _borrowed = true, CanonicalResourcePath = canonical };
        }
        try { var lease = AcquireAt(stateRoot, key, shared); lease.CanonicalResourcePath = canonical; return lease; }
        catch (CommonLeaseBusyException ex) { throw new CommonLeaseBusyException(ex.Marker, ex, scope); }
        catch (CommonAcquisitionException ex) when (ex.InnerException is CommonLeaseBusyException)
        {
            var busy = (CommonLeaseBusyException)ex.InnerException;
            throw new CommonAcquisitionException(new CommonLeaseBusyException(busy.Marker, busy, scope), ex.CleanupFailures);
        }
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
            var observer = request.Command.Equals("session", StringComparison.OrdinalIgnoreCase) &&
                string.Equals(BridgePayload.GetString(request.Payload, "Action"), "status", StringComparison.OrdinalIgnoreCase);
            var workbooks = (observer ? [] : WorkbookFields)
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
        catch (Exception ex)
        {
            var failure = leases.Rollback(ex);
            if (ex is IOException or UnauthorizedAccessException or JsonException)
            {
                throw failure;
            }

            if (failure.CleanupFailures.Count != 0)
            {
                ex.Data["CommonCleanupFailures"] = failure.CleanupFailures;
            }

            throw;
        }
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
        if (!OwnerMatches(owner.RootElement, Token, Key))
        {
            throw new IOException("Common coordination owner changed; refusing foreign-token cleanup.");
        }

        RemoveMarker(Marker);
        _disposed = true;
    }

    private static bool OwnerMatches(JsonElement owner, string token, string key) =>
        owner.ValueKind == JsonValueKind.Object &&
        owner.TryGetProperty("token", out var recordedToken) && recordedToken.ValueKind == JsonValueKind.String && recordedToken.GetString() == token &&
        owner.TryGetProperty("key", out var recordedKey) && recordedKey.ValueKind == JsonValueKind.String && recordedKey.GetString() == key;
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
    internal CommonAcquisitionException Rollback(Exception original) => new(original, ReleaseFailures());

    internal IReadOnlyList<CommonCleanupFailure> ReleaseFailures()
    {
        List<CommonCleanupFailure> errors = [];
        for (var index = _leases.Count - 1; index >= 0; index--)
        {
            try { _leases[index].Dispose(); }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or JsonException)
            {
                errors.Add(new CommonCleanupFailure(_leases[index].Marker, ex.Message));
            }
        }
        _leases.Clear();
        return errors;
    }

    public void Dispose()
    {
        var failures = ReleaseFailures();
        if (failures.Count != 0)
        {
            throw new IOException("Common coordination cleanup failed: " + string.Join("; ", failures.Select(failure => failure.Marker + ": " + failure.Error)));
        }
    }
}

internal sealed record CommonCleanupFailure(string Marker, string Error);

internal sealed class CommonAcquisitionException(Exception original, IReadOnlyList<CommonCleanupFailure> cleanup)
    : IOException(original.Message, original)
{
    internal string Code { get; } = original is CommonAcquisitionException prior ? prior.Code
        : original is CommonLeaseBusyException { Scope: "source_tree" } ? "source_tree_busy"
        : original is CommonLeaseBusyException ? "workbook_busy" : "coordination_acquire_failed";
    internal IReadOnlyList<CommonCleanupFailure> CleanupFailures { get; } = original is CommonAcquisitionException priorFailure
        ? priorFailure.CleanupFailures.Concat(cleanup).ToArray() : cleanup;
}
