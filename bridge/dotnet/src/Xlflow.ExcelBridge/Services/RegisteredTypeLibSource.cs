using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.Runtime.InteropServices;
using Microsoft.Win32;
using Microsoft.Win32.SafeHandles;

namespace Xlflow.ExcelBridge.Services;

internal sealed record RegisteredTypeLibPath(Guid LibID, int Major, int Minor, int LCID, string Path);

// Shared by the capture worker and publisher, including registry-only import.
// Registry membership is an operational source restriction, not signature trust.
internal sealed partial class RegisteredTypeLibSource(
    Func<Guid, int, int, IReadOnlyList<RegisteredTypeLibPath>> registrations,
    Func<string, IDisposable> acquireLocalFile)
{
    internal static RegisteredTypeLibSource System { get; } = new(ReadRegistrations, AcquireLocalFile);

    internal T Use<T>(string? source, string libID, int major, int minor, int? locale, Func<RegisteredTypeLibPath, T> load)
    {
        if (!Guid.TryParse(libID, out var id) || id == Guid.Empty || major < 0 || major > ushort.MaxValue || minor < 0 || minor > ushort.MaxValue || locale < 0)
        { throw new InvalidOperationException("Invalid registered TypeLib identity"); }
        if (source is not null && major == 0)
        { throw new InvalidOperationException("Captured reference major version zero is unsupported"); }
        // Reject untrusted path forms before registration/drive/file/locator access.
        (string Physical, string Resource)? requested = source is null ? null : Parse(source);
        var candidates = new Dictionary<string, RegisteredTypeLibPath>(StringComparer.OrdinalIgnoreCase);
        foreach (var entry in registrations(id, major, minor).OrderBy(e => e.LCID))
        {
            if (entry.LibID != id || entry.Major != major || entry.Minor != minor || entry.LCID < 0 || locale.HasValue && locale != entry.LCID) { continue; }
            (string Physical, string Resource) registered;
            try { registered = Parse(entry.Path); }
            catch (InvalidOperationException) { continue; }
            if (requested.HasValue && (!string.Equals(requested.Value.Physical, registered.Physical, StringComparison.OrdinalIgnoreCase) ||
                requested.Value.Resource.Length > 0 && requested.Value.Resource != registered.Resource)) { continue; }
            var candidate = entry with { Path = registered.Physical + registered.Resource };
            candidates.TryAdd(entry.LCID.ToString(CultureInfo.InvariantCulture) + ":" + candidate.Path, candidate);
        }
        if (candidates.Count != 1)
        { throw new InvalidOperationException("TypeLib source is missing or ambiguous among exact registered local sources in this host registry view"); }
        var selected = candidates.Values.Single();
        // An omitted suffix is not authority to choose the first locale/resource.
        // No arbitrary path probing, virtual relocation, or other registry view.
        using var locked = acquireLocalFile(Parse(selected.Path).Physical);
        return load(selected);
    }

    private static (string Physical, string Resource) Parse(string source)
    {
        var path = source.Replace('/', '\\');
        if (path.Length < 4 || !char.IsAsciiLetter(path[0]) || path[1] != ':' || path[2] != '\\' || path.Contains('"'))
        { throw new InvalidOperationException("TypeLib source requires a fixed local absolute path"); }
        var parts = path[3..].Split('\\');
        if (parts.Any(part => part.Length == 0 || part is "." or ".." || part.EndsWith(' ') || part.EndsWith('.') || IsDeviceName(part) || part.Any(c => c < 32 || ":*?<>|".Contains(c))))
        { throw new InvalidOperationException("TypeLib source path is ambiguous or unsupported"); }
        var resource = "";
        if (parts.Length > 1 && parts[^1].All(char.IsAsciiDigit))
        {
            if (!ushort.TryParse(parts[^1], NumberStyles.None, CultureInfo.InvariantCulture, out var index) || index == 0)
            { throw new InvalidOperationException("Unsupported TypeLib resource suffix"); }
            resource = "\\" + index.ToString(CultureInfo.InvariantCulture);
            path = path[..(path.LastIndexOf('\\'))];
        }
        return (path, resource);
    }

    private static bool IsDeviceName(string part)
    {
        var name = part.Split('.')[0];
        return name.Equals("CON", StringComparison.OrdinalIgnoreCase) || name.Equals("PRN", StringComparison.OrdinalIgnoreCase) ||
            name.Equals("AUX", StringComparison.OrdinalIgnoreCase) || name.Equals("NUL", StringComparison.OrdinalIgnoreCase) ||
            name.Equals("CONIN$", StringComparison.OrdinalIgnoreCase) || name.Equals("CONOUT$", StringComparison.OrdinalIgnoreCase) ||
            name.Length == 4 && (name.StartsWith("COM", StringComparison.OrdinalIgnoreCase) || name.StartsWith("LPT", StringComparison.OrdinalIgnoreCase)) &&
            (name[3] is >= '1' and <= '9' or '\u00B9' or '\u00B2' or '\u00B3');
    }

    [SuppressMessage("Interoperability", "CA1416:Validate platform compatibility", Justification = "Only invoked by Windows TypeLib services; pure tests inject registrations and file access.")]
    private static List<RegisteredTypeLibPath> ReadRegistrations(Guid id, int major, int minor)
    {
        using var classes = RegistryKey.OpenBaseKey(RegistryHive.ClassesRoot, Environment.Is64BitProcess ? RegistryView.Registry64 : RegistryView.Registry32);
        using var version = classes.OpenSubKey($@"TypeLib\{id:B}\{major:x}.{minor:x}");
        var result = new List<RegisteredTypeLibPath>();
        if (version is null) { return result; }
        foreach (var locale in version.GetSubKeyNames())
        {
            if (!int.TryParse(locale, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var lcid) || lcid < 0) { continue; }
            using var platform = version.OpenSubKey(locale + (Environment.Is64BitProcess ? @"\win64" : @"\win32"));
            if (platform?.GetValue(null) is string path)
            { result.Add(new(id, major, minor, lcid, Environment.ExpandEnvironmentVariables(path))); }
        }
        return result;
    }

    internal static IDisposable AcquireLocalFile(string path)
    {
        if (!OperatingSystem.IsWindows() || new DriveInfo(path[..3]).DriveType != DriveType.Fixed)
        { throw new InvalidOperationException("TypeLib source must be on a fixed local Windows volume"); }
        // Inspect from root downward, so a pre-existing reparse ancestor is
        // refused before touching descendants. Alias/virtual paths fail closed.
        var current = path[..3];
        if ((File.GetAttributes(current) & FileAttributes.ReparsePoint) != 0)
        { throw new InvalidOperationException("TypeLib source root aliases are unsupported"); }
        foreach (var part in path[3..].Split('\\'))
        {
            current = Path.Combine(current, part);
            if ((File.GetAttributes(current) & FileAttributes.ReparsePoint) != 0)
            { throw new InvalidOperationException("TypeLib source reparse aliases are unsupported"); }
        }
        // Hold against ordinary writes/replacement through load and extraction.
        // This is not isolation against same-privilege ancestor/registry races.
        var locked = File.Open(path, FileMode.Open, FileAccess.Read, FileShare.Read);
        try
        {
            if (!string.Equals(FinalFilePath(locked.SafeFileHandle), path, StringComparison.OrdinalIgnoreCase))
            { throw new InvalidOperationException("TypeLib source final path differs from its registered physical path"); }
            return locked;
        }
        catch { locked.Dispose(); throw; }
    }

    [LibraryImport("kernel32.dll", EntryPoint = "GetFinalPathNameByHandleW", SetLastError = true)]
    private static unsafe partial uint GetFinalPath(SafeFileHandle handle, char* buffer, uint length, uint flags);

    private static unsafe string FinalFilePath(SafeFileHandle handle)
    {
        var buffer = new char[32768];
        uint length;
        fixed (char* pointer = buffer) { length = GetFinalPath(handle, pointer, (uint)buffer.Length, 0); }
        if (length == 0 || length >= buffer.Length) { throw new IOException("Could not verify TypeLib source final path"); }
        var path = new string(buffer, 0, (int)length);
        return path.StartsWith(@"\\?\", StringComparison.Ordinal) ? path[4..] : path;
    }
}
