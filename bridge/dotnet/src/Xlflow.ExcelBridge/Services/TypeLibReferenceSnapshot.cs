using System.Diagnostics;
using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using System.Text.Json.Serialization;
using Microsoft.Win32;

namespace Xlflow.ExcelBridge.Services;

internal sealed record TypeLibProjectReference(
    [property: JsonPropertyName("name")] string Name,
    [property: JsonPropertyName("libid")] string LibID,
    [property: JsonPropertyName("major")] int Major,
    [property: JsonPropertyName("minor")] int Minor,
    [property: JsonPropertyName("lcid")] int? LCID,
    [property: JsonPropertyName("broken")] bool Broken,
    [property: JsonIgnore] string Path,
    [property: JsonPropertyName("source_unavailable")] bool SourceUnavailable = false,
    [property: JsonPropertyName("source_error")] string? SourceError = null)
{
    [JsonIgnore] internal bool CanImport => !Broken && !SourceUnavailable && LCID.HasValue && Path.Length > 0;
}

[SuppressMessage("Interoperability", "CA1416:Validate platform compatibility", Justification = "Only called by the Windows TypeLib import command.")]
internal static class TypeLibReferenceSnapshot
{
    // The workbook is read without saving, macros disabled. Only the created
    // Excel process is owned; cleanup failure prevents publishing a snapshot.
    internal static IReadOnlyList<TypeLibProjectReference> Capture(string path, out int ownedPid, out string inspectedSHA256)
    {
        ownedPid = 0;
        path = ExcelBridgeSupport.NormalizePath(path);
        using var input = ReferenceWorkbookInput.Prepare(path);
        inspectedSHA256 = input.SHA256;
        object? excel = null;
        object? workbook = null;
        object? workbooks = null;
        object? project = null;
        object? references = null;
        var pid = 0;
        var cleanupConfirmed = false;
        var result = new List<TypeLibProjectReference>();
        try
        {
            var excelType = Type.GetTypeFromProgID("Excel.Application") ?? throw new InvalidOperationException("Excel is not registered");
            excel = Activator.CreateInstance(excelType) ?? throw new InvalidOperationException("Cannot create Excel");
            pid = ExcelBridgeSupport.GetExcelProcessId(excel);
            ownedPid = pid;
            if (pid <= 0) { throw new InvalidOperationException("Cannot identify owned Excel process"); }
            dynamic app = excel;
            app.Visible = false;
            app.DisplayAlerts = false;
            app.EnableEvents = false;
            app.AskToUpdateLinks = false;
            app.AutomationSecurity = 3;
            workbooks = app.Workbooks;
            workbook = ((dynamic)workbooks).Open(input.Path, UpdateLinks: 0, ReadOnly: true, Password: "", WriteResPassword: "", IgnoreReadOnlyRecommended: true, Notify: false, AddToMru: false);
            project = ((dynamic)workbook).VBProject;
            references = ((dynamic)project).References;
            var count = (int)((dynamic)references).Count;
            for (var i = 1; i <= count; i++)
            {
                object reference = ((dynamic)references).Item(i);
                try
                {
                    result.Add(ReadReference(i, property => ReadProperty(reference, property), (source, id, major, minor) => ResolveReferenceSource(source, id, major, minor, pid)));
                }
                finally { ExcelBridgeSupport.ReleaseComObject(reference); }
            }
        }
        finally
        {
            ExcelBridgeSupport.ReleaseComObject(references);
            ExcelBridgeSupport.ReleaseComObject(project);
            ExcelBridgeSupport.ReleaseComObject(workbooks);
            cleanupConfirmed = excel is not null && ExcelBridgeSupport.CloseWorkbookAndQuitApplicationAndConfirmExit(workbook, excel, pid);
        }
        if (!cleanupConfirmed) { throw new InvalidOperationException("Reference snapshot Excel cleanup was not confirmed"); }
        return result;
    }

    private static object ReadProperty(dynamic item, string name) => name switch
    {
        "IsBroken" => item.IsBroken,
        "Name" => item.Name,
        "GUID" => item.GUID,
        "Major" => item.Major,
        "Minor" => item.Minor,
        "FullPath" => item.FullPath,
        _ => throw new ArgumentException("Unknown reference property", nameof(name)),
    };

    internal static TypeLibProjectReference ReadReference(int priority, Func<string, object> read, Func<string, string, int, int, (string Path, int LCID)> resolve)
    {
        if ((bool)read("IsBroken")) { return new($"BrokenReference{priority}", "", 0, 0, 0, true, ""); }
        var name = (string)read("Name");
        var id = (string)read("GUID");
        var major = (int)read("Major");
        var minor = (int)read("Minor");
        try
        {
            var result = resolve((string)read("FullPath"), id, major, minor);
            return new(name, id, major, minor, result.LCID, false, result.Path);
        }
        catch (Exception ex) when (ex is COMException or IOException or UnauthorizedAccessException or InvalidOperationException)
        { return new(name, id, major, minor, null, false, "", true, ex.Message); }
    }

    private static (string Path, int LCID) ResolveReferenceSource(string source, string id, int major, int minor, int pid)
    {
        source = ResolveSource(ResolveVirtualSource(source, pid), id, major, minor);
        LoadTypeLibEx(source, 2, out var library);
        try
        {
            library.GetLibAttr(out var ptr);
            try
            {
                var attr = Marshal.PtrToStructure<TYPELIBATTR>(ptr);
                if (attr.guid != Guid.Parse(id) || attr.wMajorVerNum != major || attr.wMinorVerNum != minor)
                { throw new InvalidOperationException("Reference and source TypeLib identity differ: " + id); }
                return (source, attr.lcid);
            }
            finally { library.ReleaseTLibAttr(ptr); }
        }
        finally { ExcelBridgeSupport.ReleaseComObject(library); }
    }

    // VBIDE FullPath can omit the resource suffix (notably VBE7.DLL\3).
    // Use only the exact identity/version's registration whose physical file
    // matches FullPath; never replace the reference with a newer registration.
    private static string ResolveSource(string source, string id, int major, int minor)
    {
        using var version = Registry.ClassesRoot.OpenSubKey($@"TypeLib\{id}\{major:x}.{minor:x}");
        if (version is null) { return source; }
        foreach (var locale in version.GetSubKeyNames().Order(StringComparer.Ordinal))
        {
            if (!int.TryParse(locale, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out _)) { continue; }
            using var platform = version.OpenSubKey(locale + (Environment.Is64BitProcess ? @"\win64" : @"\win32"));
            if (platform?.GetValue(null) is not string registered) { continue; }
            registered = Environment.ExpandEnvironmentVariables(registered);
            if (string.Equals(registered, source, StringComparison.OrdinalIgnoreCase)) { return registered; }
            if (registered.StartsWith(source + "\\", StringComparison.OrdinalIgnoreCase) &&
                int.TryParse(registered[(source.Length + 1)..], NumberStyles.None, CultureInfo.InvariantCulture, out _))
            { return registered; }
        }
        return source;
    }

    private static string ResolveVirtualSource(string source, int pid)
    {
        if (File.Exists(source)) { return source; }
        using var process = Process.GetProcessById(pid);
        var excelFile = process.MainModule?.FileName;
        var root = Path.GetDirectoryName(Path.GetDirectoryName(excelFile));
        var common = Environment.GetFolderPath(Environment.SpecialFolder.CommonProgramFiles);
        if (root is null) { return source; }
        string candidate;
        if (source.StartsWith(common + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase))
        {
            candidate = Path.Combine(root, "vfs", Environment.Is64BitProcess ? "ProgramFilesCommonX64" : "ProgramFilesCommonX86", Path.GetRelativePath(common, source));
        }
        else
        {
            var system = Environment.GetFolderPath(Environment.SpecialFolder.System);
            if (!source.StartsWith(system + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase)) { return source; }
            candidate = Path.Combine(root, "vfs", Environment.Is64BitProcess ? "System" : "SystemX86", Path.GetRelativePath(system, source));
        }
        // This is a physical path locator only. TLIBATTR must still match the
        // original reference GUID/version exactly before any data is trusted.
        return File.Exists(candidate) ? candidate : source;
    }

    [DllImport("oleaut32.dll", PreserveSig = false, CharSet = CharSet.Unicode)]
    internal static extern void LoadTypeLibEx(string file, int kind, out ITypeLib library);
}
