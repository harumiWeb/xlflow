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
    [property: JsonPropertyName("lcid")] int LCID,
    [property: JsonPropertyName("broken")] bool Broken,
    [property: JsonIgnore] string Path);

[SuppressMessage("Interoperability", "CA1416:Validate platform compatibility", Justification = "Only called by the Windows TypeLib import command.")]
internal static class TypeLibReferenceSnapshot
{
    // The workbook is read without saving, macros disabled. Only the created
    // Excel process is owned; cleanup failure prevents publishing a snapshot.
    internal static IReadOnlyList<TypeLibProjectReference> Capture(string path, out int ownedPid)
    {
        ownedPid = 0;
        path = ExcelBridgeSupport.NormalizePath(path);
        if (!File.Exists(path) || !ExcelBridgeSupport.IsExcelFile(path)) { throw new InvalidOperationException("Reference workbook must be an existing Excel workbook"); }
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
            app.AutomationSecurity = 3;
            workbooks = app.Workbooks;
            workbook = ((dynamic)workbooks).Open(path, 0, true);
            project = ((dynamic)workbook).VBProject;
            references = ((dynamic)project).References;
            var count = (int)((dynamic)references).Count;
            for (var i = 1; i <= count; i++)
            {
                object reference = ((dynamic)references).Item(i);
                try
                {
                    dynamic item = reference;
                    var name = (string)item.Name;
                    var id = (string)item.GUID;
                    var major = (int)item.Major;
                    var minor = (int)item.Minor;
                    var broken = (bool)item.IsBroken;
                    var source = broken ? "" : (string)item.FullPath;
                    var lcid = 0;
                    if (!broken)
                    {
                        var resolved = ResolveSource(ResolveVirtualSource(source, pid), id, major, minor);
                        source = resolved;
                        ITypeLib library;
                        try { LoadTypeLibEx(source, 2 /* REGKIND_NONE */, out library); }
                        catch (COMException ex) { throw new InvalidOperationException($"Reference {name} ({id} {major}.{minor}) source {source}: {ex.Message}", ex); }
                        try
                        {
                            library.GetLibAttr(out var ptr);
                            try
                            {
                                var attr = Marshal.PtrToStructure<TYPELIBATTR>(ptr);
                                if (attr.guid != Guid.Parse(id) || attr.wMajorVerNum != major || attr.wMinorVerNum != minor)
                                { throw new InvalidOperationException("Reference and source TypeLib identity differ: " + name); }
                                lcid = attr.lcid;
                            }
                            finally { library.ReleaseTLibAttr(ptr); }
                        }
                        finally { ExcelBridgeSupport.ReleaseComObject(library); }
                    }
                    result.Add(new(name, id, major, minor, lcid, broken, source));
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
