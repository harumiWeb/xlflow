using System.Diagnostics.CodeAnalysis;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using System.Text.Json.Serialization;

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
    internal static IReadOnlyList<TypeLibProjectReference> CaptureAttached(string path, object excel, int pid)
    {
        object? workbook = null;
        object? workbooks = null;
        object? project = null;
        object? references = null;
        var result = new List<TypeLibProjectReference>();
        try
        {
            dynamic app = excel;
            app.Visible = false;
            app.DisplayAlerts = false;
            app.EnableEvents = false;
            app.AskToUpdateLinks = false;
            app.AutomationSecurity = 3;
            workbooks = app.Workbooks;
            workbook = ((dynamic)workbooks).Open(path, UpdateLinks: 0, ReadOnly: true, Password: "", WriteResPassword: "", IgnoreReadOnlyRecommended: true, Notify: false, AddToMru: false);
            project = ((dynamic)workbook).VBProject;
            references = ((dynamic)project).References;
            var count = (int)((dynamic)references).Count;
            for (var i = 1; i <= count; i++)
            {
                object reference = ((dynamic)references).Item(i);
                try
                {
                    result.Add(ReadReference(i, property => ReadProperty(reference, property), (source, id, major, minor) => ResolveReferenceSource(source, id, major, minor, RegisteredTypeLibSource.System, ReadSourceIdentity)));
                }
                finally { ExcelBridgeSupport.ReleaseComObject(reference); }
            }
        }
        finally
        {
            ExcelBridgeSupport.ReleaseComObject(references);
            ExcelBridgeSupport.ReleaseComObject(project);
            ExcelBridgeSupport.ReleaseComObject(workbooks);
            if (workbook is not null)
            {
                try { ((dynamic)workbook).Close(false); }
                finally { ExcelBridgeSupport.ReleaseComObject(workbook); }
            }
            try { ((dynamic)excel).Quit(); }
            finally { ExcelBridgeSupport.ReleaseComObject(excel); }
        }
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

    internal sealed record SourceIdentity(Guid LibID, int Major, int Minor, int LCID);

    internal static SourceIdentity AttributeIdentity(TYPELIBATTR attr) =>
        new(attr.guid, unchecked((ushort)attr.wMajorVerNum), unchecked((ushort)attr.wMinorVerNum), attr.lcid);

    internal static (string Path, int LCID) ResolveReferenceSource(string source, string id, int major, int minor,
        RegisteredTypeLibSource sources, Func<string, SourceIdentity> inspect)
    {
        if (source is null) { throw new InvalidOperationException("Reference source path is unavailable"); }
        return sources.Use(source, id, major, minor, null, approved =>
        {
            var actual = inspect(approved.Path);
            if (actual.LibID != approved.LibID || actual.Major != major || actual.Minor != minor || actual.LCID != approved.LCID)
            { throw new InvalidOperationException("Reference and registered source TypeLib identity differ: " + id); }
            return (approved.Path, actual.LCID);
        });
    }

    private static SourceIdentity ReadSourceIdentity(string source)
    {
        LoadTypeLibEx(source, 2, out var library);
        try
        {
            library.GetLibAttr(out var ptr);
            try
            {
                var attr = Marshal.PtrToStructure<TYPELIBATTR>(ptr);
                return AttributeIdentity(attr);
            }
            finally { library.ReleaseTLibAttr(ptr); }
        }
        finally { ExcelBridgeSupport.ReleaseComObject(library); }
    }

    [DllImport("oleaut32.dll", PreserveSig = false, CharSet = CharSet.Unicode)]
    internal static extern void LoadTypeLibEx(string file, int kind, out ITypeLib library);
}
