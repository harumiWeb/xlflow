namespace Xlflow.ExcelBridge.Services;

internal sealed class TypeDbDestinationLease : IDisposable
{
    private CommonFileLease? _common;
    private TypeLibPublicationLease? _named;
    internal List<string> Warnings { get; } = [];
    private TypeDbDestinationLease(CommonFileLease common) { _common = common; }

    internal static CommonFileLease Common(string path, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        if (OperatingSystem.IsWindows())
        {
            var full = Path.GetFullPath(path);
            if (full.StartsWith(@"\\?\UNC\", StringComparison.OrdinalIgnoreCase)) { throw new IOException("Unsupported TypeDB UNC alias"); }
            if (full.StartsWith(@"\\?\", StringComparison.Ordinal)) { full = full[4..]; }
            var root = Path.GetPathRoot(full) ?? "";
            if (root.Length != 3 || root[1] != ':' || new DriveInfo(root).DriveType != DriveType.Fixed)
            { throw new IOException("TypeDB common coordination requires a fixed local drive"); }
            return CommonFileLease.AcquirePath(full, "type_db_directory", false, []);
        }
        // Used by pure local file/process controls; never delegate to Windows.
        path = Path.TrimEndingDirectorySeparator(Path.GetFullPath(path));
        for (var part = path; !string.IsNullOrEmpty(part); part = Path.GetDirectoryName(part))
        { if (new DirectoryInfo(part).LinkTarget is not null) { throw new IOException("Unsupported TypeDB symlink alias"); } }
        return CommonFileLease.AcquireAt(Path.Combine(Path.GetDirectoryName(path)!, ".xlflow-typedb-coordination-v1"),
            CommonFileLease.ResourceKey("type_db_directory", path.TrimStart('/')), false);
    }

    internal static TypeDbDestinationLease Acquire(string path, CancellationToken cancellationToken)
    {
        var lease = new TypeDbDestinationLease(Common(path, cancellationToken));
        try { lease._named = TypeLibPublicationLease.Acquire(path, cancellationToken); return lease; }
        catch { lease.Dispose(); throw; }
    }

    public void Dispose()
    {
        try { _named?.Dispose(); }
        catch (Exception ex) when (ex is IOException or InvalidOperationException) { Warnings.Add("publication lease recovery required: " + ex.Message); }
        finally { _named = null; }
        try { _common?.Dispose(); }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or System.Text.Json.JsonException)
        { Warnings.Add("publication common marker retained for offline recovery: " + ex.Message); }
        finally { _common = null; }
    }
}
