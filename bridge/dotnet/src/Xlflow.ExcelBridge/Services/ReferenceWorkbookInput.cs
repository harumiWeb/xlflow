using System.Buffers.Binary;
using System.IO.Compression;
using System.Security.Cryptography;
using System.Xml;
using System.Xml.Linq;

namespace Xlflow.ExcelBridge.Services;

// Bounded input for optional reference capture, not a general workbook reader.
// Validate and open the same locked, privately owned copy; the caller's path
// cannot be replaced between inspection and Excel.Open. No package is extracted.
internal sealed class ReferenceWorkbookInput : IDisposable
{
    private readonly string _directory;
    private readonly FileStream _locked;
    private bool _retain;
    internal string Path { get; }
    internal string SHA256 { get; }

    private ReferenceWorkbookInput(string directory, string path, FileStream locked)
    {
        _directory = directory;
        Path = path;
        _locked = locked;
        SHA256 = Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(locked)).ToLowerInvariant();
        locked.Position = 0;
    }

    internal static ReferenceWorkbookInput Prepare(string source, Action<string>? deleteDirectory = null)
    {
        var extension = System.IO.Path.GetExtension(source).ToLowerInvariant();
        if (extension is not (".xlsx" or ".xlsm")) { throw new InvalidOperationException("Reference capture requires inspected unencrypted xlsx/xlsm; legacy/binary/template formats are unsupported"); }
        var directory = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "xlflow-reference-input-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        var path = System.IO.Path.Combine(directory, "reference" + extension);
        FileStream? locked = null;
        try
        {
            using (var input = File.Open(source, FileMode.Open, FileAccess.Read, FileShare.Read))
            using (var output = File.Create(path))
            {
                if (input.Length > 256L * 1024 * 1024) { throw new InvalidOperationException("Reference capture input exceeds inspection limits"); }
                input.CopyTo(output);
            }
            locked = File.Open(path, FileMode.Open, FileAccess.Read, FileShare.Read);
            Validate(locked);
            locked.Position = 0;
            return new ReferenceWorkbookInput(directory, path, locked);
        }
        catch (Exception primaryFailure)
        {
            locked?.Dispose();
            try
            {
                if (deleteDirectory is null) { Directory.Delete(directory, true); }
                else { deleteDirectory(directory); }
            }
            catch (Exception cleanupFailure) when (cleanupFailure is IOException or UnauthorizedAccessException)
            { throw new InvalidOperationException(primaryFailure.Message + "; inspected copy remains at " + path + ": " + cleanupFailure.Message, primaryFailure); }
            throw;
        }
    }

    internal static void Validate(Stream stream)
    {
        ValidateDirectory(stream);
        using var package = new ZipArchive(stream, ZipArchiveMode.Read, leaveOpen: true);
        if (package.Entries.Count > 10000 || package.Entries.Sum(entry => entry.Length) > 256L * 1024 * 1024)
        { throw new InvalidOperationException("Reference capture package exceeds inspection limits"); }
        var entries = new Dictionary<string, ZipArchiveEntry>(StringComparer.OrdinalIgnoreCase);
        foreach (var entry in package.Entries)
        {
            if (entry.FullName.EndsWith('/')) { continue; }
            if (entry.FullName.Contains('\\') || entry.FullName.StartsWith('/') || entry.FullName.Split('/').Any(part => part is ".." or ".") || !entries.TryAdd(entry.FullName, entry))
            { throw new InvalidOperationException("Reference capture package has ambiguous part names"); }
        }
        foreach (var required in new[] { "[Content_Types].xml", "_rels/.rels", "xl/workbook.xml", "xl/_rels/workbook.xml.rels" })
        { if (!entries.ContainsKey(required)) { throw new InvalidOperationException("Reference capture requires an unencrypted OOXML workbook: missing " + required); } }
        var types = ReadXML(entries["[Content_Types].xml"]);
        XNamespace ct = "http://schemas.openxmlformats.org/package/2006/content-types";
        if (types.Root?.Name != ct + "Types") { throw new InvalidOperationException("Invalid package content types"); }
        var defaults = types.Root.Elements(ct + "Default").ToDictionary(e => (string?)e.Attribute("Extension") ?? "", e => (string?)e.Attribute("ContentType") ?? "", StringComparer.OrdinalIgnoreCase);
        var overrides = types.Root.Elements(ct + "Override").ToDictionary(e => ((string?)e.Attribute("PartName") ?? "").TrimStart('/'), e => (string?)e.Attribute("ContentType") ?? "", StringComparer.OrdinalIgnoreCase);
        foreach (var contentType in defaults.Values.Concat(overrides.Values))
        { if (!AllowedContentTypes.Contains(contentType)) { throw new InvalidOperationException("Unsupported reference capture content type (XLM/active/external content is not permitted): " + contentType); } }
        foreach (var entry in entries.Values)
        {
            if (entry.FullName == "[Content_Types].xml") { continue; }
            if (!overrides.TryGetValue(entry.FullName, out var contentType) && !defaults.TryGetValue(System.IO.Path.GetExtension(entry.FullName).TrimStart('.'), out contentType))
            { throw new InvalidOperationException("Unclassified reference capture part: " + entry.FullName); }
            var relationships = entry.FullName.EndsWith(".rels", StringComparison.OrdinalIgnoreCase);
            var workbook = entry.FullName.Equals("xl/workbook.xml", StringComparison.OrdinalIgnoreCase);
            if (!relationships && !workbook && contentType == "application/vnd.ms-office.vbaProject") { continue; } // ForceDisable applies to VBA, not XLM.
            if (!relationships && !workbook && contentType is "image/png" or "image/jpeg") { continue; }
            var document = ReadXML(entry);
            foreach (var element in document.Descendants())
            {
                var name = element.Name.LocalName;
                if (name.Contains("macro", StringComparison.OrdinalIgnoreCase) || name is "definedNames" or "definedName" or "externalReferences" or "externalReference" or "connections" or "connection" or "f" || name.Contains("formula", StringComparison.OrdinalIgnoreCase))
                { throw new InvalidOperationException("Reference capture rejects XLM, defined names, formulas and external connections before opening Excel"); }
            }
            if (relationships)
            {
                XNamespace rel = "http://schemas.openxmlformats.org/package/2006/relationships";
                if (document.Root?.Name != rel + "Relationships") { throw new InvalidOperationException("Invalid package relationships"); }
                if (entry.FullName.Equals("_rels/.rels", StringComparison.OrdinalIgnoreCase))
                {
                    var workbooks = document.Root.Elements(rel + "Relationship").Where(e => (string?)e.Attribute("Type") == "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument").ToArray();
                    if (workbooks.Length != 1 || !ResolveTarget(entry.FullName, (string?)workbooks[0].Attribute("Target") ?? "").Equals("xl/workbook.xml", StringComparison.OrdinalIgnoreCase))
                    { throw new InvalidOperationException("Reference capture root must select the inspected xl/workbook.xml"); }
                }
                foreach (var relationship in document.Root.Elements(rel + "Relationship"))
                {
                    if ((string?)relationship.Attribute("TargetMode") is string mode && !string.Equals(mode, "Internal", StringComparison.OrdinalIgnoreCase) || !AllowedRelationships.Contains((string?)relationship.Attribute("Type") ?? ""))
                    { throw new InvalidOperationException("Reference capture rejects external or unsupported relationships"); }
                    var target = ResolveTarget(entry.FullName, (string?)relationship.Attribute("Target") ?? "");
                    if (!entries.ContainsKey(target)) { throw new InvalidOperationException("Reference capture relationship target is missing"); }
                    if ((string?)relationship.Attribute("Type") == "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet")
                    {
                        if (!overrides.TryGetValue(target, out var targetType)) { defaults.TryGetValue(System.IO.Path.GetExtension(target).TrimStart('.'), out targetType); }
                        if (targetType is "image/png" or "image/jpeg" or "application/vnd.ms-office.vbaProject")
                        { throw new InvalidOperationException("Reference capture worksheet targets must undergo XML body inspection"); }
                    }
                }
            }
        }
        XNamespace spreadsheet = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        if (ReadXML(entries["xl/workbook.xml"]).Root?.Name != spreadsheet + "workbook") { throw new InvalidOperationException("Invalid reference capture workbook root"); }
    }

    // The parent owns deletion of this copy. The worker independently inspects
    // and locks those same bytes, without creating an untracked second copy.
    internal static FileStream InspectPrepared(string path)
    {
        var stream = File.Open(path, FileMode.Open, FileAccess.Read, FileShare.Read);
        try { Validate(stream); stream.Position = 0; return stream; }
        catch { stream.Dispose(); throw; }
    }

    // ZipArchive materializes its entire central directory on first Entries
    // access. Bound and count it with fixed storage before allowing that read.
    // ZIP64 and split archives are outside this optional capture input contract.
    private static void ValidateDirectory(Stream stream)
    {
        if (!stream.CanSeek || stream.Length > 256L * 1024 * 1024) { throw new InvalidOperationException("Reference capture package exceeds inspection limits"); }
        var tail = new byte[(int)Math.Min(stream.Length, 65557)];
        stream.Position = stream.Length - tail.Length;
        stream.ReadExactly(tail);
        var endRecords = 0;
        for (var i = tail.Length - 22; i >= 0; i--)
        {
            var candidate = tail.AsSpan(i);
            // .NET also considers non-EOF-aligned signatures. Reject ambiguity
            // before Entries can select a directory different from preflight.
            if (BinaryPrimitives.ReadUInt32LittleEndian(candidate) == 0x06054b50 && ++endRecords > 1)
            { throw new InvalidDataException("Ambiguous ZIP end records"); }
        }
        for (var i = tail.Length - 22; i >= 0; i--)
        {
            var end = tail.AsSpan(i);
            if (BinaryPrimitives.ReadUInt32LittleEndian(end) != 0x06054b50 || i + 22 + BinaryPrimitives.ReadUInt16LittleEndian(end[20..]) != tail.Length) { continue; }
            var count = BinaryPrimitives.ReadUInt16LittleEndian(end[10..]);
            var size = BinaryPrimitives.ReadUInt32LittleEndian(end[12..]);
            var offset = BinaryPrimitives.ReadUInt32LittleEndian(end[16..]);
            var directoryEnd = stream.Length - tail.Length + i;
            if (count > 10000 || BinaryPrimitives.ReadUInt32LittleEndian(end[4..]) != 0 ||
                BinaryPrimitives.ReadUInt16LittleEndian(end[8..]) != count || (long)offset + size != directoryEnd)
            { throw new InvalidOperationException("Reference capture package exceeds inspection limits or uses unsupported ZIP layout"); }
            stream.Position = offset;
            Span<byte> header = stackalloc byte[46];
            for (var entry = 0; entry < count; entry++)
            {
                if (stream.Position + header.Length > directoryEnd) { throw new InvalidDataException("Truncated ZIP central directory"); }
                stream.ReadExactly(header);
                if (BinaryPrimitives.ReadUInt16LittleEndian(header[10..]) == 0 && BinaryPrimitives.ReadUInt32LittleEndian(header[20..]) != BinaryPrimitives.ReadUInt32LittleEndian(header[24..]))
                { throw new InvalidOperationException("Stored ZIP entry compressed and uncompressed sizes differ"); }
                if (BinaryPrimitives.ReadUInt32LittleEndian(header) != 0x02014b50 ||
                    BinaryPrimitives.ReadUInt32LittleEndian(header[20..]) == uint.MaxValue ||
                    BinaryPrimitives.ReadUInt32LittleEndian(header[24..]) == uint.MaxValue ||
                    BinaryPrimitives.ReadUInt32LittleEndian(header[42..]) == uint.MaxValue ||
                    BinaryPrimitives.ReadUInt16LittleEndian(header[34..]) != 0)
                { throw new InvalidDataException("Invalid or unsupported ZIP central directory"); }
                stream.Position += BinaryPrimitives.ReadUInt16LittleEndian(header[28..]) + BinaryPrimitives.ReadUInt16LittleEndian(header[30..]) + BinaryPrimitives.ReadUInt16LittleEndian(header[32..]);
                if (stream.Position > directoryEnd) { throw new InvalidDataException("Truncated ZIP central directory entry"); }
            }
            if (stream.Position != directoryEnd) { throw new InvalidDataException("ZIP central directory count does not match its bytes"); }
            stream.Position = 0;
            return;
        }
        throw new InvalidDataException("Missing supported ZIP end record");
    }

    private static string ResolveTarget(string relationshipPart, string target)
    {
        if (target.Length == 0 || target.Contains('\\') || target.Contains(':') || target.Contains('#') || target.StartsWith("//", StringComparison.Ordinal)) { throw new InvalidOperationException("Unsupported capture relationship target"); }
        var relative = relationshipPart.LastIndexOf("/_rels/", StringComparison.Ordinal);
        var parts = new List<string>();
        var basePath = relative >= 0 && !target.StartsWith('/') ? relationshipPart[..relative] + "/" : "";
        foreach (var part in (basePath + target.TrimStart('/')).Split('/'))
        {
            if (part is "" or ".") { continue; }
            if (part == "..") { if (parts.Count == 0) { throw new InvalidOperationException("Relationship leaves the package"); } parts.RemoveAt(parts.Count - 1); }
            else { parts.Add(part); }
        }
        return string.Join('/', parts);
    }

    private static XDocument ReadXML(ZipArchiveEntry entry)
    {
        if (entry.Length > 32L * 1024 * 1024) { throw new InvalidOperationException("Reference capture XML exceeds inspection limits"); }
        using var body = entry.Open();
        using var reader = XmlReader.Create(body, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, MaxCharactersInDocument = 32L * 1024 * 1024 });
        return XDocument.Load(reader);
    }

    private static readonly HashSet<string> AllowedContentTypes = new(StringComparer.Ordinal)
    {
        "application/xml", "application/vnd.openxmlformats-package.relationships+xml", "application/vnd.openxmlformats-package.core-properties+xml",
        "application/vnd.openxmlformats-officedocument.extended-properties+xml", "application/vnd.openxmlformats-officedocument.custom-properties+xml",
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml", "application/vnd.ms-excel.sheet.macroEnabled.main+xml",
        "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml",
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml", "application/vnd.openxmlformats-officedocument.theme+xml",
        "application/vnd.openxmlformats-officedocument.drawing+xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml",
        "application/vnd.ms-office.vbaProject", "image/png", "image/jpeg",
    };
    private static readonly HashSet<string> AllowedRelationships = new(StringComparer.Ordinal)
    {
        "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties",
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument",
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties",
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties",
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet",
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles",
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings",
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme",
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing",
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments",
        "http://schemas.microsoft.com/office/2006/relationships/vbaProject",
    };

    public void Dispose()
    {
        _locked.Dispose();
        if (!_retain) { Directory.Delete(_directory, true); }
    }

    internal void RetainForRecovery() => _retain = true;
}
