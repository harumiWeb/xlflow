using System.Buffers.Binary;
using System.IO.Compression;
using System.Text;
using Xlflow.ExcelBridge.Services;
using Xlflow.ExcelBridge.Workers;

namespace Xlflow.ExcelBridge.Tests;

public sealed class ReferenceWorkbookInputTests
{
    [Theory]
    [InlineData("image/png")]
    [InlineData("image/jpeg")]
    [InlineData("application/vnd.ms-office.vbaProject")]
    public void OpaqueWorkbookTypeCannotHideDefinedNames(string contentType)
    {
        using var output = new MemoryStream();
        using (var input = new ZipArchive(new MemoryStream(Package("names")), ZipArchiveMode.Read))
        using (var rewritten = new ZipArchive(output, ZipArchiveMode.Create, true))
        {
            foreach (var entry in input.Entries)
            {
                if (entry.FullName == "[Content_Types].xml")
                {
                    using var reader = new StreamReader(entry.Open());
                    Write(rewritten, entry.FullName, reader.ReadToEnd().Replace("</Types>", "<Override PartName='/xl/workbook.xml' ContentType='" + contentType + "'/></Types>", StringComparison.Ordinal));
                }
                else { using var source = entry.Open(); using var target = rewritten.CreateEntry(entry.FullName).Open(); source.CopyTo(target); }
            }
        }
        output.Position = 0;
        var failure = Assert.Throws<InvalidOperationException>(() => ReferenceWorkbookInput.Validate(output));
        Assert.Contains("defined names", failure.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Theory]
    [InlineData("image/png")]
    [InlineData("image/jpeg")]
    [InlineData("application/vnd.ms-office.vbaProject")]
    public void WorksheetRelationshipCannotHideItsBodyBehindOpaqueContentType(string contentType)
    {
        using var bytes = new MemoryStream(Package(contentType));
        var failure = Assert.Throws<InvalidOperationException>(() => ReferenceWorkbookInput.Validate(bytes));
        Assert.Contains("worksheet", failure.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void OrdinaryBinaryImageAndVbaPartsRemainOpaque()
    {
        using var bytes = new MemoryStream(Package("binary-assets"));
        ReferenceWorkbookInput.Validate(bytes);
    }

    [Fact]
    public void OrdinaryZipCommentRetainsTheBoundedDirectory()
    {
        var original = Package("");
        var comment = Encoding.UTF8.GetBytes("ordinary ZIP comment");
        var bytes = new byte[original.Length + comment.Length];
        original.CopyTo(bytes, 0); comment.CopyTo(bytes, original.Length);
        BinaryPrimitives.WriteUInt16LittleEndian(bytes.AsSpan(original.Length - 2), (ushort)comment.Length);
        using var stream = new MemoryStream(bytes);
        ReferenceWorkbookInput.Validate(stream);
    }
    [Fact]
    public void NonAlignedEndRecordIsRejectedBeforeArchiveSelectsAnotherDirectory()
    {
        var original = Package("");
        var bytes = new byte[original.Length + 23];
        original.CopyTo(bytes, 0);
        BinaryPrimitives.WriteUInt16LittleEndian(bytes.AsSpan((int)original.Length - 2), 23);
        var fake = bytes.AsSpan((int)original.Length, 22);
        BinaryPrimitives.WriteUInt32LittleEndian(fake, 0x06054b50);
        BinaryPrimitives.WriteUInt32LittleEndian(fake[16..], (uint)original.Length);
        using (var direct = new ZipArchive(new MemoryStream(bytes), ZipArchiveMode.Read))
        { Assert.Empty(direct.Entries); } // .NET selects the non-EOF-aligned record
        using var inspected = new MemoryStream(bytes);
        var failure = Assert.Throws<InvalidDataException>(() => ReferenceWorkbookInput.Validate(inspected));
        Assert.Contains("Ambiguous ZIP end records", failure.Message);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void CancellationDuringInspectedCopyDisposalPreservesPrimaryFailure(bool primaryFailure)
    {
        var source = System.IO.Path.Combine(System.IO.Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
        using var cancel = new CancellationTokenSource();
        try
        {
            File.WriteAllBytes(source, Package(""));
            var input = ReferenceWorkbookInput.Prepare(source);
            var failure = Assert.Throws<ReferenceCaptureException>(() => ReferenceCaptureSupervisor.CapturePrepared(input,
                _ => primaryFailure ? throw new ReferenceCaptureException("type_db_capture_timeout", "original timeout", true) : new ReferenceCaptureResult([], 0, false), cancel.Cancel, cancel.Token));
            Assert.Equal(primaryFailure ? "type_db_capture_timeout" : "type_db_capture_canceled", failure.Code);
            Assert.True(failure.CleanupConfirmed);
            Assert.False(Directory.Exists(System.IO.Path.GetDirectoryName(input.Path)));
        }
        finally { File.Delete(source); }
    }
    [Theory]
    [InlineData(".xls")]
    [InlineData(".xlsb")]
    [InlineData(".xlam")]
    public void UnsupportedFormatsAreRejectedWithoutOpeningExcel(string extension)
    {
        var source = System.IO.Path.Combine(System.IO.Path.GetTempPath(), Guid.NewGuid() + extension);
        try { File.WriteAllBytes(source, [0xD0, 0xCF, 0x11, 0xE0]); Assert.Throws<InvalidOperationException>(() => ReferenceWorkbookInput.Prepare(source)); }
        finally { File.Delete(source); }
    }

    [Theory]
    [InlineData("encrypted", typeof(InvalidDataException), "ZIP")]
    [InlineData("xlm", typeof(InvalidOperationException), "XLM")]
    [InlineData("names", typeof(InvalidOperationException), "defined names")]
    [InlineData("formula", typeof(InvalidOperationException), "formulas")]
    [InlineData("external", typeof(InvalidOperationException), "external")]
    [InlineData("connection", typeof(InvalidOperationException), "connections")]
    [InlineData("dtd", typeof(System.Xml.XmlException), "DTD")]
    [InlineData("duplicate", typeof(InvalidOperationException), "ambiguous part names")]
    [InlineData("opaque-rels", typeof(InvalidOperationException), "external")]
    public void UnsafePackageContentIsRejectedWithoutOpeningExcel(string kind, Type expected, string reason)
    {
        var source = System.IO.Path.Combine(System.IO.Path.GetTempPath(), Guid.NewGuid() + ".xlsm");
        try
        {
            if (kind == "encrypted") { File.WriteAllBytes(source, [0xD0, 0xCF, 0x11, 0xE0]); }
            else { File.WriteAllBytes(source, Package(kind)); }
            var failure = Record.Exception(() => { using var rejected = ReferenceWorkbookInput.Prepare(source); });
            Assert.IsType(expected, failure);
            Assert.Contains(reason, failure!.Message, StringComparison.OrdinalIgnoreCase);
        }
        finally { File.Delete(source); }
    }

    [Theory]
    [InlineData(".xlsx")]
    [InlineData(".xlsm")]
    public void AcceptedExtensionsReachPackageInspection(string extension)
    {
        var source = System.IO.Path.Combine(System.IO.Path.GetTempPath(), Guid.NewGuid() + extension);
        try { File.WriteAllBytes(source, Package("")); using var inspected = ReferenceWorkbookInput.Prepare(source); Assert.True(File.Exists(inspected.Path)); }
        finally { File.Delete(source); }
    }

    [Fact]
    public void CopyDeletionDoesNotReplaceCaptureFailureAndReportsResidualPath()
    {
        if (!OperatingSystem.IsWindows()) { return; } // Windows deny-delete handle control.
        var source = System.IO.Path.Combine(System.IO.Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
        string? owned = null;
        try
        {
            File.WriteAllBytes(source, Package(""));
            var input = ReferenceWorkbookInput.Prepare(source);
            owned = input.Path;
            using (var blocker = File.Open(owned, FileMode.Open, FileAccess.Read, FileShare.Read))
            {
                var failure = Assert.Throws<ReferenceCaptureException>(() => ReferenceCaptureSupervisor.DisposeInput(input,
                    new ReferenceCaptureException("type_db_capture_timeout", "original timeout", true)));
                Assert.Equal("type_db_capture_timeout", failure.Code);
                Assert.True(failure.CleanupConfirmed);
                Assert.Contains("original timeout", failure.Message);
                Assert.Contains(owned, failure.Message);
            }
        }
        finally { File.Delete(source); if (owned is not null) { Directory.Delete(System.IO.Path.GetDirectoryName(owned)!, true); } }
    }

    [Fact]
    public void PreflightCleanupPreservesRejectionAndResidualPath()
    {
        var source = System.IO.Path.Combine(System.IO.Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
        string? residual = null;
        try
        {
            File.WriteAllText(source, "invalid package");
            var primary = Assert.Throws<InvalidDataException>(() => ReferenceWorkbookInput.Prepare(source));
            var failure = Assert.Throws<InvalidOperationException>(() => ReferenceWorkbookInput.Prepare(source,
                directory => { residual = directory; throw new IOException("controlled delete failure"); }));
            Assert.Contains(primary.Message, failure.Message);
            Assert.Contains(residual!, failure.Message);
            Assert.Contains("controlled delete failure", failure.Message);
            Assert.IsType<InvalidDataException>(failure.InnerException);
        }
        finally { File.Delete(source); if (residual is not null) { Directory.Delete(residual, true); } }
    }

    [Fact]
    public void WorkerIndependentlyInspectsAndLocksParentOwnedCopy()
    {
        var source = System.IO.Path.Combine(System.IO.Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
        var bytes = Package("");
        try
        {
            File.WriteAllBytes(source, bytes);
            using var prepared = ReferenceWorkbookInput.Prepare(source);
            using (var inspected = ReferenceWorkbookInput.InspectPrepared(prepared.Path))
            {
                Assert.Equal(0, inspected.Position);
                Assert.Equal(bytes, File.ReadAllBytes(prepared.Path));
                if (OperatingSystem.IsWindows()) { Assert.Throws<IOException>(() => File.Open(prepared.Path, FileMode.Open, FileAccess.Write).Dispose()); }
            }
            Assert.True(File.Exists(prepared.Path)); // Only the parent owns deletion.
            File.WriteAllText(source, "not an inspected workbook");
            Assert.Throws<InvalidDataException>(() => ReferenceWorkbookInput.InspectPrepared(source));
        }
        finally { File.Delete(source); }
    }

    [Fact]
    public void WorkerLockDoesNotDependOnAParentPrepareHandle()
    {
        var source = System.IO.Path.Combine(System.IO.Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
        try
        {
            File.WriteAllBytes(source, Package(""));
            using (var inspected = ReferenceWorkbookInput.InspectPrepared(source))
            {
                Assert.Equal(0, inspected.Position);
                if (OperatingSystem.IsWindows()) { Assert.Throws<IOException>(() => File.Open(source, FileMode.Open, FileAccess.Write).Dispose()); }
            }
            using var writable = File.Open(source, FileMode.Open, FileAccess.Write);
        }
        finally { File.Delete(source); }
    }

    [Fact]
    public void AmbiguousEndRecordsAreRejectedBeforeDirectorySelection()
    {
        var original = Package("");
        var bytes = new byte[original.Length + 22];
        original.CopyTo(bytes, 0);
        BinaryPrimitives.WriteUInt16LittleEndian(bytes.AsSpan(original.Length - 2), 22);
        BinaryPrimitives.WriteUInt32LittleEndian(bytes.AsSpan(original.Length), 0x06054b50);
        BinaryPrimitives.WriteUInt32LittleEndian(bytes.AsSpan(original.Length + 16), (uint)original.Length);
        using var stream = new MemoryStream(bytes);
        var failure = Assert.Throws<InvalidDataException>(() => ReferenceWorkbookInput.Validate(stream));
        Assert.Contains("Ambiguous ZIP end records", failure.Message);
    }

    [Fact]
    public void EntryBudgetIsCheckedBeforeAllocatingZipEntries()
    {
        using var bytes = new MemoryStream();
        using (var zip = new ZipArchive(bytes, ZipArchiveMode.Create, true))
        { for (var i = 0; i < 10001; i++) { zip.CreateEntry(i.ToString(System.Globalization.CultureInfo.InvariantCulture)); } }
        bytes.Position = 0;
        var allocated = GC.GetAllocatedBytesForCurrentThread();
        Assert.Throws<InvalidOperationException>(() => ReferenceWorkbookInput.Validate(bytes));
        allocated = GC.GetAllocatedBytesForCurrentThread() - allocated;
        Assert.True(allocated < 1024 * 1024, $"Rejected directory allocated {allocated} bytes");
    }

    [Fact]
    public void CaptureOpensTheInspectedOwnedBytesInsteadOfAReplaceableSourcePath()
    {
        var source = System.IO.Path.Combine(System.IO.Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
        var bytes = Package("");
        string owned;
        try
        {
            File.WriteAllBytes(source, bytes);
            using (var input = ReferenceWorkbookInput.Prepare(source))
            {
                owned = input.Path;
                Assert.NotEqual(source, owned);
                File.WriteAllText(source, "replaced after inspection");
                Assert.Equal(bytes, File.ReadAllBytes(owned));
                Assert.Equal(Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(bytes)).ToLowerInvariant(), input.SHA256);
                if (OperatingSystem.IsWindows())
                {
                    Assert.Throws<IOException>(() => File.Open(owned, FileMode.Open, FileAccess.Write).Dispose());
                    Assert.Throws<IOException>(() => File.Delete(owned));
                }
            }
            Assert.False(File.Exists(owned));
        }
        finally { File.Delete(source); }
    }

    private static byte[] Package(string kind)
    {
        using var bytes = new MemoryStream();
        using (var zip = new ZipArchive(bytes, ZipArchiveMode.Create, true))
        {
            Write(zip, "[Content_Types].xml", """
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                  <Default Extension="xml" ContentType="application/xml"/>
                </Types>
                """.Replace("application/vnd.openxmlformats-package.relationships+xml", kind == "opaque-rels" ? "image/png" : "application/vnd.openxmlformats-package.relationships+xml", StringComparison.Ordinal)
                .Replace("</Types>", (kind is "image/png" or "image/jpeg" or "application/vnd.ms-office.vbaProject" ? "<Override PartName='/xl/worksheets/sheet1.xml' ContentType='" + kind + "'/>" : "") +
                    (kind == "binary-assets" ? "<Default Extension='png' ContentType='image/png'/><Default Extension='bin' ContentType='application/vnd.ms-office.vbaProject'/>" : "") + "</Types>", StringComparison.Ordinal));
            Write(zip, "_rels/.rels", "<Relationships xmlns='http://schemas.openxmlformats.org/package/2006/relationships'><Relationship Id='r1' Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument' Target='xl/workbook.xml'/></Relationships>");
            var extra = kind switch { "names" => "<definedNames><definedName name='Auto_Open'>CALL()</definedName></definedNames>", "connection" => "<connections/>", _ => "" };
            Write(zip, "xl/workbook.xml", (kind == "dtd" ? "<!DOCTYPE workbook [<!ENTITY x 'data'>]>" : "") + "<workbook xmlns='http://schemas.openxmlformats.org/spreadsheetml/2006/main'>" + extra + "</workbook>");
            Write(zip, "xl/_rels/workbook.xml.rels", "<Relationships xmlns='http://schemas.openxmlformats.org/package/2006/relationships'><Relationship Id='r1' Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet' Target='worksheets/sheet1.xml'" + (kind is "external" or "opaque-rels" ? " TargetMode='External'" : "") + "/>" +
                (kind == "binary-assets" ? "<Relationship Id='image' Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/image' Target='media/image.png'/><Relationship Id='vba' Type='http://schemas.microsoft.com/office/2006/relationships/vbaProject' Target='vbaProject.bin'/>" : "") + "</Relationships>");
            Write(zip, "xl/worksheets/sheet1.xml", kind == "xlm" ? "<macrosheet/>" : "<worksheet>" + (kind == "formula" ? "<f>EXEC()</f>" : kind is "image/png" or "image/jpeg" or "application/vnd.ms-office.vbaProject" ? "<f>1+1</f>" : "") + "</worksheet>");
            if (kind == "binary-assets")
            {
                foreach (var name in new[] { "xl/media/image.png", "xl/vbaProject.bin" })
                { using var body = zip.CreateEntry(name).Open(); body.Write([0xFF, 0x00, 0x80]); }
            }
            if (kind == "duplicate") { Write(zip, "XL/WORKBOOK.XML", "<workbook/>"); }
        }
        return bytes.ToArray();
    }

    private static void Write(ZipArchive zip, string name, string body)
    { using var writer = new StreamWriter(zip.CreateEntry(name).Open(), Encoding.UTF8); writer.Write(body); }
}
