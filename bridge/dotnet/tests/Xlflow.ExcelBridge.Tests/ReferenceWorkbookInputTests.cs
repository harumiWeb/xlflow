using System.IO.Compression;
using System.Text;
using Xlflow.ExcelBridge.Services;
using Xlflow.ExcelBridge.Workers;

namespace Xlflow.ExcelBridge.Tests;

public sealed class ReferenceWorkbookInputTests
{
    [Theory]
    [InlineData(".xls")]
    [InlineData(".xlsb")]
    [InlineData(".xlam")]
    public void UnsupportedFormatsAreRejectedWithoutOpeningExcel(string extension)
    {
        var source = System.IO.Path.GetTempFileName() + extension;
        try { File.WriteAllBytes(source, [0xD0, 0xCF, 0x11, 0xE0]); Assert.Throws<InvalidOperationException>(() => ReferenceWorkbookInput.Prepare(source)); }
        finally { File.Delete(source); }
    }

    [Theory]
    [InlineData("encrypted")]
    [InlineData("xlm")]
    [InlineData("names")]
    [InlineData("formula")]
    [InlineData("external")]
    [InlineData("connection")]
    [InlineData("dtd")]
    [InlineData("duplicate")]
    [InlineData("opaque-rels")]
    public void UnsafePackageContentIsRejectedWithoutOpeningExcel(string kind)
    {
        var source = System.IO.Path.Combine(System.IO.Path.GetTempPath(), Guid.NewGuid() + ".xlsm");
        try
        {
            if (kind == "encrypted") { File.WriteAllBytes(source, [0xD0, 0xCF, 0x11, 0xE0]); }
            else { File.WriteAllBytes(source, Package(kind)); }
            var failure = Record.Exception(() => { using var rejected = ReferenceWorkbookInput.Prepare(source); });
            Assert.NotNull(failure);
        }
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
                """.Replace("application/vnd.openxmlformats-package.relationships+xml", kind == "opaque-rels" ? "image/png" : "application/vnd.openxmlformats-package.relationships+xml", StringComparison.Ordinal));
            Write(zip, "_rels/.rels", "<Relationships xmlns='http://schemas.openxmlformats.org/package/2006/relationships'><Relationship Id='r1' Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument' Target='xl/workbook.xml'/></Relationships>");
            var extra = kind switch { "names" => "<definedNames><definedName name='Auto_Open'>CALL()</definedName></definedNames>", "connection" => "<connections/>", _ => "" };
            Write(zip, "xl/workbook.xml", (kind == "dtd" ? "<!DOCTYPE workbook [<!ENTITY x 'data'>]>" : "") + "<workbook xmlns='http://schemas.openxmlformats.org/spreadsheetml/2006/main'>" + extra + "</workbook>");
            Write(zip, "xl/_rels/workbook.xml.rels", "<Relationships xmlns='http://schemas.openxmlformats.org/package/2006/relationships'><Relationship Id='r1' Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet' Target='worksheets/sheet1.xml'" + (kind is "external" or "opaque-rels" ? " TargetMode='External'" : "") + "/></Relationships>");
            Write(zip, "xl/worksheets/sheet1.xml", kind == "xlm" ? "<macrosheet/>" : "<worksheet>" + (kind == "formula" ? "<f>EXEC()</f>" : "") + "</worksheet>");
            if (kind == "duplicate") { Write(zip, "XL/WORKBOOK.XML", "<workbook/>"); }
        }
        return bytes.ToArray();
    }

    private static void Write(ZipArchive zip, string name, string body)
    { using var writer = new StreamWriter(zip.CreateEntry(name).Open(), Encoding.UTF8); writer.Write(body); }
}
