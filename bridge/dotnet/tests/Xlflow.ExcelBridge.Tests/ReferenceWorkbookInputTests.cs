using System.IO.Compression;
using System.Text;
using Xlflow.ExcelBridge.Services;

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
                """);
            Write(zip, "_rels/.rels", "<Relationships xmlns='http://schemas.openxmlformats.org/package/2006/relationships'><Relationship Id='r1' Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument' Target='xl/workbook.xml'/></Relationships>");
            var extra = kind switch { "names" => "<definedNames><definedName name='Auto_Open'>CALL()</definedName></definedNames>", "connection" => "<connections/>", _ => "" };
            Write(zip, "xl/workbook.xml", (kind == "dtd" ? "<!DOCTYPE workbook [<!ENTITY x 'data'>]>" : "") + "<workbook xmlns='http://schemas.openxmlformats.org/spreadsheetml/2006/main'>" + extra + "</workbook>");
            Write(zip, "xl/_rels/workbook.xml.rels", "<Relationships xmlns='http://schemas.openxmlformats.org/package/2006/relationships'><Relationship Id='r1' Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet' Target='worksheets/sheet1.xml'" + (kind == "external" ? " TargetMode='External'" : "") + "/></Relationships>");
            Write(zip, "xl/worksheets/sheet1.xml", kind == "xlm" ? "<macrosheet/>" : "<worksheet>" + (kind == "formula" ? "<f>EXEC()</f>" : "") + "</worksheet>");
            if (kind == "duplicate") { Write(zip, "XL/WORKBOOK.XML", "<workbook/>"); }
        }
        return bytes.ToArray();
    }

    private static void Write(ZipArchive zip, string name, string body)
    { using var writer = new StreamWriter(zip.CreateEntry(name).Open(), Encoding.UTF8); writer.Write(body); }
}
