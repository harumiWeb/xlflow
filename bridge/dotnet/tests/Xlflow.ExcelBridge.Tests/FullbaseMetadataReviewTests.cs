using System.Buffers.Binary;
using System.IO.Compression;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using System.Text;
using Xlflow.ExcelBridge.Services;

namespace Xlflow.ExcelBridge.Tests;

public sealed class FullbaseMetadataReviewTests
{
    [Fact]
    public void RootPermissionEligibilityIsExplicit()
    { Assert.True(NonRootPermissionFactAttribute.IsRoot(0)); Assert.False(NonRootPermissionFactAttribute.IsRoot(1000)); }
    [Fact]
    public void RegistryLocaleUsesOnlyCurrentPlatformAndVersionZeroIsNotMissing()
    {
        var current = new Dictionary<string, bool> { ["0"] = false, ["9"] = true };
        Assert.Equal(0, TypeLibImporterService.SelectRegisteredLocale(current.Keys)); // historical all-platform choice
        Assert.Equal(9, TypeLibImporterService.SelectRegisteredLocale(current.Keys.Append("FLAGS"), name => current[name]));
        Assert.Null(TypeLibImporterService.SelectRegisteredLocale(current.Keys, _ => false));
        Assert.Equal((0, 0), TypeLibImporterService.SelectRegisteredVersion(["0.0"]));
        Assert.Null(TypeLibImporterService.SelectRegisteredVersion([]));
        var native = TypeLibReferenceSnapshot.AttributeIdentity(new TYPELIBATTR { wMajorVerNum = unchecked((short)65535), wMinorVerNum = unchecked((short)32768) });
        Assert.Equal(65535, native.Major); Assert.Equal(32768, native.Minor);
    }
    private static byte[] Package() => (byte[])typeof(ReferenceWorkbookInputTests).GetMethod("Package", BindingFlags.Static | BindingFlags.NonPublic)!.Invoke(null, [""])!;

    [Theory]
    [InlineData("image/png")]
    [InlineData("image/jpeg")]
    [InlineData("application/vnd.ms-office.vbaProject")]
    public void RootRelationshipCannotSelectAnUninspectedOpaqueWorkbook(string type)
    {
        using var output = new MemoryStream();
        using (var input = new ZipArchive(new MemoryStream(Package()), ZipArchiveMode.Read))
        using (var zip = new ZipArchive(output, ZipArchiveMode.Create, true))
        {
            foreach (var entry in input.Entries)
            {
                using var reader = new StreamReader(entry.Open()); var text = reader.ReadToEnd();
                if (entry.FullName == "_rels/.rels") { text = text.Replace("xl/workbook.xml", "xl/alternate.xml", StringComparison.Ordinal); }
                if (entry.FullName == "[Content_Types].xml") { text = text.Replace("</Types>", "<Override PartName='/xl/alternate.xml' ContentType='" + type + "'/></Types>", StringComparison.Ordinal); }
                using var writer = new StreamWriter(zip.CreateEntry(entry.FullName).Open(), Encoding.UTF8); writer.Write(text);
            }
            using var alternate = new StreamWriter(zip.CreateEntry("xl/alternate.xml").Open(), Encoding.UTF8);
            alternate.Write("<workbook xmlns='http://schemas.openxmlformats.org/spreadsheetml/2006/main'><definedNames><definedName name='Hidden'>1+1</definedName></definedNames></workbook>");
        }
        output.Position = 0;
        Assert.Throws<InvalidOperationException>(() => ReferenceWorkbookInput.Validate(output));
    }

    [Fact]
    public void StoredCentralDirectorySizesMustAgreeBeforeEntryMaterialization()
    {
        using var output = new MemoryStream();
        using (var input = new ZipArchive(new MemoryStream(Package()), ZipArchiveMode.Read))
        using (var zip = new ZipArchive(output, ZipArchiveMode.Create, true))
        { foreach (var entry in input.Entries) { using var source = entry.Open(); using var target = zip.CreateEntry(entry.FullName, CompressionLevel.NoCompression).Open(); source.CopyTo(target); } }
        output.Position = 0;
        ReferenceWorkbookInput.Validate(output); // Consistent Stored entries remain supported.
        var bytes = output.ToArray();
        for (var i = 0; i < bytes.Length - 46; i++)
        {
            if (BinaryPrimitives.ReadUInt32LittleEndian(bytes.AsSpan(i)) != 0x02014b50) { continue; }
            Assert.Equal(0, BinaryPrimitives.ReadUInt16LittleEndian(bytes.AsSpan(i + 10)));
            BinaryPrimitives.WriteUInt32LittleEndian(bytes.AsSpan(i + 24), 1); break;
        }
        using var stream = new MemoryStream(bytes);
        var method = typeof(ReferenceWorkbookInput).GetMethod("ValidateDirectory", BindingFlags.Static | BindingFlags.NonPublic)!;
        var failure = Assert.Throws<TargetInvocationException>(() => method.Invoke(null, [stream]));
        Assert.IsType<InvalidOperationException>(failure.InnerException);
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    public void HiddenMemberFailureRetainsReadableDeclarations(bool descriptorFailure, bool healthy)
    {
        var info = DispatchProxy.Create<ITypeInfo, TypeLibValueNameAuditTests.AuditProxy>(); var releases = 0;
        ((TypeLibValueNameAuditTests.AuditProxy)(object)info).Handle = (method, args) =>
        {
            switch (method)
            {
                case "GetFuncDesc":
                    var index = (int)args[0]!;
                    if (index == 0 && descriptorFailure && !healthy) { throw new COMException("controlled descriptor read"); }
                    var ptr = Marshal.AllocCoTaskMem(Marshal.SizeOf<FUNCDESC>());
                    Marshal.StructureToPtr(new FUNCDESC { memid = index == 2 ? 0 : index == 0 ? 10 : 1, invkind = INVOKEKIND.INVOKE_FUNC, wFuncFlags = (short)(index < 2 ? 0x40 : 0), elemdescFunc = new ELEMDESC { tdesc = new TYPEDESC { vt = (short)(index == 0 && !healthy ? 29 : 3), lpValue = new IntPtr(1) } } }, ptr, false);
                    args[1] = ptr; return null;
                case "GetNames": ((string[])args[1]!)[0] = (int)args[0]! switch { 10 => "BrokenHidden", 1 => "ReadableHidden", _ => "Visible" }; args[3] = 1; return null;
                case "GetRefTypeInfo": throw new COMException("controlled hidden return type");
                case "ReleaseFuncDesc": releases++; Marshal.FreeCoTaskMem((IntPtr)args[0]!); return null;
                default: throw new NotSupportedException(method);
            }
        };
        var methodInfo = typeof(TypeLibImporterService).GetMethod("ImportMembers", BindingFlags.Static | BindingFlags.NonPublic)!;
        var result = methodInfo.Invoke(null, [info, new TYPEATTR { cFuncs = 3 }, "Synthetic"])!;
        var methods = (IEnumerable<Dictionary<string, object?>>)result.GetType().GetProperty("Methods")!.GetValue(result)!;
        Assert.Equal(healthy ? ["BrokenHidden", "ReadableHidden", "Visible"] : ["ReadableHidden", "Visible"], methods.Select(m => m["name"]).OrderBy(x => x));
        Assert.Equal(descriptorFailure ? 2 : 3, releases);
        var failures = (IReadOnlyList<string>)result.GetType().GetProperty("Failures")!.GetValue(result)!;
        if (healthy) { Assert.Empty(failures); } else { Assert.Single(failures); }
        var factory = typeof(TypeLibValueNameAuditTests).GetMethod("Library", BindingFlags.Static | BindingFlags.NonPublic)!;
        var parameters = factory.GetParameters().Select(parameter => parameter.DefaultValue).ToArray();
        parameters[0] = "VBA"; parameters[1] = "000204EF-0000-0000-C000-000000000046"; parameters[2] = (short)4; parameters[3] = (short)2; parameters[4] = 9; parameters[5] = TYPEKIND.TKIND_MODULE; parameters[6] = null;
        var audit = new TypeLibValueNameAudit(); audit.Visit((ITypeLib)factory.Invoke(null, parameters)!); Assert.True(audit.Complete);
        foreach (var failure in failures) { audit.RecordFailure(failure); }
        Assert.Equal(healthy, audit.Complete);

        // Exercise the production per-type projection with the same managed source.
        // An already-incomplete library must not downgrade an unrelated healthy type.
        audit.RecordFailure("unrelated type failure");
        var type = new Dictionary<string, object?> { ["confidence"] = "generated" };
        typeof(TypeLibImporterService).GetMethod("ImportTypeMembers", BindingFlags.Static | BindingFlags.NonPublic)!
            .Invoke(null, [type, info, new TYPEATTR { cFuncs = 3 }, "Synthetic", audit]);
        Assert.Equal(healthy ? "generated" : "incomplete", type["confidence"]);
        var projected = Assert.IsType<List<Dictionary<string, object?>>>(type["methods"]);
        Assert.Equal(healthy ? 3 : 2, projected.Count);
        Assert.Contains(projected, member => (string)member["name"]! == "ReadableHidden");
        Assert.Equal("Visible", type["default_member"]);
        Assert.Equal("Long", type["default_member_type"]);
        Assert.False(audit.Complete);
    }

    [Fact]
    public void NativeAuditVersionIdentityIsUnsigned()
    {
        var library = DispatchProxy.Create<ITypeLib, TypeLibValueNameAuditTests.AuditProxy>();
        ((TypeLibValueNameAuditTests.AuditProxy)(object)library).Handle = (method, args) =>
        {
            switch (method)
            {
                case "GetLibAttr": var ptr = Marshal.AllocCoTaskMem(Marshal.SizeOf<TYPELIBATTR>()); Marshal.StructureToPtr(new TYPELIBATTR { guid = Guid.Empty, wMajorVerNum = unchecked((short)65535), wMinorVerNum = unchecked((short)32768) }, ptr, false); args[0] = ptr; return null;
                case "ReleaseTLibAttr": Marshal.FreeCoTaskMem((IntPtr)args[0]!); return null;
                case "GetDocumentation": args[1] = "Synthetic"; args[2] = ""; args[3] = 0; args[4] = ""; return null;
                case "GetTypeInfoCount": return 0;
                default: throw new NotSupportedException(method);
            }
        };
        var audit = new TypeLibValueNameAudit(); audit.Visit(library);
        Assert.Contains(audit.Libraries, value => value.Contains("/65535.32768/", StringComparison.Ordinal));
    }
}
