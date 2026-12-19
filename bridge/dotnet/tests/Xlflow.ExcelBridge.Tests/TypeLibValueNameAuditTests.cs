using System.Reflection;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using Xlflow.ExcelBridge.Services;

namespace Xlflow.ExcelBridge.Tests;

public sealed class TypeLibValueNameAuditTests
{
    [Theory]
    [InlineData(VARKIND.VAR_STATIC)]
    [InlineData(VARKIND.VAR_CONST)]
    public void UnreadableVariableTypeKeepsOtherEntries(VARKIND kind)
    {
        var info = DispatchProxy.Create<ITypeInfo, AuditProxy>();
        var released = 0;
        ((AuditProxy)(object)info).Handle = (method, args) =>
        {
            switch (method)
            {
                case "GetVarDesc":
                    var index = (int)args[0]!;
                    args[1] = Allocate(new VARDESC { memid = index, varkind = kind, elemdescVar = new ELEMDESC { tdesc = new TYPEDESC { vt = (short)(index == 0 ? 29 : 3), lpValue = new IntPtr(1) } } }); return null;
                case "GetDocumentation": Documentation(args, (int)args[0]! == 0 ? "Unreadable" : "Readable"); return null;
                case "GetRefTypeInfo": throw new COMException("controlled missing type documentation");
                case "ReleaseVarDesc": released++; Marshal.FreeCoTaskMem((IntPtr)args[0]!); return null;
                default: throw new NotSupportedException(method);
            }
        };
        var attr = new TYPEATTR { typekind = TYPEKIND.TKIND_MODULE, cVars = 2 };
        var audit = new TypeLibValueNameAudit();
        audit.Visit(Library("VBA", "000204EF-0000-0000-C000-000000000046", 4, 2, 9, TYPEKIND.TKIND_MODULE, null));
        Assert.True(audit.Complete);
        if (kind == VARKIND.VAR_CONST)
        { Assert.Equal("Readable", Assert.Single(TypeLibImporterService.ImportConstants(info, attr, "VBA", "", audit.RecordFailure))["name"]); }
        else { Assert.Contains("Readable", TypeLibImporterService.ImportModuleVariables(info, attr, "VBA", audit.RecordFailure).Keys); }
        Assert.False(audit.Complete);
        Assert.Contains(audit.Failures, failure => failure.Contains("controlled missing type documentation", StringComparison.Ordinal));
        Assert.Equal(2, released);
    }

    [Theory]
    [InlineData(TYPEKIND.TKIND_MODULE, "return")]
    [InlineData(TYPEKIND.TKIND_MODULE, "parameter")]
    [InlineData(TYPEKIND.TKIND_MODULE, "variable")]
    [InlineData(TYPEKIND.TKIND_DISPATCH, "impl")]
    [InlineData(TYPEKIND.TKIND_DISPATCH, "dual")]
    [InlineData(TYPEKIND.TKIND_ALIAS, "alias")]
    public void AuditTraversesHiddenRestrictedVariablesFunctionsAndImportedClosure(TYPEKIND kind, string edge)
    {
        var imported = Library("stdole", "00020430-0000-0000-C000-000000000046", 2, 0, 0, TYPEKIND.TKIND_MODULE, null);
        var root = Library("VBA", "000204EF-0000-0000-C000-000000000046", 4, 2, 9, kind, imported, edge: edge);
        var audit = new TypeLibValueNameAudit();
        audit.Visit(root);
        Assert.True(audit.Complete, string.Join(";", audit.Failures));
        Assert.Contains("HiddenFunctionVBA", audit.Names);
        Assert.Contains("RestrictedVariableVBA", audit.Names);
        Assert.Contains("HiddenFunctionstdole", audit.Names);
        Assert.Equal(2, audit.Libraries.Count);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void UnavailableEdgeOrUnknownImportedVersionDisablesProof(bool unknownVersion)
    {
        var imported = unknownVersion ? Library("stdole", "00020430-0000-0000-C000-000000000046", 99, 0, 0, TYPEKIND.TKIND_MODULE, null) : null;
        var root = Library("VBA", "000204EF-0000-0000-C000-000000000046", 4, 2, 9, TYPEKIND.TKIND_ALIAS, imported, failEdge: !unknownVersion);
        var audit = new TypeLibValueNameAudit();
        audit.Visit(root);
        Assert.False(audit.Complete);
        Assert.NotEmpty(audit.Failures);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void RootNameFailurePreservesReadableNamesAndPositiveExport(bool empty)
    {
        var library = Library("VBA", "000204EF-0000-0000-C000-000000000046", 4, 2, 9, TYPEKIND.TKIND_MODULE, null, rootFailure: !empty, rootEmpty: empty, varFlags: (short)VARFLAGS.VARFLAG_FHIDDEN);
        var audit = new TypeLibValueNameAudit();
        audit.Visit(library);
        Assert.False(audit.Complete);
        Assert.Contains("RestrictedVariableVBA", audit.Names);
        library.GetTypeInfo(0, out var info);
        Assert.Single(TypeLibImporterService.ImportConstants(info, new TYPEATTR { cVars = 1 }, "VBA", ""));
    }

    [Theory]
    [InlineData(TYPEKIND.TKIND_MODULE)]
    [InlineData(TYPEKIND.TKIND_ENUM)]
    public void RestrictedParentConstantsRemainGuardsWithoutPositiveExports(TYPEKIND kind)
    {
        var library = Library("VBA", "000204EF-0000-0000-C000-000000000046", 4, 2, 9, kind, null, varFlags: 0, typeFlags: TYPEFLAGS.TYPEFLAG_FRESTRICTED);
        var audit = new TypeLibValueNameAudit();
        audit.Visit(library);
        Assert.Contains("RestrictedVariableVBA", audit.Names);
        library.GetTypeInfo(0, out var info);
        Assert.Empty(TypeLibImporterService.ImportConstants(info, new TYPEATTR { cVars = 1, typekind = kind, wTypeFlags = TYPEFLAGS.TYPEFLAG_FRESTRICTED }, "VBA", ""));
    }

    [Theory]
    [InlineData(TYPEFLAGS.TYPEFLAG_FRESTRICTED, 0)]
    [InlineData(TYPEFLAGS.TYPEFLAG_FHIDDEN, 1)]
    [InlineData((TYPEFLAGS)0, 1)]
    public void ModuleVariableRespectsParentRestrictionWithoutDroppingHiddenPositives(TYPEFLAGS flags, int expected)
    {
        var library = Library("VBA", "000204EF-0000-0000-C000-000000000046", 4, 2, 9, TYPEKIND.TKIND_MODULE, null, varFlags: 0, typeFlags: flags, varKind: VARKIND.VAR_STATIC);
        var audit = new TypeLibValueNameAudit();
        audit.Visit(library);
        Assert.Contains("RestrictedVariableVBA", audit.Names);
        library.GetTypeInfo(0, out var info);
        Assert.Equal(expected, TypeLibImporterService.ImportModuleVariables(info, new TYPEATTR { cVars = 1, typekind = TYPEKIND.TKIND_MODULE, wTypeFlags = flags }, "VBA").Count);
    }

    [Theory]
    [InlineData(0, 1)]
    [InlineData(1, 1)]
    [InlineData(0x40, 1)]
    [InlineData(0x80, 0)]
    [InlineData(0xC0, 0)]
    public void ConstantsRespectVariableRestrictionInsteadOfReadonly(short flags, int expected)
    {
        var library = Library("VBA", "000204EF-0000-0000-C000-000000000046", 4, 2, 9, TYPEKIND.TKIND_MODULE, null, varFlags: flags);
        library.GetTypeInfo(0, out var info);
        Assert.Equal(expected, TypeLibImporterService.ImportConstants(info, new TYPEATTR { cVars = 1 }, "VBA", "").Count);
    }

    private static ITypeLib Library(string name, string id, short major, short minor, int lcid, TYPEKIND kind, ITypeLib? imported, bool failEdge = false, string edge = "alias", bool rootFailure = false, bool rootEmpty = false, short varFlags = (short)(VARFLAGS.VARFLAG_FHIDDEN | VARFLAGS.VARFLAG_FRESTRICTED), TYPEFLAGS typeFlags = 0, VARKIND varKind = VARKIND.VAR_CONST)
    {
        var library = DispatchProxy.Create<ITypeLib, AuditProxy>();
        var info = DispatchProxy.Create<ITypeInfo, AuditProxy>();
        var reference = new TYPEDESC { vt = 29, lpValue = new IntPtr(1) };
        var primitive = new TYPEDESC { vt = 3 };
        var typeAttr = new TYPEATTR
        {
            typekind = kind,
            cFuncs = 1,
            cVars = 1,
            cImplTypes = (short)(edge == "impl" ? 1 : 0),
            wTypeFlags = typeFlags | (edge == "dual" ? TYPEFLAGS.TYPEFLAG_FDUAL : 0),
            tdescAlias = imported is not null || failEdge ? reference : primitive,
        };
        ((AuditProxy)(object)library).Handle = (method, args) =>
        {
            switch (method)
            {
                case "GetLibAttr": args[0] = Allocate(new TYPELIBATTR { guid = Guid.Parse(id), wMajorVerNum = major, wMinorVerNum = minor, lcid = lcid }); return null;
                case "ReleaseTLibAttr": Marshal.FreeCoTaskMem((IntPtr)args[0]!); return null;
                case "GetTypeInfoCount": return 1;
                case "GetTypeInfo": args[1] = info; return null;
                case "GetDocumentation":
                    if (rootFailure) { throw new COMException("unreadable library name"); }
                    Documentation(args, rootEmpty ? "" : name); return null;
                default: throw new NotSupportedException(method);
            }
        };
        ((AuditProxy)(object)info).Handle = (method, args) =>
        {
            switch (method)
            {
                case "GetTypeAttr": args[0] = Allocate(typeAttr); return null;
                case "ReleaseFuncDesc":
                    var released = Marshal.PtrToStructure<FUNCDESC>((IntPtr)args[0]!);
                    if (released.lprgelemdescParam != IntPtr.Zero) { Marshal.FreeCoTaskMem(released.lprgelemdescParam); }
                    Marshal.FreeCoTaskMem((IntPtr)args[0]!); return null;
                case "ReleaseTypeAttr": case "ReleaseVarDesc": Marshal.FreeCoTaskMem((IntPtr)args[0]!); return null;
                case "GetContainingTypeLib": args[0] = library; args[1] = 0; return null;
                case "GetDocumentation": Documentation(args, (int)args[0]! switch { -1 => "_Type" + name, 1 => "HiddenFunction" + name, _ => "RestrictedVariable" + name }); return null;
                case "GetFuncDesc": args[1] = Allocate(new FUNCDESC { memid = 1, wFuncFlags = 0x41, cParams = (short)(edge == "parameter" ? 1 : 0), lprgelemdescParam = edge == "parameter" ? Allocate(new ELEMDESC { tdesc = reference }) : IntPtr.Zero, elemdescFunc = new ELEMDESC { tdesc = edge == "return" ? reference : primitive } }); return null;
                case "GetVarDesc": args[1] = Allocate(new VARDESC { memid = 2, varkind = varKind, wVarFlags = varFlags, elemdescVar = new ELEMDESC { tdesc = edge == "variable" ? reference : primitive } }); return null;
                case "GetRefTypeOfImplType": args[1] = 1; return null;
                case "GetRefTypeInfo":
                    if (failEdge || imported is null) { throw new COMException("missing referenced type"); }
                    imported.GetTypeInfo(0, out var target); args[1] = target; return null;
                default: throw new NotSupportedException(method);
            }
        };
        return library;
    }

    private static IntPtr Allocate<T>(T value) where T : struct
    {
        var ptr = Marshal.AllocCoTaskMem(Marshal.SizeOf<T>());
        Marshal.StructureToPtr(value, ptr, false);
        return ptr;
    }

    private static void Documentation(object?[] args, string name)
    { args[1] = name; args[2] = ""; args[3] = 0; args[4] = ""; }

    public class AuditProxy : DispatchProxy
    {
        internal Func<string, object?[], object?> Handle { get; set; } = (_, _) => throw new NotSupportedException();
        protected override object? Invoke(MethodInfo? targetMethod, object?[]? args) => Handle(targetMethod!.Name, args!);
    }
}
