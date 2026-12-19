using System.Diagnostics.CodeAnalysis;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;

namespace Xlflow.ExcelBridge.Services;

// An overapproximation, deliberately including non-global/restricted/hidden
// names. These names are guards, never positive declarations. Walk complete
// containing libraries as well as every referenced type descriptor; a failed
// edge invalidates the proof instead of silently truncating the closure.
[SuppressMessage("Design", "CA1031:Do not catch general exception types", Justification = "Every traversal failure is retained and disables negative proofs.")]
internal sealed class TypeLibValueNameAudit
{
    internal const string Contract = "typelib-value-name-superset-v1";
    private readonly HashSet<string> _libraries = new(StringComparer.OrdinalIgnoreCase);
    private readonly HashSet<string> _names = new(StringComparer.OrdinalIgnoreCase);
    private readonly HashSet<string> _types = new(StringComparer.OrdinalIgnoreCase);
    private readonly List<string> _failures = [];

    internal IReadOnlyList<string> Names => _names.Order(StringComparer.OrdinalIgnoreCase).ToArray();
    internal IReadOnlyList<string> Libraries => _libraries.Order(StringComparer.OrdinalIgnoreCase).ToArray();
    internal IReadOnlyList<string> Failures => _failures;
    internal bool Complete => _libraries.Count > 0 && _failures.Count == 0;

    internal void RecordFailure(string failure) => _failures.Add(failure);

    internal static bool Supported(Guid id, int major, int minor, int lcid) =>
        (id.ToString("D").ToUpperInvariant(), major, minor, lcid) is
        ("000204EF-0000-0000-C000-000000000046", 4, 2, 9) or
        ("00020430-0000-0000-C000-000000000046", 2, 0, 0) or
        ("00020813-0000-0000-C000-000000000046", 1, 9, 0) or
        ("2DF8D04C-5BFA-101B-BDE5-00AA0044DE52", 2, 8, 0) or
        ("0D452EE1-E08F-101A-852E-02608C4D0BB4", 2, 0, 0) or
        ("0002E157-0000-0000-C000-000000000046", 5, 3, 0);

    internal void Visit(ITypeLib library)
    {
        library.GetLibAttr(out var ptr);
        TYPELIBATTR attr;
        try { attr = Marshal.PtrToStructure<TYPELIBATTR>(ptr); }
        finally { library.ReleaseTLibAttr(ptr); }
        var version = TypeLibReferenceSnapshot.AttributeIdentity(attr);
        var identity = $"{attr.guid:B}/{version.Major}.{version.Minor}/{attr.lcid}";
        if (!_libraries.Add(identity)) { return; }
        if (!Supported(attr.guid, version.Major, version.Minor, attr.lcid))
        {
            _failures.Add("unsupported library " + identity);
        }
        try
        {
            library.GetDocumentation(-1, out var libraryName, out _, out _, out _);
            Add(libraryName);
        }
        catch (Exception ex) { _failures.Add(identity + " root name: " + ex.Message); }
        for (var i = 0; i < library.GetTypeInfoCount(); i++)
        {
            try
            {
                library.GetTypeInfo(i, out var info);
                try { VisitType(info); }
                finally { ExcelBridgeSupport.ReleaseComObject(info); }
            }
            catch (Exception ex) { _failures.Add(identity + " type " + i + ": " + ex.Message); }
        }
    }

    private void Add(string name)
    {
        if (string.IsNullOrWhiteSpace(name)) { throw new InvalidOperationException("TypeLib name is missing"); }
        _names.Add(name);
        var canonical = name.TrimStart('_');
        if (canonical.Length > 0) { _names.Add(canonical); }
    }

    private void VisitType(ITypeInfo info)
    {
        info.GetDocumentation(-1, out var name, out _, out _, out _);
        Add(name);
        info.GetTypeAttr(out var ptr);
        try
        {
            var attr = Marshal.PtrToStructure<TYPEATTR>(ptr);
            info.GetContainingTypeLib(out var containing, out var index);
            string identity;
            try
            {
                containing.GetLibAttr(out var libPtr);
                try
                {
                    var libAttr = Marshal.PtrToStructure<TYPELIBATTR>(libPtr);
                    var version = TypeLibReferenceSnapshot.AttributeIdentity(libAttr);
                    identity = $"{libAttr.guid}/{version.Major}/{version.Minor}/{libAttr.lcid}/{index}/{attr.guid}/{attr.typekind}/{name}";
                }
                finally { containing.ReleaseTLibAttr(libPtr); }
            }
            finally { ExcelBridgeSupport.ReleaseComObject(containing); }
            if (!_types.Add(identity)) { return; }
            if (attr.typekind < TYPEKIND.TKIND_ENUM || attr.typekind >= TYPEKIND.TKIND_MAX)
            { throw new InvalidOperationException("unsupported type kind"); }
            if (attr.typekind == TYPEKIND.TKIND_ALIAS) { VisitDescriptor(info, attr.tdescAlias); }
            for (var i = 0; i < attr.cImplTypes; i++)
            {
                info.GetRefTypeOfImplType(i, out var href);
                VisitReference(info, href);
            }
            // Dual dispatch's corresponding vtable may contain additional names.
            if (attr.typekind == TYPEKIND.TKIND_DISPATCH && (attr.wTypeFlags & TYPEFLAGS.TYPEFLAG_FDUAL) != 0)
            {
                info.GetRefTypeOfImplType(-1, out var href);
                VisitReference(info, href);
            }
            for (var i = 0; i < attr.cFuncs; i++)
            {
                info.GetFuncDesc(i, out var descPtr);
                try
                {
                    var desc = Marshal.PtrToStructure<FUNCDESC>(descPtr);
                    info.GetDocumentation(desc.memid, out var member, out _, out _, out _);
                    Add(member);
                    VisitDescriptor(info, desc.elemdescFunc.tdesc);
                    for (var p = 0; p < desc.cParams; p++)
                    {
                        var elem = Marshal.PtrToStructure<ELEMDESC>(IntPtr.Add(desc.lprgelemdescParam, p * Marshal.SizeOf<ELEMDESC>()));
                        VisitDescriptor(info, elem.tdesc);
                    }
                }
                finally { info.ReleaseFuncDesc(descPtr); }
            }
            for (var i = 0; i < attr.cVars; i++)
            {
                info.GetVarDesc(i, out var descPtr);
                try
                {
                    var desc = Marshal.PtrToStructure<VARDESC>(descPtr);
                    info.GetDocumentation(desc.memid, out var member, out _, out _, out _);
                    Add(member);
                    VisitDescriptor(info, desc.elemdescVar.tdesc);
                }
                finally { info.ReleaseVarDesc(descPtr); }
            }
        }
        finally { info.ReleaseTypeAttr(ptr); }
    }

    private void VisitDescriptor(ITypeInfo owner, TYPEDESC descriptor)
    {
        switch (descriptor.vt)
        {
            case 26: // pointer
            case 27: // SAFEARRAY
            case 28: // CARRAY: ARRAYDESC begins with its element TYPEDESC
                VisitDescriptor(owner, Marshal.PtrToStructure<TYPEDESC>(descriptor.lpValue));
                break;
            case 29:
                VisitReference(owner, unchecked((int)descriptor.lpValue.ToInt64()));
                break;
            default:
                if (descriptor.vt < 0 || descriptor.vt > 31) { throw new InvalidOperationException("unsupported variant descriptor " + descriptor.vt); }
                break;
        }
    }

    private void VisitReference(ITypeInfo owner, int href)
    {
        owner.GetRefTypeInfo(href, out var referenced);
        try
        {
            referenced.GetContainingTypeLib(out var library, out _);
            try { Visit(library); }
            finally { ExcelBridgeSupport.ReleaseComObject(library); }
            VisitType(referenced);
        }
        finally { ExcelBridgeSupport.ReleaseComObject(referenced); }
    }
}
