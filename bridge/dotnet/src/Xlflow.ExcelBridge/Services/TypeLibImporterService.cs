using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using System.Text.Json;
using Microsoft.Win32;
using Xlflow.ExcelBridge.Contract;
using Xlflow.ExcelBridge.Workers;

namespace Xlflow.ExcelBridge.Services;

[SuppressMessage("Interoperability", "CA1416:Validate platform compatibility", Justification = "TypeLib import is a Windows-only bridge command.")]
[SuppressMessage("Design", "CA1031:Do not catch general exception types", Justification = "Importer failures are normalized into structured bridge errors.")]
[SuppressMessage("Performance", "CA1822:Mark members as static", Justification = "Command services keep instance Execute methods for consistency with other bridge services.")]
public sealed class TypeLibImporterService
{
    private readonly Func<string, CancellationToken, (ReferenceCaptureResult Result, string Hash)> _capture;
    private readonly Action<string, string>? _publicationFault;
    private readonly Func<LibraryTarget, TypeLibRegistration, Dictionary<string, object?>> _import;
    public TypeLibImporterService() : this((path, token) =>
    {
        var result = ReferenceCaptureSupervisor.Capture(path, token, out var hash);
        return (result, hash);
    })
    { }
    internal TypeLibImporterService(Func<string, CancellationToken, (ReferenceCaptureResult Result, string Hash)> capture, Action<string, string>? publicationFault = null,
        Func<LibraryTarget, TypeLibRegistration, Dictionary<string, object?>>? import = null)
    { _capture = capture; _publicationFault = publicationFault; _import = import ?? ImportLibrary; }
    private const int TypeDbCatalogRevision = 6;
    private const int MemberIDNil = -1;
    private const int DispIDValue = 0;
    private const short VariantTypeUserDefined = 29;
    private const short VariantTypePtr = 26;
    private const short VariantTypeSafeArray = 27;
    private const short FuncFlagRestricted = 0x1;
    private const short VarFlagRestricted = (short)VARFLAGS.VARFLAG_FRESTRICTED;

    private static readonly JsonSerializerOptions JsonOptions = new() { WriteIndented = true };

    private static readonly Dictionary<string, LibraryTarget> KnownLibraries = new(StringComparer.OrdinalIgnoreCase)
    {
        ["vba"] = new("VBA", ["{000204EF-0000-0000-C000-000000000046}"], "vba.generated.json"),
        ["stdole"] = new("stdole", ["{00020430-0000-0000-C000-000000000046}"], "stdole.generated.json"),
        ["excel"] = new("Excel", ["{00020813-0000-0000-C000-000000000046}"], "excel.generated.json"),
        ["office"] = new("Office", ["{2DF8D04C-5BFA-101B-BDE5-00AA0044DE52}"], "office.generated.json"),
        ["msforms"] = new("MSForms", ["{0D452EE1-E08F-101A-852E-02608C4D0BB4}"], "msforms.generated.json"),
        ["scripting"] = new("Scripting", ["{420B2830-E718-11CF-893D-00A0C9054228}"], "scripting.generated.json"),
        ["adodb"] = new("ADODB", ["{00000205-0000-0010-8000-00AA006D2EA4}"], "adodb.generated.json"),
        ["vbide"] = new("VBIDE", ["{0002E157-0000-0000-C000-000000000046}"], "vbide.generated.json"),
        ["outlook"] = new("Outlook", ["{00062FFF-0000-0000-C000-000000000046}"], "outlook.generated.json"),
        ["dao"] = new("DAO", ["{4AC9E1DA-5BAD-4AC7-86E3-24F4CDCECA28}", "{00025E01-0000-0000-C000-000000000046}"], "dao.generated.json"),
        ["msxml"] = new("MSXML2", ["{F5078F18-C551-11D3-89B9-0000F81FE221}"], "msxml.generated.json"),
        ["winhttp"] = new("WinHttp", ["{662901FC-6951-4854-9EB2-D9A2570F2B2E}"], "winhttp.generated.json"),
        ["word"] = new("Word", ["{00020905-0000-0000-C000-000000000046}"], "word.generated.json"),
        ["powerpoint"] = new("PowerPoint", ["{91493440-5A91-11CF-8700-00AA0060263B}"], "powerpoint.generated.json"),
        ["access"] = new("Access", ["{4AFFC9A0-5F99-101B-AF4E-00AA003F0F07}"], "access.generated.json"),
        ["wsh"] = new("IWshRuntimeLibrary", ["{F935DC20-1CF0-11D0-ADB9-00C04FD58A0B}"], "wsh.generated.json"),
        ["wmi"] = new("WbemScripting", ["{565783C6-CB41-11D1-8B02-00600806D9B6}"], "wmi.generated.json"),
        ["vbscript-regexp"] = new("VBScript_RegExp_55", ["{3F4DACA7-160D-11D2-A8E9-00104B365C9F}"], "vbscript-regexp.generated.json"),
    };

    public BridgeResponse Execute(BridgeRequest request, TypeDbImportArguments args, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        if (string.IsNullOrWhiteSpace(args.OutputDir))
        {
            return BridgeResponse.Failed(request, new BridgeError(
                Code: "type_db_args_invalid",
                Message: "OutputDir is required",
                Phase: "type-db-import",
                Source: "xlflow"));
        }

        TypeDbGeneration? attempt = null;
        TypeDbDestinationLease? destination = null;
        try
        {
            var catalogRevision = args.CatalogRevision > 0 ? args.CatalogRevision : TypeDbCatalogRevision;
            if (catalogRevision != TypeDbCatalogRevision && !(catalogRevision == 5 && string.Equals(request.Command, "type-db-import", StringComparison.OrdinalIgnoreCase))) { throw new InvalidOperationException("Producer requires catalog revision 6"); }
            catalogRevision = TypeDbCatalogRevision;
            var outputDir = Path.GetFullPath(args.OutputDir);
            // Execute is synchronous: acquisition and disposal stay on this thread.
            using var publication = TypeDbDestinationLease.Acquire(outputDir, cancellationToken);
            destination = publication;
            outputDir = publication.CanonicalDirectory;
            Directory.CreateDirectory(outputDir);
            var snapshotPid = 0;
            var inputSHA256 = "";
            ReferenceCaptureResult? capture = null;
            if (!string.IsNullOrWhiteSpace(args.ReferenceWorkbook))
            {
                (capture, inputSHA256) = _capture(args.ReferenceWorkbook, cancellationToken);
                snapshotPid = capture.OwnedPid;
            }
            var references = capture?.References.ToList();
            var libraries = references is null ? ResolveLibraries(args.Libraries) : new ResolvedLibraries([], true);
            if (references is not null)
            {
                libraries = new ResolvedLibraries(references.Select((reference, index) => (reference, index)).Where(item => item.reference.CanImport)
                    .Select(item => new LibraryTarget(item.reference.Name, [item.reference.LibID], $"reference-{item.index}.generated.json", new(item.reference.LibID, item.reference.Major, item.reference.Minor, item.reference.LCID!.Value, item.reference.Path), item.index)).ToList(), true);
            }
            cancellationToken.ThrowIfCancellationRequested();
            using var staged = new TypeDbGeneration(outputDir, cancellationToken, _publicationFault);
            attempt = staged;
            var manifestLibraries = new List<Dictionary<string, object?>>();
            var generatedFiles = new List<string>();
            var logs = new List<string>();
            var generation = staged.Generation;

            foreach (var target in libraries.Targets)
            {
                cancellationToken.ThrowIfCancellationRequested();
                Dictionary<string, object?> db;
                TypeLibRegistration registration;
                try
                {
                    if (target.Registration is not null)
                    {
                        registration = target.Registration;
                        db = _import(target, registration);
                    }
                    else
                    {
                        (db, registration) = ImportFirstAvailable(
                        target,
                        ResolveRegisteredTypeLib,
                        candidate => _import(target, candidate));
                    }
                }
                catch (Exception ex) when (libraries.BestEffort)
                {
                    logs.Add($"skipped {target.Name}: {ex.Message}");
                    if (target.ReferenceIndex is int referenceIndex && references is not null)
                    {
                        references[referenceIndex] = references[referenceIndex] with { Path = "", LCID = null, SourceUnavailable = true, SourceError = ex.Message };
                    }
                    continue;
                }
                var outputName = GenerationOutputName(target.Output, generation);
                var outputPath = Path.Combine(outputDir, outputName);
                var digest = staged.Write(outputName, System.Text.Encoding.UTF8.GetBytes(JsonSerializer.Serialize(db, JsonOptions) + Environment.NewLine));
                generatedFiles.Add(outputPath);
                manifestLibraries.Add(new Dictionary<string, object?>
                {
                    ["name"] = target.Name,
                    ["libid"] = registration.LibID,
                    ["major"] = registration.Major,
                    ["minor"] = registration.Minor,
                    ["lcid"] = registration.LCID,
                    ["source"] = registration.Path is null ? "registry" : "project-reference",
                    ["source_path"] = registration.Path,
                    ["output"] = outputName,
                    ["namespace_coverage"] = new Dictionary<string, object?>
                    {
                        ["types"] = false,
                        ["values"] = db["audit"] is ValueNameAuditResult audit && audit.Complete,
                        ["contract"] = TypeLibValueNameAudit.Contract,
                        ["evidence"] = "TypeLib roots, containing-library closure, impl/dual interfaces, alias/return/parameter/variable descriptors; all names including hidden/restricted are conservative guards",
                        ["sha256"] = digest,
                    },
                });
            }

            if (generatedFiles.Count == 0 && references is null)
            {
                throw new InvalidOperationException("No requested TypeLib libraries were found on this machine.");
            }

            string? inventoryName = null;
            string? inventoryDigest = null;
            if (references is not null)
            {
                inventoryName = "reference-inventory." + generation + ".json";
                inventoryDigest = staged.Write(inventoryName, System.Text.Encoding.UTF8.GetBytes(JsonSerializer.Serialize(new { complete = references.All(reference => !reference.SourceUnavailable), references }, JsonOptions) + Environment.NewLine));
                logs.AddRange(references.Where(reference => reference.SourceUnavailable).Select(reference => $"source unavailable for {reference.Name}: {reference.SourceError}"));
                logs.Add($"reference inventory captured in project priority order; owned Excel PID {snapshotPid} cleanup confirmed");
                logs.Add("inspected and opened workbook copy SHA256 " + inputSHA256);
                logs.Add("supervised capture owned cleanup confirmed; forced=" + capture!.ForcedCleanup);
            }
            var manifest = new Dictionary<string, object?>
            {
                ["schema_version"] = 1,
                ["generator"] = "xlflow",
                ["generator_version"] = string.IsNullOrWhiteSpace(args.GeneratorVersion) ? "dev" : args.GeneratorVersion,
                ["catalog_revision"] = catalogRevision,
                ["generated_at"] = DateTimeOffset.UtcNow.ToString("O", CultureInfo.InvariantCulture),
                ["platform"] = "windows",
                ["arch"] = RuntimeInformation.ProcessArchitecture.ToString().ToLowerInvariant(),
                ["libraries"] = manifestLibraries,
            };
            if (inventoryName is not null) { manifest["reference_inventory"] = new { output = inventoryName, sha256 = inventoryDigest }; }
            staged.Commit(manifest);
            publication.Dispose();
            logs.AddRange(staged.Warnings);
            logs.AddRange(publication.Warnings);

            return new BridgeResponse
            {
                RequestId = request.RequestId,
                Command = request.Command,
                Logs = [$"generated {generatedFiles.Count} TypeLib type database file(s)", .. logs],
                Extensions = new Dictionary<string, object?>
                {
                    ["type_db"] = new Dictionary<string, object?>
                    {
                        ["dir"] = outputDir,
                        ["manifest_path"] = Path.Combine(outputDir, "manifest.json"),
                        ["catalog_revision"] = catalogRevision,
                        ["generated_files"] = generatedFiles,
                        ["libraries"] = manifestLibraries,
                        ["publication"] = "generation-v1",
                        ["generation"] = generation,
                        ["reference_capture"] = capture is not null ? "supervised-v2" : null,
                        ["reference_inventory_path"] = inventoryName is not null ? Path.Combine(outputDir, inventoryName) : null,
                        ["reference_inventory_sha256"] = inventoryDigest,
                    },
                },
            };
        }
        catch (Exception ex)
        {
            return BridgeResponse.Failed(request, new BridgeError(
                Code: ex is ReferenceCaptureException captureError ? captureError.Code : "type_db_import_failed",
                Message: ex.Message + (attempt is null ? "" : "; " + string.Join("; ", attempt.Warnings)) + (destination is null ? "" : "; " + string.Join("; ", destination.Warnings)),
                Phase: "type-db-import",
                Source: "xlflow-excel-bridge",
                Details: ex is ReferenceCaptureException detail ? new Dictionary<string, object?> { ["cleanup_confirmed"] = detail.CleanupConfirmed, ["owned_process"] = detail.Owner, ["worker_pid"] = detail.WorkerPid } : null));
        }
    }

    internal static void RemoveStaleGeneratedFiles(string outputDir)
    {
        foreach (var path in Directory.EnumerateFiles(outputDir, "*.generated.json"))
        {
            File.Delete(path);
        }
        var manifestPath = Path.Combine(outputDir, "manifest.json");
        if (File.Exists(manifestPath))
        {
            File.Delete(manifestPath);
        }
        File.Delete(Path.Combine(outputDir, "reference-inventory.json"));
    }

    internal static string GenerationOutputName(string output, string generation)
    {
        const string suffix = ".generated.json";
        return output.EndsWith(suffix, StringComparison.Ordinal)
            ? output[..^suffix.Length] + "." + generation + suffix
            : throw new ArgumentException("TypeLib output must have a generated JSON suffix.", nameof(output));
    }

    internal static ResolvedLibraries ResolveLibraries(string libraries)
    {
        var names = libraries.Split(',', StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries);
        if (names.Length == 0)
        {
            names = ["excel"];
        }
        if (names.Any(name => string.Equals(name, "all", StringComparison.OrdinalIgnoreCase)))
        {
            return new ResolvedLibraries(KnownLibraries.Values.ToList(), BestEffort: true);
        }
        var targets = new List<LibraryTarget>();
        foreach (var name in names)
        {
            if (!KnownLibraries.TryGetValue(name, out var target))
            {
                throw new InvalidOperationException("Unknown TypeLib library: " + name);
            }
            if (!targets.Any(item => string.Equals(item.Name, target.Name, StringComparison.OrdinalIgnoreCase)))
            {
                targets.Add(target);
            }
        }
        return new ResolvedLibraries(targets, BestEffort: false);
    }

    private static TypeLibRegistration? ResolveRegisteredTypeLib(string libID)
    {
        using var root = Registry.ClassesRoot.OpenSubKey(@"TypeLib\" + libID);
        if (root is null)
        {
            return null;
        }
        var version = SelectRegisteredVersion(root.GetSubKeyNames());
        if (version is null) { return null; }
        using var versionKey = root.OpenSubKey($"{version.Value.Major:x}.{version.Value.Minor:x}");
        var locale = SelectRegisteredLocale(versionKey?.GetSubKeyNames() ?? [], name =>
        {
            using var platform = versionKey?.OpenSubKey(name + (Environment.Is64BitProcess ? @"\win64" : @"\win32"));
            return platform?.GetValue(null) is string source && !string.IsNullOrWhiteSpace(source);
        });
        return locale is null ? null : new TypeLibRegistration(libID, version.Value.Major, version.Value.Minor, locale.Value);
    }

    internal static (int Major, int Minor)? SelectRegisteredVersion(IEnumerable<string> names) => names
            .Select(ParseVersion)
            .Where(item => item is not null)
            .OrderByDescending(item => item!.Value.Major)
            .ThenByDescending(item => item!.Value.Minor)
            .FirstOrDefault();

    internal static int? SelectRegisteredLocale(IEnumerable<string> names, Func<string, bool>? currentPlatform = null) => names
        .Select(name => (Name: name, Locale: int.TryParse(name, NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out var locale) && locale >= 0 ? (int?)locale : null))
        .Where(entry => entry.Locale.HasValue && (currentPlatform?.Invoke(entry.Name) ?? true))
        .Select(entry => entry.Locale).Order().FirstOrDefault();

    internal static (T Result, TypeLibRegistration Registration) ImportFirstAvailable<T>(
        LibraryTarget target,
        Func<string, TypeLibRegistration?> resolveRegistration,
        Func<TypeLibRegistration, T> import)
    {
        Exception? lastImportError = null;
        foreach (var libID in target.LibIDs)
        {
            var registration = resolveRegistration(libID);
            if (registration is null)
            {
                continue;
            }
            try
            {
                return (import(registration), registration);
            }
            catch (Exception ex)
            {
                lastImportError = ex;
            }
        }
        if (lastImportError is not null)
        {
            throw new InvalidOperationException(
                target.Name + " TypeLib could not be loaded from any registered library.",
                lastImportError);
        }
        throw new InvalidOperationException(target.Name + " TypeLib was not found on this machine.");
    }

    internal static (int Major, int Minor)? ParseVersion(string value)
    {
        var parts = value.Split('.', 2);
        if (parts.Length != 2 ||
            !ushort.TryParse(parts[0], NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out var major) ||
            !ushort.TryParse(parts[1], NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out var minor))
        {
            return null;
        }
        return (major, minor);
    }

    internal static T WithRegisteredSource<T>(TypeLibRegistration registration, RegisteredTypeLibSource sources, Func<string, T> import) =>
        sources.Use(registration.Path, registration.LibID, registration.Major, registration.Minor, registration.LCID, approved => import(approved.Path));

    private static Dictionary<string, object?> ImportLibrary(LibraryTarget target, TypeLibRegistration registration) =>
        WithRegisteredSource(registration, RegisteredTypeLibSource.System, source => ImportApprovedLibrary(target, registration, source));

    private static Dictionary<string, object?> ImportApprovedLibrary(LibraryTarget target, TypeLibRegistration registration, string source)
    {
        var guid = Guid.Parse(registration.LibID);
        TypeLibReferenceSnapshot.LoadTypeLibEx(source, 2, out var typeLib);
        try
        {
            typeLib.GetLibAttr(out var libAttrPtr);
            try
            {
                var actual = TypeLibReferenceSnapshot.AttributeIdentity(Marshal.PtrToStructure<TYPELIBATTR>(libAttrPtr));
                if (actual.LibID != guid || actual.Major != registration.Major || actual.Minor != registration.Minor || actual.LCID != registration.LCID)
                { throw new InvalidOperationException("Loaded TypeLib identity does not match the selected reference"); }
            }
            finally { typeLib.ReleaseTLibAttr(libAttrPtr); }
            var audit = new TypeLibValueNameAudit();
            audit.Visit(typeLib);
            var types = new List<Dictionary<string, object?>>();
            var constants = new List<Dictionary<string, object?>>();
            var globals = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            var classIDs = new Dictionary<Guid, string>();
            var count = typeLib.GetTypeInfoCount();
            for (var i = 0; i < count; i++)
            {
                typeLib.GetTypeInfo(i, out var typeInfo);
                typeInfo.GetTypeAttr(out var typeAttrPtr);
                try
                {
                    var attr = Marshal.PtrToStructure<TYPEATTR>(typeAttrPtr);
                    typeInfo.GetDocumentation(MemberIDNil, out var rawName, out var summary, out _, out _);
                    var name = CanonicalTypeName(target.Name, rawName);
                    if (string.IsNullOrWhiteSpace(name))
                    {
                        continue;
                    }
                    if (attr.typekind == TYPEKIND.TKIND_COCLASS && attr.guid != Guid.Empty)
                    {
                        classIDs[attr.guid] = name;
                    }
                    if (attr.typekind == TYPEKIND.TKIND_ENUM)
                    {
                        constants.AddRange(ImportConstants(typeInfo, attr, target.Name, name, audit.RecordFailure));
                        types.Add(new Dictionary<string, object?>
                        {
                            ["name"] = name,
                            ["library"] = target.Name,
                            ["kind"] = "enum",
                            ["summary"] = EmptyToNull(summary),
                            ["confidence"] = "generated",
                            ["source"] = "typelib",
                        });
                        continue;
                    }
                    if (attr.typekind == TYPEKIND.TKIND_MODULE && (attr.wTypeFlags & TYPEFLAGS.TYPEFLAG_FRESTRICTED) == 0)
                    {
                        constants.AddRange(ImportConstants(typeInfo, attr, target.Name, "", audit.RecordFailure));
                        foreach (var global in ImportModuleVariables(typeInfo, attr, target.Name, audit.RecordFailure)) { globals[global.Key] = global.Value; }
                    }
                    if ((attr.wTypeFlags & (TYPEFLAGS.TYPEFLAG_FAPPOBJECT | TYPEFLAGS.TYPEFLAG_FPREDECLID)) != 0 &&
                        (attr.wTypeFlags & TYPEFLAGS.TYPEFLAG_FRESTRICTED) == 0)
                    { globals[rawName] = name; }

                    var type = new Dictionary<string, object?>
                    {
                        ["name"] = name,
                        ["library"] = target.Name,
                        ["kind"] = TypeKind(attr.typekind),
                        ["global_namespace"] = attr.typekind == TYPEKIND.TKIND_MODULE && (attr.wTypeFlags & TYPEFLAGS.TYPEFLAG_FRESTRICTED) == 0,
                        ["summary"] = EmptyToNull(summary),
                        ["confidence"] = "generated",
                        ["source"] = "typelib",
                    };
                    ImportTypeMembers(type, typeInfo, attr, target.Name, audit);
                    types.Add(type);
                }
                finally
                {
                    typeInfo.ReleaseTypeAttr(typeAttrPtr);
                    ExcelBridgeSupport.ReleaseComObject(typeInfo);
                }
            }

            var db = new Dictionary<string, object?>
            {
                ["types"] = types.OrderBy(item => item["name"]).ToArray(),
                ["constants"] = constants.OrderBy(item => item["name"]).ToArray(),
                ["global_values"] = globals,
                ["value_name_guards"] = audit.Names.Select(name => new { name, library = target.Name }).ToArray(),
            };
            var progIDs = DiscoverProgIDs(registration.LibID, classIDs);
            if (progIDs.Count > 0)
            {
                db["progids"] = progIDs;
            }
            return new Dictionary<string, object?>
            {
                ["schema_version"] = 2,
                ["symbols"] = db,
                ["audit"] = new ValueNameAuditResult(audit.Complete, audit.Libraries, audit.Failures),
            };
        }
        finally { ExcelBridgeSupport.ReleaseComObject(typeLib); }
    }

    private static Dictionary<string, string> DiscoverProgIDs(string libID, IReadOnlyDictionary<Guid, string> classIDs)
    {
        return SelectProgIDsForTypeLib(libID, classIDs, EnumerateRegisteredProgIDs());
    }

    internal static Dictionary<string, string> SelectProgIDsForTypeLib(
        string libID,
        IReadOnlyDictionary<Guid, string> classIDs,
        IEnumerable<RegisteredProgID> registrations)
    {
        var outMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        var targetLibID = NormalizeGuid(libID);
        foreach (var registration in registrations)
        {
            if (!string.IsNullOrWhiteSpace(registration.TypeLib) &&
                !string.Equals(NormalizeGuid(registration.TypeLib), targetLibID, StringComparison.OrdinalIgnoreCase))
            {
                continue;
            }
            if (!classIDs.TryGetValue(registration.ClassID, out var typeName) || string.IsNullOrWhiteSpace(typeName))
            {
                continue;
            }
            foreach (var progID in registration.ProgIDs)
            {
                if (!string.IsNullOrWhiteSpace(progID))
                {
                    outMap[progID] = typeName;
                }
            }
        }
        return outMap
            .OrderBy(item => item.Key, StringComparer.OrdinalIgnoreCase)
            .ToDictionary(item => item.Key, item => item.Value, StringComparer.OrdinalIgnoreCase);
    }

    private static IEnumerable<RegisteredProgID> EnumerateRegisteredProgIDs()
    {
        using var clsidRoot = Registry.ClassesRoot.OpenSubKey("CLSID");
        if (clsidRoot is null)
        {
            yield break;
        }
        foreach (var classIDName in clsidRoot.GetSubKeyNames())
        {
            if (!Guid.TryParse(classIDName, out var classID))
            {
                continue;
            }
            using var classKey = clsidRoot.OpenSubKey(classIDName);
            if (classKey is null)
            {
                continue;
            }
            var typeLib = StringValue(classKey.OpenSubKey("TypeLib"));
            var progIDs = new[]
                {
                    StringValue(classKey.OpenSubKey("VersionIndependentProgID")),
                    StringValue(classKey.OpenSubKey("ProgID")),
                }
                .Where(value => !string.IsNullOrWhiteSpace(value))
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToArray();
            if (progIDs.Length == 0)
            {
                continue;
            }
            yield return new RegisteredProgID(classID, typeLib, progIDs);
        }
    }

    private static string StringValue(RegistryKey? key)
    {
        using (key)
        {
            return key?.GetValue(null) as string ?? "";
        }
    }

    private static string NormalizeGuid(string value)
    {
        return Guid.TryParse(value, out var guid) ? guid.ToString("B").ToUpperInvariant() : value.Trim().ToUpperInvariant();
    }

    private static void ImportTypeMembers(Dictionary<string, object?> type, ITypeInfo typeInfo, TYPEATTR attr, string library, TypeLibValueNameAudit audit)
    {
        var members = ImportMembers(typeInfo, attr, library);
        foreach (var failure in members.Failures) { audit.RecordFailure(failure); }
        if (members.Failures.Count > 0) { type["confidence"] = "incomplete"; }
        if (members.DefaultMember is not null)
        {
            type["default_member"] = members.DefaultMember.Name;
            type["default_member_type"] = members.DefaultMember.ReturnType;
        }
        if (members.Properties.Count > 0)
        {
            type["properties"] = members.Properties;
        }
        if (members.Methods.Count > 0)
        {
            type["methods"] = members.Methods;
        }
    }

    private static ImportedMembers ImportMembers(ITypeInfo typeInfo, TYPEATTR attr, string library)
    {
        var properties = new Dictionary<string, Dictionary<string, object?>>(StringComparer.OrdinalIgnoreCase);
        var propertiesWithGetter = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var methods = new Dictionary<string, Dictionary<string, object?>>(StringComparer.OrdinalIgnoreCase);
        var defaultMemberCandidates = new List<DefaultMemberCandidate>();
        var failures = new List<string>();
        for (var i = 0; i < attr.cFuncs; i++)
        {
            var funcDescPtr = IntPtr.Zero;
            try
            {
                typeInfo.GetFuncDesc(i, out funcDescPtr);
                var desc = Marshal.PtrToStructure<FUNCDESC>(funcDescPtr);
                if ((desc.wFuncFlags & FuncFlagRestricted) != 0)
                {
                    continue;
                }
                var names = GetNames(typeInfo, desc.memid, desc.cParams + 1);
                var memberName = names.Length > 0 ? names[0] : "";
                if (string.IsNullOrWhiteSpace(memberName))
                {
                    continue;
                }
                var member = new Dictionary<string, object?>
                {
                    ["name"] = memberName,
                    ["return_type"] = TypeName(typeInfo, desc.elemdescFunc.tdesc, library),
                    ["parameters"] = Parameters(typeInfo, desc, names, library),
                };
                if (desc.memid == DispIDValue)
                {
                    member["default"] = true;
                    if (desc.invkind is INVOKEKIND.INVOKE_FUNC or INVOKEKIND.INVOKE_PROPERTYGET)
                    {
                        defaultMemberCandidates.Add(new DefaultMemberCandidate(memberName, (string)member["return_type"]!));
                    }
                }
                if (desc.invkind is INVOKEKIND.INVOKE_PROPERTYGET or INVOKEKIND.INVOKE_PROPERTYPUT or INVOKEKIND.INVOKE_PROPERTYPUTREF)
                {
                    if (!properties.TryGetValue(memberName, out var property))
                    {
                        property = new Dictionary<string, object?>
                        {
                            ["name"] = memberName,
                        };
                        properties[memberName] = property;
                    }
                    if (desc.memid == DispIDValue)
                    {
                        property["default"] = true;
                    }
                    if (desc.invkind == INVOKEKIND.INVOKE_PROPERTYGET)
                    {
                        property["return_type"] = member["return_type"];
                        property["parameters"] = member["parameters"];
                        property.Remove("write_only");
                        propertiesWithGetter.Add(memberName);
                    }
                    else if (!propertiesWithGetter.Contains(memberName))
                    {
                        property["write_only"] = true;
                    }
                    continue;
                }
                methods[memberName] = member;
            }
            catch (Exception ex) { failures.Add(library + " member " + i + ": " + ex.Message); }
            finally
            {
                if (funcDescPtr != IntPtr.Zero) { typeInfo.ReleaseFuncDesc(funcDescPtr); }
            }
        }
        return new ImportedMembers(
            properties.Values.ToList(),
            methods.Values.ToList(),
            ResolveDefaultMember(defaultMemberCandidates), failures);
    }

    internal static DefaultMemberMetadata? ResolveDefaultMember(IEnumerable<DefaultMemberCandidate> candidates)
    {
        var normalized = candidates
            .Select(candidate => new DefaultMemberCandidate(
                candidate.Name.Trim(),
                candidate.ReturnType.Trim()))
            .Where(candidate => candidate.Name.Length > 0 && candidate.ReturnType.Length > 0)
            .GroupBy(candidate => candidate.Name, StringComparer.OrdinalIgnoreCase)
            .Select(group => new
            {
                Name = group
                    .Select(candidate => candidate.Name)
                    .OrderBy(value => value, StringComparer.Ordinal)
                    .First(),
                ReturnTypes = group
                    .Select(candidate => candidate.ReturnType)
                    .Distinct(StringComparer.OrdinalIgnoreCase)
                    .OrderBy(value => value, StringComparer.Ordinal)
                    .ToArray(),
            })
            .OrderBy(candidate => candidate.Name, StringComparer.OrdinalIgnoreCase)
            .ThenBy(candidate => candidate.Name, StringComparer.Ordinal)
            .ToArray();
        if (normalized.Length != 1 || normalized[0].ReturnTypes.Length != 1)
        {
            return null;
        }
        return new DefaultMemberMetadata(normalized[0].Name, normalized[0].ReturnTypes[0]);
    }

    internal static Dictionary<string, string> ImportModuleVariables(ITypeInfo typeInfo, TYPEATTR attr, string library, Action<string>? onFailure = null)
    {
        var globals = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        if (attr.typekind != TYPEKIND.TKIND_MODULE || (attr.wTypeFlags & TYPEFLAGS.TYPEFLAG_FRESTRICTED) != 0) { return globals; }
        for (var v = 0; v < attr.cVars; v++)
        {
            var varPtr = IntPtr.Zero;
            try
            {
                typeInfo.GetVarDesc(v, out varPtr);
                var variable = Marshal.PtrToStructure<VARDESC>(varPtr);
                if (variable.varkind != VARKIND.VAR_CONST && (variable.wVarFlags & VarFlagRestricted) == 0)
                {
                    typeInfo.GetDocumentation(variable.memid, out var globalName, out _, out _, out _);
                    globals[globalName] = TypeName(typeInfo, variable.elemdescVar.tdesc, library);
                }
            }
            catch (Exception ex) when (ex is COMException or InvalidOperationException)
            { onFailure?.Invoke($"{library} module variable {v}: {ex.Message}"); }
            finally { if (varPtr != IntPtr.Zero) { typeInfo.ReleaseVarDesc(varPtr); } }
        }
        return globals;
    }

    internal static List<Dictionary<string, object?>> ImportConstants(ITypeInfo typeInfo, TYPEATTR attr, string library, string enumName, Action<string>? onFailure = null)
    {
        var constants = new List<Dictionary<string, object?>>();
        if ((attr.wTypeFlags & TYPEFLAGS.TYPEFLAG_FRESTRICTED) != 0) { return constants; }
        for (var i = 0; i < attr.cVars; i++)
        {
            var varDescPtr = IntPtr.Zero;
            try
            {
                typeInfo.GetVarDesc(i, out varDescPtr);
                var desc = Marshal.PtrToStructure<VARDESC>(varDescPtr);
                if (desc.varkind != VARKIND.VAR_CONST || (desc.wVarFlags & VarFlagRestricted) != 0)
                {
                    continue;
                }
                typeInfo.GetDocumentation(desc.memid, out var name, out var summary, out _, out _);
                if (string.IsNullOrWhiteSpace(name))
                {
                    continue;
                }
                constants.Add(new Dictionary<string, object?>
                {
                    ["name"] = name,
                    ["library"] = library,
                    ["kind"] = "constant",
                    ["type"] = TypeName(typeInfo, desc.elemdescVar.tdesc, library),
                    ["value"] = ConstantValue(desc),
                    ["enum_group"] = enumName.Contains('.') ? enumName[(enumName.LastIndexOf('.') + 1)..] : enumName,
                    ["summary"] = EmptyToNull(summary),
                });
            }
            catch (Exception ex) when (ex is COMException or InvalidOperationException)
            { onFailure?.Invoke($"{library} constant {i}: {ex.Message}"); }
            finally
            {
                if (varDescPtr != IntPtr.Zero) { typeInfo.ReleaseVarDesc(varDescPtr); }
            }
        }
        return constants;
    }

    private static List<Dictionary<string, object?>> Parameters(ITypeInfo typeInfo, FUNCDESC desc, string[] names, string library)
    {
        var parameters = new List<Dictionary<string, object?>>();
        var elemSize = Marshal.SizeOf<ELEMDESC>();
        for (var i = 0; i < desc.cParams; i++)
        {
            var ptr = IntPtr.Add(desc.lprgelemdescParam, i * elemSize);
            var elem = Marshal.PtrToStructure<ELEMDESC>(ptr);
            var paramName = names.Length > i + 1 && !string.IsNullOrWhiteSpace(names[i + 1])
                ? names[i + 1]
                : "Arg" + (i + 1).ToString(CultureInfo.InvariantCulture);
            var isParamArray = desc.cParamsOpt < 0 && i == desc.cParams - 1;
            var optionalByPosition = desc.cParamsOpt > 0 && i >= desc.cParams - desc.cParamsOpt;
            parameters.Add(new Dictionary<string, object?>
            {
                ["name"] = paramName,
                ["type"] = TypeName(typeInfo, elem.tdesc, library),
                ["optional"] = isParamArray || optionalByPosition || (elem.desc.paramdesc.wParamFlags & PARAMFLAG.PARAMFLAG_FOPT) != 0,
                ["param_array"] = isParamArray ? true : null,
            });
        }
        return parameters;
    }

    private static string[] GetNames(ITypeInfo typeInfo, int memid, int count)
    {
        var names = new string[Math.Max(1, count)];
        typeInfo.GetNames(memid, names, names.Length, out var actual);
        return names.Take(actual).Where(name => !string.IsNullOrWhiteSpace(name)).ToArray();
    }

    private static string TypeName(ITypeInfo typeInfo, TYPEDESC desc, string library)
    {
        var vt = desc.vt;
        if (vt == VariantTypePtr || vt == VariantTypeSafeArray)
        {
            var nested = Marshal.PtrToStructure<TYPEDESC>(desc.lpValue);
            return TypeName(typeInfo, nested, library);
        }
        if (vt == VariantTypeUserDefined)
        {
            var href = unchecked((int)desc.lpValue.ToInt64());
            typeInfo.GetRefTypeInfo(href, out var refTypeInfo);
            refTypeInfo.GetDocumentation(MemberIDNil, out var rawName, out _, out _, out _);
            refTypeInfo.GetContainingTypeLib(out var containingTypeLib, out _);
            containingTypeLib.GetDocumentation(MemberIDNil, out var containingLibrary, out _, out _, out _);
            return CanonicalTypeName(string.IsNullOrWhiteSpace(containingLibrary) ? library : containingLibrary, rawName);
        }
        return vt switch
        {
            0 => "",
            1 => "Null",
            2 => "Integer",
            3 => "Long",
            4 => "Single",
            5 => "Double",
            6 => "Currency",
            7 => "Date",
            8 => "String",
            9 => "Object",
            10 => "Error",
            11 => "Boolean",
            12 => "Variant",
            13 => "Object",
            14 => "Decimal",
            16 => "Byte",
            17 => "Byte",
            18 => "Integer",
            19 => "Long",
            20 => "LongLong",
            21 => "LongLong",
            22 => "Long",
            23 => "Long",
            24 => "",
            25 => "HRESULT",
            _ => "Variant",
        };
    }

    internal static string CanonicalTypeName(string library, string rawName)
    {
        rawName = rawName.Trim();
        while (rawName.StartsWith('_'))
        {
            rawName = rawName[1..];
        }
        if (rawName.Length == 0)
        {
            return "";
        }
        return rawName.Contains('.') ? rawName : library + "." + rawName;
    }

    private static string TypeKind(TYPEKIND kind)
    {
        return kind switch
        {
            TYPEKIND.TKIND_DISPATCH => "interface",
            TYPEKIND.TKIND_INTERFACE => "interface",
            TYPEKIND.TKIND_COCLASS => "class",
            TYPEKIND.TKIND_RECORD => "record",
            TYPEKIND.TKIND_ALIAS => "alias",
            TYPEKIND.TKIND_MODULE => "module",
            TYPEKIND.TKIND_UNION => "union",
            _ => "type",
        };
    }

    private static string? EmptyToNull(string value)
    {
        return string.IsNullOrWhiteSpace(value) ? null : value;
    }

    private static string ConstantValue(VARDESC desc)
    {
        if (desc.varkind != VARKIND.VAR_CONST || desc.desc.lpvarValue == IntPtr.Zero)
        {
            return "";
        }
        try
        {
            var value = Marshal.GetObjectForNativeVariant(desc.desc.lpvarValue);
            return Convert.ToString(value, CultureInfo.InvariantCulture) ?? "";
        }
        catch
        {
            return "";
        }
    }

    internal sealed record LibraryTarget(string Name, IReadOnlyList<string> LibIDs, string Output, TypeLibRegistration? Registration = null, int? ReferenceIndex = null)
    {
        internal string LibID => LibIDs[0];
    }

    internal sealed record ResolvedLibraries(List<LibraryTarget> Targets, bool BestEffort);

    internal sealed record TypeLibRegistration(string LibID, int Major, int Minor, int LCID, string? Path = null);
    private sealed record ValueNameAuditResult(bool Complete, IReadOnlyList<string> Libraries, IReadOnlyList<string> Failures);

    internal sealed record DefaultMemberCandidate(string Name, string ReturnType);

    internal sealed record DefaultMemberMetadata(string Name, string ReturnType);

    private sealed record ImportedMembers(
        List<Dictionary<string, object?>> Properties,
        List<Dictionary<string, object?>> Methods,
        DefaultMemberMetadata? DefaultMember,
        IReadOnlyList<string> Failures);
}

public sealed record TypeDbImportArguments(string OutputDir, string GeneratorVersion, int CatalogRevision, string Libraries, string ReferenceWorkbook = "");

internal sealed record RegisteredProgID(Guid ClassID, string TypeLib, IReadOnlyList<string> ProgIDs);
