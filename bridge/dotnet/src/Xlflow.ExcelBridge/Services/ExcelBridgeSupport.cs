using System.Diagnostics;
using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Text.Json;

namespace Xlflow.ExcelBridge.Services;

internal static class BridgePayload
{
    public static bool HasProperty(JsonElement payload, string name)
    {
        if (payload.ValueKind != JsonValueKind.Object)
        {
            return false;
        }

        foreach (var property in payload.EnumerateObject())
        {
            if (string.Equals(property.Name, name, StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }
        }

        return false;
    }

    public static string? GetString(JsonElement payload, string name)
    {
        if (payload.ValueKind != JsonValueKind.Object)
        {
            return null;
        }

        foreach (var property in payload.EnumerateObject())
        {
            if (!string.Equals(property.Name, name, StringComparison.OrdinalIgnoreCase))
            {
                continue;
            }

            return property.Value.ValueKind switch
            {
                JsonValueKind.Null => null,
                JsonValueKind.String => property.Value.GetString(),
                _ => property.Value.ToString(),
            };
        }

        return null;
    }

    public static bool GetBool(JsonElement payload, string name, bool defaultValue = false)
    {
        var value = GetString(payload, name);
        return bool.TryParse(value, out var parsed) ? parsed : defaultValue;
    }

    public static int GetInt(JsonElement payload, string name, int defaultValue = 0)
    {
        var value = GetString(payload, name);
        return int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var parsed) ? parsed : defaultValue;
    }

    public static int? GetNullableInt(JsonElement payload, string name)
    {
        var value = GetString(payload, name);
        return int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var parsed) ? parsed : null;
    }

    public static IReadOnlySet<int> GetIntSet(JsonElement payload, string name)
    {
        if (payload.ValueKind != JsonValueKind.Object)
        {
            return new HashSet<int>();
        }

        foreach (var property in payload.EnumerateObject())
        {
            if (!string.Equals(property.Name, name, StringComparison.OrdinalIgnoreCase))
            {
                continue;
            }

            if (property.Value.ValueKind == JsonValueKind.Array)
            {
                return ParseIntSet(property.Value);
            }
            if (property.Value.ValueKind == JsonValueKind.String)
            {
                try
                {
                    using var json = JsonDocument.Parse(property.Value.GetString() ?? "");
                    return json.RootElement.ValueKind == JsonValueKind.Array
                        ? ParseIntSet(json.RootElement)
                        : new HashSet<int>();
                }
                catch (JsonException)
                {
                    return new HashSet<int>();
                }
            }

            return new HashSet<int>();
        }

        return new HashSet<int>();
    }

    private static HashSet<int> ParseIntSet(JsonElement array)
    {
        return array.EnumerateArray()
            .Select(item => item.ValueKind == JsonValueKind.Number && item.TryGetInt32(out var number)
                ? number
                : int.TryParse(item.ToString(), NumberStyles.Integer, CultureInfo.InvariantCulture, out number)
                    ? number
                    : 0)
            .Where(number => number > 0)
            .ToHashSet();
    }
}

internal sealed record SessionMetadata(
    long Hwnd,
    int Pid,
    string WorkbookPath,
    string Owner = "managed",
    bool Poisoned = false,
    string PoisonedAt = "",
    string PoisonReason = "",
    string HResult = "",
    string LastCommand = "",
    bool DiscardUnsavedChanges = false,
    string SessionId = "");

internal sealed record ExcelSessionAttachment(object Excel, object Workbook, string SessionMode);

internal sealed record ExcelProcessInfo(int ProcessId, bool? HasWorkbook);

internal sealed record OwnedExcelProcess(int ProcessId, DateTime? StartTime = null)
{
    public static OwnedExcelProcess None { get; } = new(0);
}

internal sealed record OracleCleanupProcessDiagnostic(
    int ProcessId,
    DateTime? StartTime,
    bool ExitConfirmed,
    string OwnershipBasis);

internal sealed record OracleCleanupDiagnostics(
    bool Confirmed,
    IReadOnlyList<OracleCleanupProcessDiagnostic> OwnedProcesses,
    IReadOnlyList<OracleCleanupProcessDiagnostic> ConcurrentProcesses,
    int DrainAttempts,
    int RemainingWindows,
    int RemainingProcesses,
    string? FailureStage)
{
    public static OracleCleanupDiagnostics NotAttempted { get; } = new(
        true,
        Array.Empty<OracleCleanupProcessDiagnostic>(),
        Array.Empty<OracleCleanupProcessDiagnostic>(),
        0,
        0,
        0,
        null);
}

internal sealed class SessionPoisonedException(SessionMetadata metadata)
    : InvalidOperationException("xlflow session is poisoned after an unsafe workbook or Excel COM failure")
{
    public SessionMetadata Metadata { get; } = metadata;
}

internal sealed record ComFailureInfo(bool Fatal, string HResult, int Number, string Message);

[SuppressMessage("Interoperability", "CA1416:Validate platform compatibility", Justification = "The .NET bridge only runs on Windows with Excel COM automation.")]
[SuppressMessage("Design", "CA1031:Do not catch general exception types", Justification = "Bridge support intentionally treats COM inspection as best-effort and normalizes failures to null/false or structured bridge errors.")]
[SuppressMessage("Performance", "CA1859:Use concrete types when possible for improved performance", Justification = "These helpers favor simple iteration-focused signatures.")]
internal static class ExcelBridgeSupport
{
    private const int ObjIdNativeOm = unchecked((int)0xFFFFFFF0);
    private static readonly TimeSpan OracleProcessExitBudget = TimeSpan.FromMilliseconds(11_500);
    private static readonly TimeSpan OracleCleanupDrainBudget = TimeSpan.FromSeconds(45);
    private static readonly Guid DispatchGuid = new("00020400-0000-0000-C000-000000000046");
    internal static CultureInfo ComInvokeCulture => CultureInfo.CurrentCulture;

    public static string NormalizePath(string path)
    {
        return Path.GetFullPath(path);
    }

    public static bool PathsEqual(string left, string right)
    {
        return string.Equals(NormalizePath(left), NormalizePath(right), StringComparison.OrdinalIgnoreCase);
    }

    public static SessionMetadata? ReadSessionMetadata(string metadataPath)
    {
        if (string.IsNullOrWhiteSpace(metadataPath) || !File.Exists(metadataPath))
        {
            return null;
        }

        using var json = JsonDocument.Parse(File.ReadAllText(metadataPath));
        var root = json.RootElement;
        var hwnd = TryGetInt64(root, "hwnd");
        var pid = TryGetInt32(root, "pid");
        var workbookPath = BridgePayload.GetString(root, "workbook_path") ?? "";
        var owner = BridgePayload.GetString(root, "owner") ?? "managed";
        if (string.IsNullOrWhiteSpace(owner))
        {
            owner = "managed";
        }
        var poisoned = TryGetBool(root, "poisoned");
        var poisonedAt = BridgePayload.GetString(root, "poisoned_at") ?? "";
        var poisonReason = BridgePayload.GetString(root, "poison_reason") ?? "";
        var hResult = BridgePayload.GetString(root, "h_result") ?? "";
        var lastCommand = BridgePayload.GetString(root, "last_command") ?? "";
        var discardUnsavedChanges = TryGetBool(root, "discard_unsaved_changes");
        var sessionId = BridgePayload.GetString(root, "session_id") ?? "";
        return new SessionMetadata(hwnd, pid, workbookPath, owner, poisoned, poisonedAt, poisonReason, hResult, lastCommand, discardUnsavedChanges, sessionId);
    }

    public static void WriteSessionMetadata(string metadataPath, object excel, string workbookPath, string owner = "managed", string? sessionId = null)
    {
        if (string.IsNullOrWhiteSpace(metadataPath))
        {
            return;
        }

        // Callers that rewrite metadata for a continuing session (session save)
        // pass the existing session id; session-establishing paths (start,
        // attach) leave it null so a fresh identity is issued.
        sessionId = string.IsNullOrWhiteSpace(sessionId)
            ? Guid.NewGuid().ToString("N")
            : sessionId;

        var parent = Path.GetDirectoryName(metadataPath);
        if (!string.IsNullOrWhiteSpace(parent))
        {
            Directory.CreateDirectory(parent);
        }

        var payload = new Dictionary<string, object?>
        {
            ["hwnd"] = GetExcelMainHwnd(excel),
            ["pid"] = GetExcelProcessId(excel),
            ["workbook_path"] = NormalizePath(workbookPath),
            ["owner"] = string.IsNullOrWhiteSpace(owner) ? "managed" : owner,
            ["session_id"] = sessionId,
        };

        File.WriteAllText(metadataPath, JsonSerializer.Serialize(payload));
    }

    public static void MarkSessionPoisoned(
        string metadataPath,
        string workbookPath,
        string reason,
        string hResult,
        string lastCommand,
        bool discardUnsavedChanges = false)
    {
        if (string.IsNullOrWhiteSpace(metadataPath))
        {
            return;
        }

        var metadata = ReadSessionMetadata(metadataPath);
        if (metadata is null)
        {
            return;
        }

        workbookPath = NormalizePath(workbookPath);
        if (!string.IsNullOrWhiteSpace(metadata.WorkbookPath) && !PathsEqual(metadata.WorkbookPath, workbookPath))
        {
            return;
        }

        var parent = Path.GetDirectoryName(metadataPath);
        if (!string.IsNullOrWhiteSpace(parent))
        {
            Directory.CreateDirectory(parent);
        }

        var payload = new Dictionary<string, object?>
        {
            ["hwnd"] = metadata.Hwnd,
            ["pid"] = metadata.Pid,
            ["workbook_path"] = string.IsNullOrWhiteSpace(metadata.WorkbookPath) ? workbookPath : NormalizePath(metadata.WorkbookPath),
            ["owner"] = string.IsNullOrWhiteSpace(metadata.Owner) ? "managed" : metadata.Owner,
            ["poisoned"] = true,
            ["poisoned_at"] = DateTimeOffset.UtcNow.ToString("O", CultureInfo.InvariantCulture),
            ["poison_reason"] = reason,
            ["h_result"] = hResult,
            ["last_command"] = lastCommand,
            ["discard_unsaved_changes"] = discardUnsavedChanges,
            ["session_id"] = metadata.SessionId,
        };

        File.WriteAllText(metadataPath, JsonSerializer.Serialize(payload));
    }

    public static void DeleteSessionMetadata(string metadataPath)
    {
        if (!string.IsNullOrWhiteSpace(metadataPath) && File.Exists(metadataPath))
        {
            File.Delete(metadataPath);
        }
    }

    public static bool SessionMetadataMatchesWorkbook(string metadataPath, string workbookPath)
    {
        var metadata = ReadSessionMetadata(metadataPath);
        if (metadata is null || string.IsNullOrWhiteSpace(metadata.WorkbookPath))
        {
            return false;
        }

        return PathsEqual(metadata.WorkbookPath, workbookPath);
    }

    public static ExcelSessionAttachment AttachToSessionWorkbook(string workbookPath, string metadataPath, bool useSession)
    {
        workbookPath = NormalizePath(workbookPath);

        if (useSession)
        {
            ThrowIfSessionPoisoned(metadataPath, workbookPath);
            var metadata = ReadSessionMetadata(metadataPath);
            var sessionMode = string.Equals(metadata?.Owner, "external", StringComparison.OrdinalIgnoreCase) ? "external" : "explicit";
            var excel = RunPhase("get_session_excel", () => GetSessionExcel(metadataPath))
                ?? throw new InvalidOperationException("xlflow session is not running");
            var workbook = RunPhase("get_session_workbook", () => GetOpenWorkbook(excel, workbookPath));
            return new ExcelSessionAttachment(excel, workbook, sessionMode);
        }

        if (SessionMetadataMatchesWorkbook(metadataPath, workbookPath))
        {
            ThrowIfSessionPoisoned(metadataPath, workbookPath);
            var metadata = ReadSessionMetadata(metadataPath);
            var sessionMode = string.Equals(metadata?.Owner, "external", StringComparison.OrdinalIgnoreCase) ? "external" : "auto";
            var excel = RunPhase("get_auto_session_excel", () => GetExcelFromSessionMetadata(metadataPath));
            if (excel is not null)
            {
                try
                {
                    var workbook = RunPhase("get_auto_session_workbook", () => GetOpenWorkbook(excel, workbookPath));
                    return new ExcelSessionAttachment(excel, workbook, sessionMode);
                }
                catch
                {
                    ReleaseComObject(excel);
                }
            }
        }

        throw new InvalidOperationException("no matching xlflow session workbook is running; run xlflow session start or use the configured workbook session");
    }

    public static void ThrowIfSessionPoisoned(string metadataPath, string workbookPath)
    {
        var metadata = ReadSessionMetadata(metadataPath);
        if (metadata is null || !metadata.Poisoned)
        {
            return;
        }

        if (!string.IsNullOrWhiteSpace(metadata.WorkbookPath) && !PathsEqual(metadata.WorkbookPath, workbookPath))
        {
            return;
        }

        throw new SessionPoisonedException(metadata);
    }

    public static ExcelSessionAttachment OpenWorkbookDirect(string workbookPath, bool visible, bool disableAutomationMacros = true)
    {
        workbookPath = NormalizePath(workbookPath);

        if (!IsExcelFile(workbookPath))
        {
            throw new InvalidOperationException($"bridge_file_not_openable: File does not appear to be an Excel workbook: {workbookPath}");
        }

        var excelType = Type.GetTypeFromProgID("Excel.Application")
            ?? throw new InvalidOperationException("Excel.Application COM class is not registered");
        var excel = Activator.CreateInstance(excelType)
            ?? throw new InvalidOperationException("Failed to create Excel.Application COM instance");

        try
        {
            ConfigureExcelForAutomation(excel, visible, disableAutomationMacros);
            dynamic app = excel;
            object workbook = app.Workbooks.Open(workbookPath);
            return new ExcelSessionAttachment(excel, workbook, "none");
        }
        catch (InvalidOperationException)
        {
            ReleaseComObject(excel);
            throw;
        }
        catch (Exception ex)
        {
            ReleaseComObject(excel);
            var detail = UnwrapComErrorMessage(ex);
            throw new InvalidOperationException($"bridge_file_not_openable: {detail}", ex);
        }
    }

    public static ExcelSessionAttachment AttachToAlreadyOpenWorkbook(string workbookPath)
    {
        workbookPath = NormalizePath(workbookPath);
        string? activePath = null;

        var running = TryGetRunningExcelApplication();
        if (running is not null)
        {
            if (TryGetMatchingOpenWorkbook(running, workbookPath, out var workbook))
            {
                return new ExcelSessionAttachment(running, workbook!, "external");
            }
            activePath ??= TryGetActiveWorkbookPath(running);
            ReleaseComObject(running);
        }

        var foreground = TryGetForegroundExcel();
        if (foreground is not null)
        {
            if (TryGetMatchingOpenWorkbook(foreground, workbookPath, out var workbook))
            {
                return new ExcelSessionAttachment(foreground, workbook!, "external");
            }
            activePath ??= TryGetActiveWorkbookPath(foreground);
            ReleaseComObject(foreground);
        }

        foreach (var process in GetExcelProcesses())
        {
            var excel = TryGetExcelByProcessId(process.ProcessId);
            if (excel is null)
            {
                continue;
            }

            if (TryGetMatchingOpenWorkbook(excel, workbookPath, out var workbook))
            {
                return new ExcelSessionAttachment(excel, workbook!, "external");
            }

            activePath ??= TryGetActiveWorkbookPath(excel);
            ReleaseComObject(excel);
        }

        if (!string.IsNullOrWhiteSpace(activePath))
        {
            throw new InvalidOperationException("active_workbook_mismatch: Active workbook does not match configured workbook: " + activePath);
        }

        throw new InvalidOperationException("active_workbook_not_found: No open Excel workbook matches the configured workbook.");
    }

    private static bool TryGetMatchingOpenWorkbook(object excel, string workbookPath, out object? workbook)
    {
        try
        {
            workbook = GetOpenWorkbook(excel, workbookPath);
            return true;
        }
        catch
        {
            workbook = null;
            return false;
        }
    }

    private static string? TryGetActiveWorkbookPath(object excel)
    {
        object? workbook = null;
        try
        {
            workbook = TryGetActiveWorkbook(excel);
            return TryGetWorkbookFullName(workbook);
        }
        catch
        {
            return null;
        }
        finally
        {
            ReleaseComObject(workbook);
        }
    }

    private static void ConfigureExcelForAutomation(object excel, bool visible, bool disableAutomationMacros)
    {
        dynamic app = excel;
        app.Visible = visible;
        app.DisplayAlerts = false;
        app.EnableEvents = false;
        try
        {
            app.AutomationSecurity = disableAutomationMacros ? 3 : 1;
        }
        catch
        {
            // best-effort: some hosts may not expose AutomationSecurity
        }
    }

    public static bool IsExcelFile(string path)
    {
        if (!File.Exists(path))
        {
            return false;
        }

        var ext = Path.GetExtension(path).ToLowerInvariant();
        return ext is ".xlsm" or ".xlsx" or ".xls" or ".xlt" or ".xla" or ".xlam" or ".xlsb" or ".xltx" or ".xltm";
    }

    private static string UnwrapComErrorMessage(Exception ex)
    {
        if (ex.InnerException is not null)
        {
            return $"{ex.Message} ({ex.InnerException.Message})";
        }
        return ex.Message;
    }

    public static object? GetSessionExcel(string metadataPath)
    {
        var excel = GetExcelFromSessionMetadata(metadataPath);
        if (excel is not null)
        {
            return excel;
        }
        return null;
    }

    public static object? GetExcelFromSessionMetadata(string metadataPath)
    {
        return GetExcelFromSessionMetadata(ReadSessionMetadata(metadataPath));
    }

    private static object? GetExcelFromSessionMetadata(SessionMetadata? metadata)
    {
        if (metadata is null)
        {
            return null;
        }

        var running = TryGetRunningExcelApplication();
        if (running is not null)
        {
            try
            {
                _ = GetOpenWorkbook(running, metadata.WorkbookPath);
                return running;
            }
            catch
            {
                ReleaseComObject(running);
            }
        }

        if (metadata.Hwnd != 0)
        {
            var excel = TryGetExcelByHwnd(metadata.Hwnd);
            if (excel is not null)
            {
                return excel;
            }
        }

        if (metadata.Pid > 0)
        {
            return TryGetExcelByProcessId(metadata.Pid);
        }

        return null;
    }

    public static object GetOpenWorkbook(object excel, string workbookPath)
    {
        workbookPath = NormalizePath(workbookPath);
        object? workbooks = null;
        try
        {
            dynamic app = excel;
            workbooks = (object)app.Workbooks;
            dynamic books = workbooks;
            var count = ToInt(books.Count);
            for (var index = 1; index <= count; index++)
            {
                object? candidate = null;
                var matched = false;
                try
                {
                    candidate = (object)books.Item(index);
                    if (WorkbookPathMatches(candidate, workbookPath))
                    {
                        matched = true;
                        return candidate!;
                    }
                }
                finally
                {
                    if (!matched)
                    {
                        ReleaseComObject(candidate);
                    }
                }
            }

            object? directCandidate = null;
            var directMatched = false;
            try
            {
                directCandidate = (object)books.Item(Path.GetFileName(workbookPath));
                if (WorkbookPathMatches(directCandidate, workbookPath))
                {
                    directMatched = true;
                    return directCandidate!;
                }
            }
            catch
            {
                // Some workbook types, including add-ins, may not be available
                // through normal enumeration. If direct lookup fails, preserve the
                // same not-open behavior as the enumeration path.
            }
            finally
            {
                if (!directMatched)
                {
                    ReleaseComObject(directCandidate);
                }
            }
        }
        finally
        {
            ReleaseComObject(workbooks);
        }

        throw new InvalidOperationException($"xlflow session workbook is not open: {workbookPath}");
    }

    private static bool WorkbookPathMatches(object? workbook, string workbookPath)
    {
        if (workbook is null)
        {
            return false;
        }

        try
        {
            dynamic workbookObject = workbook;
            var fullName = (string?)workbookObject.FullName;
            return !string.IsNullOrWhiteSpace(fullName) && PathsEqual(fullName, workbookPath);
        }
        catch
        {
            return false;
        }
    }

    public static bool TryGetWorkbookDirtyState(object workbook, out bool dirty)
    {
        try
        {
            dynamic wb = workbook;
            dirty = !Convert.ToBoolean(wb.Saved, CultureInfo.InvariantCulture);
            return true;
        }
        catch
        {
            dirty = false;
            return false;
        }
    }

    public static bool? GetWorkbookStateByProcessId(int processId)
    {
        if (processId <= 0)
        {
            return null;
        }

        var sawWorkbookFreeState = false;
        foreach (var hwnd in GetWindowsForProcess(processId))
        {
            foreach (var candidateHwnd in EnumerateWindowAndChildren(hwnd))
            {
                var excel = TryGetExcelFromWindow(candidateHwnd);
                if (excel is null)
                {
                    continue;
                }

                object? workbooks = null;
                try
                {
                    workbooks = Get(excel, "Workbooks");
                    if (ToInt(Get(workbooks!, "Count")) > 0)
                    {
                        return true;
                    }

                    sawWorkbookFreeState = true;
                }
                catch
                {
                    // ignore inaccessible candidate
                }
                finally
                {
                    ReleaseComObject(workbooks);
                    ReleaseComObject(excel);
                }
            }
        }

        return sawWorkbookFreeState ? false : null;
    }

    public static List<ExcelProcessInfo> GetExcelProcesses(IReadOnlySet<int>? skipWorkbookProbePids = null)
    {
        return Process.GetProcessesByName("EXCEL")
            .Select(process =>
            {
                try
                {
                    return new ExcelProcessInfo(
                        process.Id,
                        ShouldProbeWorkbook(process.Id, skipWorkbookProbePids)
                            ? GetWorkbookStateByProcessId(process.Id)
                            : null);
                }
                finally
                {
                    process.Dispose();
                }
            })
            .OrderBy(process => process.ProcessId)
            .ToList();
    }

    internal static bool ShouldProbeWorkbook(int processId, IReadOnlySet<int>? skipWorkbookProbePids)
    {
        return skipWorkbookProbePids is null || !skipWorkbookProbePids.Contains(processId);
    }

    public static object? TryGetExcelByProcessId(int processId)
    {
        if (processId <= 0)
        {
            return null;
        }

        foreach (var hwnd in GetWindowsForProcess(processId))
        {
            foreach (var candidateHwnd in EnumerateWindowAndChildren(hwnd))
            {
                var excel = TryGetExcelFromWindow(candidateHwnd);
                if (excel is not null)
                {
                    return excel;
                }
            }
        }

        return null;
    }

    public static object? TryGetExcelByHwnd(long hwnd)
    {
        if (hwnd == 0)
        {
            return null;
        }

        foreach (var candidateHwnd in EnumerateWindowAndChildren(new IntPtr(hwnd)))
        {
            var excel = TryGetExcelFromWindow(candidateHwnd);
            if (excel is not null)
            {
                return excel;
            }
        }

        return null;
    }

    public static long GetExcelMainHwnd(object excel)
    {
        try
        {
            return Convert.ToInt64(Get(excel, "Hwnd"), CultureInfo.InvariantCulture);
        }
        catch
        {
            return 0;
        }
    }

    public static int GetExcelProcessId(object excel)
    {
        var hwnd = GetExcelMainHwnd(excel);
        if (hwnd == 0)
        {
            return 0;
        }
        _ = NativeMethods.GetWindowThreadProcessId(new IntPtr(hwnd), out var processId);
        return processId;
    }

    public static string GetProcessBitness(int processId)
    {
        try
        {
            using var process = Process.GetProcessById(processId);
            if (!NativeMethods.IsWow64Process2(process.Handle, out var processMachine, out var nativeMachine))
            {
                return "unknown";
            }

            const ushort imageFileMachineI386 = 0x014c;
            const ushort imageFileMachineAmd64 = 0x8664;
            const ushort imageFileMachineArm64 = 0xAA64;
            var machine = processMachine != 0 ? processMachine : nativeMachine;
            return machine switch
            {
                imageFileMachineI386 => "x86",
                imageFileMachineAmd64 => "x64",
                imageFileMachineArm64 => "arm64",
                _ => "unknown",
            };
        }
        catch
        {
            return "unknown";
        }
    }

    public static string GetRangeAddress(object range)
    {
        try
        {
            dynamic dyn = range;
            return Convert.ToString(dyn.Address(false, false, 1, false), CultureInfo.InvariantCulture) ?? "";
        }
        catch
        {
            return "";
        }
    }

    public static string? TryGetCellText(object? cell)
    {
        if (cell is null)
        {
            return null;
        }

        try
        {
            dynamic dyn = cell;
            var text = Convert.ToString(dyn.Text, CultureInfo.InvariantCulture);
            return string.IsNullOrWhiteSpace(text) ? null : text;
        }
        catch
        {
            return null;
        }
    }

    public static object? TryGetCellValue(object? cell)
    {
        if (cell is null)
        {
            return null;
        }

        try
        {
            dynamic dyn = cell;
            return NormalizeCellValue(dyn.Value2);
        }
        catch
        {
            return null;
        }
    }

    public static string? TryGetFormula(object? cell)
    {
        if (cell is null)
        {
            return null;
        }

        try
        {
            dynamic dyn = cell;
            var formula = Convert.ToString(dyn.Formula, CultureInfo.InvariantCulture);
            if (string.IsNullOrWhiteSpace(formula) || !formula.StartsWith('='))
            {
                return null;
            }

            return formula;
        }
        catch
        {
            return null;
        }
    }

    public static object? NormalizeCellValue(object? value)
    {
        return value switch
        {
            null => null,
            DBNull => null,
            string text => text,
            bool boolean => boolean,
            byte number => number,
            short number => number,
            int number => number,
            long number => number,
            float number => number,
            double number => number,
            decimal number => number,
            DateTime dateTime => dateTime.ToString("O", CultureInfo.InvariantCulture),
            _ => value is Array ? value.ToString() : value,
        };
    }

    public static bool VisibleToBool(object? value)
    {
        try
        {
            return Convert.ToInt32(value, CultureInfo.InvariantCulture) == -1;
        }
        catch
        {
            return false;
        }
    }

    public static string? ColorToHex(object? value)
    {
        if (value is null)
        {
            return null;
        }

        try
        {
            var color = Convert.ToInt64(value, CultureInfo.InvariantCulture);
            if (color < 0)
            {
                return null;
            }

            var red = color & 255;
            var green = (color >> 8) & 255;
            var blue = (color >> 16) & 255;
            return $"#{red:X2}{green:X2}{blue:X2}";
        }
        catch
        {
            return null;
        }
    }

    public static string BorderStyleName(object? lineStyle, object? weight)
    {
        try
        {
            var line = Convert.ToInt32(lineStyle, CultureInfo.InvariantCulture);
            if (line == -4142)
            {
                return "none";
            }

            return line switch
            {
                -4119 => "double",
                -4115 => "dashed",
                -4118 => "dotted",
                4 => "dashDot",
                5 => "dashDotDot",
                13 => "slantDashDot",
                _ => Convert.ToInt32(weight, CultureInfo.InvariantCulture) switch
                {
                    1 => "hair",
                    2 => "thin",
                    -4138 => "medium",
                    4 => "thick",
                    _ => "thin",
                },
            };
        }
        catch
        {
            return "none";
        }
    }

    public static string? AlignmentName(object? value, string axis)
    {
        try
        {
            var alignment = Convert.ToInt32(value, CultureInfo.InvariantCulture);
            return alignment switch
            {
                -4131 => "left",
                -4108 => "center",
                -4152 => "right",
                -4130 => "justify",
                -4117 => "distributed",
                -4160 when axis == "vertical" => "top",
                -4107 when axis == "vertical" => "bottom",
                _ => null,
            };
        }
        catch
        {
            return null;
        }
    }

    public static string FillType(object? pattern)
    {
        try
        {
            var fill = Convert.ToInt32(pattern, CultureInfo.InvariantCulture);
            return fill switch
            {
                -4142 => "none",
                1 => "solid",
                _ => $"pattern:{fill}",
            };
        }
        catch
        {
            return "none";
        }
    }

    public static object? Get(object comObject, string memberName, params object?[] args)
    {
        return comObject.GetType().InvokeMember(
            memberName,
            System.Reflection.BindingFlags.GetProperty | System.Reflection.BindingFlags.InvokeMethod,
            null,
            comObject,
            args,
            ComInvokeCulture);
    }

    public static object? InvokeMethod(object comObject, string memberName, params object?[] args)
    {
        return comObject.GetType().InvokeMember(
            memberName,
            System.Reflection.BindingFlags.InvokeMethod,
            null,
            comObject,
            args,
            ComInvokeCulture);
    }

    public static object? InvokeViaDynamic(object comObject, string memberName, params object?[] args)
    {
        dynamic dyn = comObject;
        return memberName switch
        {
            "Buttons" => dyn.Buttons(),
            "CopyPicture" => InvokeCopyPicture(dyn, args),
            "Open" => dyn.Open(args[0]),
            "Save" => InvokeWorkbookSave(dyn, comObject),
            "SaveAs" => InvokeWorkbookSaveAs(dyn, comObject, args),
            "SaveCopyAs" => InvokeWorkbookSaveCopyAs(dyn, comObject, args),
            "Import" => dyn.Import(args[0]),
            "Export" => dyn.Export(args[0]),
            "Remove" => dyn.Remove(args[0]),
            "Paste" => InvokePaste(dyn),
            "Close" => args.Length > 0 ? dyn.Close(args[0]) : dyn.Close(),
            "Quit" => dyn.Quit(),
            "DeleteLines" => dyn.DeleteLines(args[0], args[1]),
            "InsertLines" => dyn.InsertLines(args[0], args[1]),
            _ => throw new InvalidOperationException($"Unsupported COM method for dynamic dispatch: {memberName}"),
        };
    }

    private static object? InvokeWorkbookSave(dynamic dyn, object workbook)
    {
        RuntimeInjectionHelper.RemoveTransientRuntimeArtifacts(workbook);
        dyn.Save();
        return null;
    }

    private static object? InvokeWorkbookSaveAs(dynamic dyn, object workbook, object?[] args)
    {
        RuntimeInjectionHelper.RemoveTransientRuntimeArtifacts(workbook);
        switch (args.Length)
        {
            case 1:
                dyn.SaveAs(args[0]);
                return null;
            case 2:
                dyn.SaveAs(args[0], args[1]);
                return null;
            default:
                throw new InvalidOperationException("SaveAs currently supports 1 or 2 arguments.");
        }
    }

    private static object? InvokeWorkbookSaveCopyAs(dynamic dyn, object workbook, object?[] args)
    {
        if (args.Length != 1)
        {
            throw new InvalidOperationException("SaveCopyAs requires exactly 1 argument.");
        }
        RuntimeInjectionHelper.RemoveTransientRuntimeArtifacts(workbook);
        dyn.SaveCopyAs(args[0]);
        return null;
    }

    private static object? InvokeCopyPicture(dynamic dyn, object?[] args)
    {
        switch (args.Length)
        {
            case 0:
                dyn.CopyPicture();
                return null;
            case 1:
                dyn.CopyPicture(args[0]);
                return null;
            case 2:
                dyn.CopyPicture(args[0], args[1]);
                return null;
            default:
                throw new InvalidOperationException("CopyPicture currently supports up to 2 arguments.");
        }
    }

    private static object? InvokePaste(dynamic dyn)
    {
        dyn.Paste();
        return null;
    }

    public static T RunPhase<T>(string phase, Func<T> action)
    {
        try
        {
            return action();
        }
        catch (Exception ex) when (ex is not OperationCanceledException and not SessionPoisonedException)
        {
            throw new InvalidOperationException(
                $"{phase} failed: {FormatExceptionDetail(ex)}",
                ex);
        }
    }

    public static void RunPhase(string phase, Action action)
    {
        RunPhase(phase, () =>
        {
            action();
            return true;
        });
    }

    public static string FormatExceptionDetail(Exception ex)
    {
        if (ex.InnerException is not null)
        {
            if (ex.Message.Contains(ex.InnerException.Message, StringComparison.Ordinal))
            {
                return ex.Message;
            }
            return $"{ex.Message} ({ex.InnerException.Message})";
        }
        return ex.Message;
    }

    public static ComFailureInfo ClassifyComFailure(Exception ex)
    {
        var detail = ex.InnerException ?? ex;
        var number = detail.HResult;
        var hResult = FormatHResult(number);
        return new ComFailureInfo(IsFatalComFailure(number), hResult, number, FormatExceptionDetail(ex));
    }

    public static bool IsFatalComFailure(int number)
    {
        return unchecked((uint)number) switch
        {
            0x800706BE => true, // RPC_S_CALL_FAILED
            0x800706BA => true, // RPC_S_SERVER_UNAVAILABLE
            0x80010108 => true, // RPC_E_DISCONNECTED
            0x80010105 => true, // RPC_E_SERVERFAULT
            0x80010001 => true, // RPC_E_CALL_REJECTED
            _ => false,
        };
    }

    public static string FormatHResult(int number)
    {
        return "0x" + unchecked((uint)number).ToString("X8", CultureInfo.InvariantCulture);
    }

    public static void StabilizeExcelForMacroRun(object excel, string workbookPath, TimeSpan timeout)
    {
        var deadline = DateTime.UtcNow.Add(timeout);
        Exception? lastError = null;
        while (DateTime.UtcNow < deadline)
        {
            try
            {
                var workbook = GetOpenWorkbook(excel, workbookPath);
                try
                {
                    dynamic wb = workbook;
                    wb.Activate();
                }
                catch
                {
                    // Add-in workbooks may not expose a normal visible workbook
                    // window. Lookup succeeded, so activation is only a readiness hint.
                }
                finally
                {
                    ReleaseComObject(workbook);
                }

                dynamic app = excel;
                try
                {
                    _ = app.Ready;
                }
                catch
                {
                    // Some Excel hosts reject Ready during startup; DoEvents and retry below.
                }
                TryDoEvents(excel);
                PumpWaitingMessages();
                return;
            }
            catch (Exception ex)
            {
                lastError = ex;
                if (ClassifyComFailure(ex).Fatal)
                {
                    throw;
                }
                SleepAndPump(TimeSpan.FromMilliseconds(100));
            }
        }

        if (lastError is not null)
        {
            throw new InvalidOperationException("Excel did not become ready for macro execution.", lastError);
        }
    }

    public static void TryDoEvents(object? excel)
    {
        if (excel is null)
        {
            return;
        }

        try
        {
            dynamic app = excel;
            app.Run("DoEvents");
        }
        catch
        {
            // DoEvents is best-effort only.
        }
    }

    public static void SleepAndPump(TimeSpan duration)
    {
        var deadline = DateTime.UtcNow.Add(duration);
        while (DateTime.UtcNow < deadline)
        {
            PumpWaitingMessages();
            Thread.Sleep(Math.Min(25, Math.Max(1, (int)(deadline - DateTime.UtcNow).TotalMilliseconds)));
        }
        PumpWaitingMessages();
    }

    public static void PumpWaitingMessages()
    {
        while (NativeMethods.PeekMessage(out var message, IntPtr.Zero, 0, 0, NativeMethods.PmRemove))
        {
            NativeMethods.TranslateMessage(ref message);
            NativeMethods.DispatchMessage(ref message);
        }
    }

    public static IDisposable RegisterOleMessageFilter()
    {
        if (Thread.CurrentThread.GetApartmentState() != ApartmentState.STA)
        {
            return NullDisposable.Instance;
        }

        try
        {
            var filter = new OleMessageFilter();
            var hr = NativeMethods.CoRegisterMessageFilter(filter, out var previous);
            return hr == 0 ? new OleMessageFilterRegistration(filter, previous) : NullDisposable.Instance;
        }
        catch
        {
            return NullDisposable.Instance;
        }
    }

    public static void Set(object comObject, string memberName, object? value)
    {
        comObject.GetType().InvokeMember(
            memberName,
            System.Reflection.BindingFlags.SetProperty,
            null,
            comObject,
            [value],
            CultureInfo.InvariantCulture);
    }

    public static string? GetString(object comObject, string memberName, params object?[] args)
    {
        var value = Get(comObject, memberName, args);
        return value?.ToString();
    }

    public static object? TryGetWorkbookVbProject(object? workbook)
    {
        if (workbook is null)
        {
            return null;
        }
        try
        {
            dynamic wb = workbook;
            return (object?)wb.VBProject;
        }
        catch
        {
            return null;
        }
    }

    public static string? TryGetWorkbookName(object? workbook)
    {
        if (workbook is null)
        {
            return null;
        }
        try
        {
            dynamic wb = workbook;
            return Convert.ToString(wb.Name, CultureInfo.InvariantCulture);
        }
        catch
        {
            return null;
        }
    }

    public static string? TryGetWorkbookFullName(object? workbook)
    {
        if (workbook is null)
        {
            return null;
        }
        try
        {
            dynamic wb = workbook;
            return Convert.ToString(wb.FullName, CultureInfo.InvariantCulture);
        }
        catch
        {
            return null;
        }
    }

    public static object? TryGetActiveSheet(object? excel)
    {
        if (excel is null)
        {
            return null;
        }
        try
        {
            dynamic app = excel;
            return (object?)app.ActiveSheet;
        }
        catch
        {
            return null;
        }
    }

    public static object? TryGetForegroundExcel()
    {
        var hwnd = NativeMethods.GetForegroundWindow();
        if (hwnd == IntPtr.Zero)
        {
            return TryGetRunningExcelApplication();
        }
        return TryGetExcelByHwnd(hwnd.ToInt64()) ?? TryGetRunningExcelApplication();
    }

    public static Dictionary<string, object?> BuildSessionPayload(string workbookPath, bool active, string mode, bool? dirty, bool saveRequired)
    {
        var payload = new Dictionary<string, object?>
        {
            ["active"] = active,
            ["workbook_path"] = NormalizePath(workbookPath),
            ["dirty"] = dirty,
            ["save_required"] = saveRequired,
            ["live_newer_than_disk"] = saveRequired,
            ["mode"] = mode,
            ["source_of_truth"] = saveRequired ? "live_workbook" : "saved_workbook",
        };
        if (string.Equals(mode, "external", StringComparison.OrdinalIgnoreCase))
        {
            payload["owner"] = "external";
        }
        return payload;
    }

    public static Dictionary<string, object?> BuildWorkbookPayload(string workbookPath, bool sessionAttached, string sessionMode, bool sessionRequested, bool saved, bool? dirty, bool needsSave)
    {
        return new Dictionary<string, object?>
        {
            ["path"] = NormalizePath(workbookPath),
            ["session"] = sessionAttached,
            ["session_mode"] = sessionMode,
            ["session_requested"] = sessionRequested,
            ["auto_session"] = sessionAttached && !sessionRequested,
            ["saved"] = saved,
            ["dirty"] = dirty,
            ["needs_save"] = needsSave,
        };
    }

    public static Dictionary<string, object?> BuildTargetPayload(string kind, string workbookPath)
    {
        return new Dictionary<string, object?>
        {
            ["kind"] = kind,
            ["path"] = NormalizePath(workbookPath),
        };
    }

    public static string? GetSessionUsageLog(string sessionMode)
    {
        return sessionMode switch
        {
            "explicit" => "attached to explicit xlflow session workbook",
            "auto" => "attached to matching xlflow session workbook",
            "external" => "attached to external xlflow session workbook",
            _ => null,
        };
    }

    public static object? TryGetSelection(object? excel)
    {
        if (excel is null)
        {
            return null;
        }
        try
        {
            dynamic app = excel;
            return (object?)app.Selection;
        }
        catch
        {
            return null;
        }
    }

    public static bool TryGetVisible(object? excel, out bool visible)
    {
        if (excel is null)
        {
            visible = false;
            return false;
        }
        try
        {
            dynamic app = excel;
            visible = Convert.ToBoolean(app.Visible, CultureInfo.InvariantCulture);
            return true;
        }
        catch
        {
            visible = false;
            return false;
        }
    }

    public static object? RunExcelMacro(object excel, string macroName, params object?[] args)
    {
        dynamic app = excel;
        return args.Length switch
        {
            0 => app.Run(macroName),
            1 => app.Run(macroName, args[0]),
            2 => app.Run(macroName, args[0], args[1]),
            3 => app.Run(macroName, args[0], args[1], args[2]),
            4 => app.Run(macroName, args[0], args[1], args[2], args[3]),
            5 => app.Run(macroName, args[0], args[1], args[2], args[3], args[4]),
            _ => throw new InvalidOperationException("RunExcelMacro currently supports up to 5 macro arguments."),
        };
    }

    public static int ToInt(object? value)
    {
        return Convert.ToInt32(value, CultureInfo.InvariantCulture);
    }

    public static bool ToBool(object? value)
    {
        return Convert.ToBoolean(value, CultureInfo.InvariantCulture);
    }

    public static double ToDouble(object? value)
    {
        return Convert.ToDouble(value, CultureInfo.InvariantCulture);
    }

    public static object? TryGetRunningExcelApplication()
    {
        try
        {
            if (NativeMethods.CLSIDFromProgID("Excel.Application", out var clsid) != 0)
            {
                return null;
            }
            var hr = NativeMethods.GetActiveObject(ref clsid, IntPtr.Zero, out var app);
            if (hr != 0)
            {
                return null;
            }
            return app;
        }
        catch
        {
            return null;
        }
    }

    public static object? TryGetActiveWorkbook(object? excel)
    {
        if (excel is null)
        {
            return null;
        }
        try
        {
            dynamic app = excel;
            return (object?)app.ActiveWorkbook;
        }
        catch
        {
            return null;
        }
    }

    public static void ReleaseComObject(object? value)
    {
        if (value is null || !Marshal.IsComObject(value))
        {
            return;
        }

        try
        {
            Marshal.ReleaseComObject(value);
        }
        catch
        {
            // best-effort COM cleanup
        }
    }

    public static void CloseWorkbookAndQuitApplication(object? workbook, object? excel, int ownedProcessId = 0)
    {
        CloseWorkbookAndQuitApplication(workbook, excel, CaptureOwnedExcelProcess(ownedProcessId));
    }

    public static void CloseWorkbookAndQuitApplication(object? workbook, object? excel, OwnedExcelProcess ownedProcess)
    {
        _ = CloseWorkbookAndQuitApplicationCore(workbook, excel, ownedProcess);
    }

    public static bool CloseWorkbookAndQuitApplicationAndConfirmExit(object? workbook, object? excel, int ownedProcessId)
    {
        return CloseWorkbookAndQuitApplicationCore(workbook, excel, CaptureOwnedExcelProcess(ownedProcessId));
    }

    // The developer oracle owns a disposable, unsaved workbook. Releasing its
    // COM wrappers and terminating the captured process avoids allowing a
    // modal VBE/Excel state to block app.Quit indefinitely. Newly discovered
    // Excel processes are adopted only when they are the captured instance or
    // descendants of the bridge/oracle process tree. Other Excel processes
    // may start concurrently and are observed without being terminated or
    // weakening confirmation of the explicitly owned process cleanup.
    public static bool ReleaseOracleExcelAndConfirmExit(
        object? workbook,
        object? excel,
        IList<OwnedExcelProcess> ownedProcesses,
        IReadOnlyList<OwnedExcelProcess> baselineProcesses)
    {
        return ReleaseOracleExcelAndGetDiagnostics(workbook, excel, ownedProcesses, baselineProcesses).Confirmed;
    }

    internal static OracleCleanupDiagnostics ReleaseOracleExcelAndGetDiagnostics(
        object? workbook,
        object? excel,
        IList<OwnedExcelProcess> ownedProcesses,
        IReadOnlyList<OwnedExcelProcess> baselineProcesses)
    {
        // Close and quit before releasing the last COM wrappers. Releasing
        // wrappers alone can leave the dedicated Excel instance alive until
        // the bridge process exits, which makes cleanup confirmation race the
        // outer Go deadline.
        CloseWorkbookAndQuitApplication(workbook, excel);
        return ConfirmOracleProcessCleanup(
            ownedProcesses,
            baselineProcesses,
            CaptureOwnedExcelProcesses,
            EnsureOwnedExcelProcessExitedWithin,
            ownershipPredicate: null,
            delay: duration => Thread.Sleep(duration),
            drainBudget: OracleCleanupDrainBudget);
    }

    // This overload keeps the process-state decision deterministic and
    // injectable for tests. The real Excel path above supplies the OS-backed
    // discovery and exit functions.
    internal static OracleCleanupDiagnostics ConfirmOracleProcessCleanup(
        IList<OwnedExcelProcess> ownedProcesses,
        IReadOnlyList<OwnedExcelProcess> baselineProcesses,
        Func<IReadOnlyList<OwnedExcelProcess>> discoverProcesses,
        Func<OwnedExcelProcess, bool> ensureExited,
        Action<TimeSpan>? delay = null)
    {
        return ConfirmOracleProcessCleanup(
            ownedProcesses,
            baselineProcesses,
            discoverProcesses,
            (process, _) => ensureExited(process),
            ownershipPredicate: null,
            delay,
            drainBudget: null);
    }

    internal static OracleCleanupDiagnostics ConfirmOracleProcessCleanup(
        IList<OwnedExcelProcess> ownedProcesses,
        IReadOnlyList<OwnedExcelProcess> baselineProcesses,
        Func<IReadOnlyList<OwnedExcelProcess>> discoverProcesses,
        Func<OwnedExcelProcess, TimeSpan, bool> ensureExited,
        Func<OwnedExcelProcess, bool>? ownershipPredicate = null,
        Action<TimeSpan>? delay = null,
        TimeSpan? drainBudget = null)
    {
        ownershipPredicate ??= process => IsOracleOwnedProcess(process, ownedProcesses);
        var maxDrainBudget = drainBudget.GetValueOrDefault(OracleCleanupDrainBudget);
        var drainStopwatch = Stopwatch.StartNew();
        var diagnostics = new Dictionary<string, OracleCleanupProcessDiagnostic>(StringComparer.Ordinal);
        var concurrentDiagnostics = new Dictionary<string, OracleCleanupProcessDiagnostic>(StringComparer.Ordinal);
        foreach (var process in ownedProcesses)
        {
            diagnostics[ProcessDiagnosticKey(process)] = new OracleCleanupProcessDiagnostic(
                process.ProcessId,
                process.StartTime,
                false,
                "captured-process-pid");
        }

        var remainingProcesses = 0;
        var drainAttempts = 0;
        var allOwnedExited = ownedProcesses.Count == 0;

        for (var attempt = 0; attempt < 3; attempt++)
        {
            drainAttempts++;
            var discovered = false;
            foreach (var process in discoverProcesses())
            {
                if (ownershipPredicate(process))
                {
                    if (!ownedProcesses.Any(existing => SameOwnedProcess(existing, process)))
                    {
                        ownedProcesses.Add(process);
                        diagnostics[ProcessDiagnosticKey(process)] = new OracleCleanupProcessDiagnostic(
                            process.ProcessId,
                            process.StartTime,
                            false,
                            "process-tree-descendant");
                        discovered = true;
                    }
                }
                else if (!baselineProcesses.Any(existing => SameOwnedProcess(existing, process)))
                {
                    // A user may start an unrelated Excel instance while the
                    // oracle runs. Keep it visible, but never adopt, terminate,
                    // or treat it as evidence about the owned oracle instance.
                    concurrentDiagnostics[ProcessDiagnosticKey(process)] = new OracleCleanupProcessDiagnostic(
                        process.ProcessId,
                        process.StartTime,
                        false,
                        "unrelated-concurrent-process");
                }
            }

            allOwnedExited = true;
            foreach (var ownedProcess in ownedProcesses)
            {
                var remainingBudget = maxDrainBudget - drainStopwatch.Elapsed;
                var exited = remainingBudget > TimeSpan.Zero &&
                    ensureExited(ownedProcess, remainingBudget > OracleProcessExitBudget ? OracleProcessExitBudget : remainingBudget);
                var key = ProcessDiagnosticKey(ownedProcess);
                var prior = diagnostics.TryGetValue(key, out var existing)
                    ? existing
                    : new OracleCleanupProcessDiagnostic(
                        ownedProcess.ProcessId,
                        ownedProcess.StartTime,
                        false,
                        "captured-process-pid");
                diagnostics[key] = prior with { ExitConfirmed = exited };
                allOwnedExited &= exited;
            }

            remainingProcesses = diagnostics.Values.Count(item => !item.ExitConfirmed);
            if (allOwnedExited && !discovered)
            {
                break;
            }
            if (attempt < 2)
            {
                var remainingBudget = maxDrainBudget - drainStopwatch.Elapsed;
                if (remainingBudget > TimeSpan.Zero)
                {
                    delay?.Invoke(remainingBudget > TimeSpan.FromMilliseconds(250)
                        ? TimeSpan.FromMilliseconds(250)
                        : remainingBudget);
                }
            }
        }

        var confirmed = allOwnedExited && diagnostics.Values.All(item => item.ExitConfirmed);
        var failureStage = confirmed ? null : "process-exit-confirmation";
        return new OracleCleanupDiagnostics(
            confirmed,
            diagnostics.Values.OrderBy(item => item.ProcessId).ToArray(),
            concurrentDiagnostics.Values.OrderBy(item => item.ProcessId).ToArray(),
            drainAttempts,
            0,
            remainingProcesses,
            failureStage);
    }

    private static string ProcessDiagnosticKey(OwnedExcelProcess process) =>
        process.ProcessId.ToString(CultureInfo.InvariantCulture) + ":" +
        (process.StartTime?.Ticks.ToString(CultureInfo.InvariantCulture) ?? "unknown");

    private static bool CloseWorkbookAndQuitApplicationCore(object? workbook, object? excel, OwnedExcelProcess ownedProcess)
    {
        if (workbook is not null)
        {
            try
            {
                InvokeViaDynamic(workbook, "Close", false);
            }
            catch
            {
                // best-effort close
            }
            ReleaseComObject(workbook);
        }

        if (excel is not null)
        {
            try
            {
                dynamic app = excel;
                app.DisplayAlerts = false;
                app.EnableEvents = false;
                app.Quit();
            }
            catch
            {
                // best-effort quit
            }
            ReleaseComObject(excel);
        }

        CollectComGarbage();
        return EnsureOwnedExcelProcessExited(ownedProcess);
    }

    public static void CollectComGarbage()
    {
        GC.Collect();
        GC.WaitForPendingFinalizers();
        GC.Collect();
        GC.WaitForPendingFinalizers();
    }

    public static OwnedExcelProcess CaptureOwnedExcelProcess(int processId)
    {
        if (processId <= 0)
        {
            return OwnedExcelProcess.None;
        }

        try
        {
            using var process = Process.GetProcessById(processId);
            if (!IsExcelProcess(process))
            {
                return OwnedExcelProcess.None;
            }

            DateTime? startTime = null;
            try
            {
                startTime = process.StartTime;
            }
            catch
            {
                // Some environments deny StartTime; process name still guards non-Excel PID reuse.
            }
            return new OwnedExcelProcess(processId, startTime);
        }
        catch
        {
            return OwnedExcelProcess.None;
        }
    }

    public static IReadOnlyList<OwnedExcelProcess> CaptureOwnedExcelProcesses()
    {
        var result = new List<OwnedExcelProcess>();
        foreach (var process in Process.GetProcessesByName("EXCEL"))
        {
            try
            {
                var owned = CaptureOwnedExcelProcess(process.Id);
                if (owned.ProcessId > 0)
                {
                    result.Add(owned);
                }
            }
            finally
            {
                process.Dispose();
            }
        }
        return result;
    }

    private static bool EnsureOwnedExcelProcessExited(OwnedExcelProcess ownedProcess)
    {
        return EnsureOwnedExcelProcessExitedWithin(ownedProcess, OracleProcessExitBudget);
    }

    private static bool EnsureOwnedExcelProcessExitedWithin(OwnedExcelProcess ownedProcess, TimeSpan budget)
    {
        if (ownedProcess.ProcessId <= 0 || budget <= TimeSpan.Zero)
        {
            return false;
        }

        var stopwatch = Stopwatch.StartNew();
        try
        {
            using var process = Process.GetProcessById(ownedProcess.ProcessId);
            if (process.WaitForExit(ToWaitMilliseconds(budget, TimeSpan.FromMilliseconds(1500))))
            {
                return true;
            }

            if (!IsSameOwnedExcelProcess(process, ownedProcess))
            {
                // The PID may have been reused. Without a matching start
                // time, do not claim cleanup or terminate the live process.
                return false;
            }

            process.Kill(entireProcessTree: true);
            // Excel can take several seconds to tear down a VBE worker and
            // release its COM apartment after a modal compile error. Keep the
            // ownership check bounded, but allow the dedicated process time
            // to acknowledge the termination before reporting infrastructure
            // failure.
            var remaining = budget - stopwatch.Elapsed;
            return process.WaitForExit(ToWaitMilliseconds(remaining, TimeSpan.FromSeconds(10)));
        }
        catch (ArgumentException)
        {
            return true;
        }
        catch
        {
            // The process may already have exited, or Windows may refuse termination.
            return !IsExcelProcessRunning(ownedProcess.ProcessId);
        }
    }

    private static int ToWaitMilliseconds(TimeSpan value, TimeSpan maximum)
    {
        var milliseconds = (value < maximum ? value : maximum).TotalMilliseconds;
        return (int)Math.Clamp(Math.Ceiling(Math.Max(0, milliseconds)), 0, int.MaxValue);
    }

    public static bool IsExcelProcessRunning(int processId)
    {
        if (processId <= 0)
        {
            return false;
        }

        try
        {
            using var process = Process.GetProcessById(processId);
            string processName;
            try
            {
                processName = process.ProcessName;
            }
            catch
            {
                return true;
            }
            if (!string.Equals(processName, "EXCEL", StringComparison.OrdinalIgnoreCase))
            {
                return false;
            }
            try
            {
                return !process.HasExited;
            }
            catch
            {
                return true;
            }
        }
        catch (ArgumentException)
        {
            return false;
        }
        catch
        {
            return true;
        }
    }

    // Which workbook the session attach path would land on for a recorded
    // session. The changed-only push skip uses this to avoid claiming delivery
    // to a session whose workbook was closed while its Excel stayed open, and
    // to avoid skipping an import that attach would actually aim at a foreign
    // Excel instance holding the workbook.
    public enum SessionWorkbookTarget
    {
        // Attach finds no live Excel holding the workbook: the push falls back
        // to the disk file (or fails with session_required for --session).
        None,

        // Attach lands on the recorded session's own Excel instance, which
        // still has the workbook open.
        RecordedSession,

        // Attach lands on a different running Excel that holds the workbook;
        // its content cannot be verified from the session record.
        OtherLiveWorkbook,
    }

    public static SessionWorkbookTarget ResolveSessionWorkbookTarget(SessionMetadata metadata, string workbookPath)
    {
        if (metadata.Poisoned)
        {
            return SessionWorkbookTarget.None;
        }

        // Resolve through the same order the attach path uses (running object
        // table, then recorded hwnd, then recorded pid), then verify the
        // resolved Excel still has the workbook open.
        var excel = GetExcelFromSessionMetadata(metadata);
        if (excel is null)
        {
            return SessionWorkbookTarget.None;
        }

        try
        {
            var workbook = GetOpenWorkbook(excel, workbookPath);
            ReleaseComObject(workbook);

            // A window handle identifies the recorded session's Excel instance
            // more reliably than a process id, which Windows can reuse.
            var isRecorded = metadata.Hwnd != 0
                ? GetExcelMainHwnd(excel) == metadata.Hwnd
                : metadata.Pid > 0 && GetExcelProcessId(excel) == metadata.Pid;
            return isRecorded ? SessionWorkbookTarget.RecordedSession : SessionWorkbookTarget.OtherLiveWorkbook;
        }
        catch
        {
            return SessionWorkbookTarget.None;
        }
        finally
        {
            ReleaseComObject(excel);
        }
    }

    private static bool IsSameOwnedExcelProcess(Process process, OwnedExcelProcess ownedProcess)
    {
        if (!IsExcelProcess(process))
        {
            return false;
        }
        if (ownedProcess.StartTime is null)
        {
            return false;
        }
        try
        {
            return process.StartTime == ownedProcess.StartTime.Value;
        }
        catch
        {
            return false;
        }
    }

    internal static bool SameOwnedProcess(OwnedExcelProcess left, OwnedExcelProcess right)
    {
        if (left.ProcessId != right.ProcessId)
        {
            return false;
        }
        if (left.StartTime is not null && right.StartTime is not null)
        {
            return left.StartTime.Value == right.StartTime.Value;
        }
        return left.StartTime is null && right.StartTime is null;
    }

    internal static bool IsOracleOwnedProcess(OwnedExcelProcess candidate, IEnumerable<OwnedExcelProcess> ownedProcesses)
    {
        if (candidate.ProcessId <= 0)
        {
            return false;
        }
        if (ownedProcesses.Any(existing => SameOwnedProcess(existing, candidate)))
        {
            return true;
        }

        var roots = ownedProcesses
            .Where(process => process.ProcessId > 0)
            .Select(process => process.ProcessId)
            .ToHashSet();
        roots.Add(Environment.ProcessId);
        return HasProcessAncestor(candidate.ProcessId, roots);
    }

    private static bool HasProcessAncestor(int processId, IReadOnlySet<int> roots)
    {
        var visited = new HashSet<int> { processId };
        var current = processId;
        while (current > 0)
        {
            var parent = TryGetParentProcessId(current);
            if (parent <= 0 || !visited.Add(parent))
            {
                return false;
            }
            if (roots.Contains(parent))
            {
                return true;
            }
            current = parent;
        }
        return false;
    }

    internal static int TryGetParentProcessId(int processId)
    {
        if (!OperatingSystem.IsWindows())
        {
            return 0;
        }

        var snapshot = NativeMethods.CreateToolhelp32Snapshot(NativeMethods.Th32csSnapProcess, 0);
        if (snapshot == IntPtr.Zero || snapshot == new IntPtr(-1))
        {
            return 0;
        }

        try
        {
            var entry = new NativeMethods.ProcessEntry32
            {
                Size = (uint)Marshal.SizeOf<NativeMethods.ProcessEntry32>(),
            };
            if (!NativeMethods.Process32First(snapshot, ref entry))
            {
                return 0;
            }
            do
            {
                if (entry.ProcessId == processId)
                {
                    return unchecked((int)entry.ParentProcessId);
                }
            }
            while (NativeMethods.Process32Next(snapshot, ref entry));
        }
        finally
        {
            _ = NativeMethods.CloseHandle(snapshot);
        }
        return 0;
    }

    private static bool IsExcelProcess(Process process)
    {
        try
        {
            return string.Equals(process.ProcessName, "EXCEL", StringComparison.OrdinalIgnoreCase);
        }
        catch
        {
            return false;
        }
    }

    private static List<IntPtr> GetWindowsForProcess(int processId)
    {
        var windows = new List<IntPtr>();
        NativeMethods.EnumWindows((hwnd, _) =>
        {
            var threadId = NativeMethods.GetWindowThreadProcessId(hwnd, out var candidatePid);
            if (threadId == 0)
            {
                return true;
            }
            if (candidatePid == processId)
            {
                windows.Add(hwnd);
            }

            return true;
        }, IntPtr.Zero);
        return windows;
    }

    private static IEnumerable<IntPtr> EnumerateWindowAndChildren(IntPtr hwnd)
    {
        yield return hwnd;

        var children = new List<IntPtr>();
        NativeMethods.EnumChildWindows(hwnd, (childHwnd, _) =>
        {
            children.Add(childHwnd);
            return true;
        }, IntPtr.Zero);

        foreach (var child in children)
        {
            yield return child;
        }
    }

    private static object? TryGetExcelFromWindow(IntPtr hwnd)
    {
        object? dispatch = null;
        try
        {
            var dispatchGuid = DispatchGuid;
            var hr = NativeMethods.AccessibleObjectFromWindow(hwnd, ObjIdNativeOm, ref dispatchGuid, out dispatch);
            if (hr != 0 || dispatch is null)
            {
                return null;
            }

            object? candidate = dispatch;
            try
            {
                var application = Get(dispatch, "Application");
                if (application is not null)
                {
                    candidate = application;
                }
            }
            catch
            {
                candidate = dispatch;
            }

            object? workbooks = null;
            try
            {
                workbooks = Get(candidate!, "Workbooks");
                _ = ToInt(Get(workbooks!, "Count"));
                ReleaseComObject(workbooks);
                workbooks = null;
                if (!ReferenceEquals(candidate, dispatch))
                {
                    ReleaseComObject(dispatch);
                }

                return candidate;
            }
            catch
            {
                ReleaseComObject(workbooks);
                if (!ReferenceEquals(candidate, dispatch))
                {
                    ReleaseComObject(candidate);
                }

                ReleaseComObject(dispatch);
                return null;
            }
        }
        catch
        {
            ReleaseComObject(dispatch);
            return null;
        }
    }

    private static int TryGetInt32(JsonElement element, string name)
    {
        var value = BridgePayload.GetString(element, name);
        return int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var parsed) ? parsed : 0;
    }

    private static long TryGetInt64(JsonElement element, string name)
    {
        var value = BridgePayload.GetString(element, name);
        return long.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var parsed) ? parsed : 0L;
    }

    private static bool TryGetBool(JsonElement element, string name)
    {
        var value = BridgePayload.GetString(element, name);
        return bool.TryParse(value, out var parsed) && parsed;
    }

    private sealed class NullDisposable : IDisposable
    {
        public static readonly NullDisposable Instance = new();
        public void Dispose()
        {
        }
    }

    private sealed class OleMessageFilterRegistration(IOleMessageFilter current, IOleMessageFilter? previous) : IDisposable
    {
        private bool _disposed;
        private IOleMessageFilter? _current = current;

        public void Dispose()
        {
            if (_disposed)
            {
                return;
            }
            _disposed = true;
            try
            {
                _ = NativeMethods.CoRegisterMessageFilter(previous, out _);
            }
            catch
            {
                // best-effort restoration
            }
            _current = null;
        }
    }

    [ComImport]
    [Guid("00000016-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface IOleMessageFilter
    {
        [PreserveSig]
        int HandleInComingCall(int dwCallType, IntPtr htaskCaller, int dwTickCount, IntPtr lpInterfaceInfo);

        [PreserveSig]
        int RetryRejectedCall(IntPtr htaskCallee, int dwTickCount, int dwRejectType);

        [PreserveSig]
        int MessagePending(IntPtr htaskCallee, int dwTickCount, int dwPendingType);
    }

    private sealed class OleMessageFilter : IOleMessageFilter
    {
        public int HandleInComingCall(int dwCallType, IntPtr htaskCaller, int dwTickCount, IntPtr lpInterfaceInfo)
        {
            return 0;
        }

        public int RetryRejectedCall(IntPtr htaskCallee, int dwTickCount, int dwRejectType)
        {
            const int serverCallRetryLater = 2;
            return dwRejectType == serverCallRetryLater && dwTickCount < 10_000 ? 99 : -1;
        }

        public int MessagePending(IntPtr htaskCallee, int dwTickCount, int dwPendingType)
        {
            return 2;
        }
    }

    private static class NativeMethods
    {
        public const uint PmRemove = 0x0001;
        public const uint Th32csSnapProcess = 0x00000002;

        public delegate bool EnumWindowsProc(IntPtr hwnd, IntPtr lParam);

        [StructLayout(LayoutKind.Sequential)]
        public struct Message
        {
            public IntPtr Hwnd;
            public uint Msg;
            public IntPtr WParam;
            public IntPtr LParam;
            public uint Time;
            public int PtX;
            public int PtY;
        }

        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        public struct ProcessEntry32
        {
            public uint Size;
            public uint Usage;
            public uint ProcessId;
            public IntPtr DefaultHeapId;
            public uint ModuleId;
            public uint Threads;
            public uint ParentProcessId;
            public int BasePriority;
            public uint Flags;
            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 260)]
            public string ExeFile;
        }

        [DllImport("user32.dll")]
        public static extern bool EnumWindows(EnumWindowsProc lpEnumFunc, IntPtr lParam);

        [DllImport("user32.dll")]
        public static extern bool EnumChildWindows(IntPtr hwndParent, EnumWindowsProc lpEnumFunc, IntPtr lParam);

        [DllImport("user32.dll")]
        public static extern uint GetWindowThreadProcessId(IntPtr hwnd, out int processId);

        [DllImport("user32.dll")]
        public static extern IntPtr GetForegroundWindow();

        [DllImport("kernel32.dll", SetLastError = true)]
        public static extern bool IsWow64Process2(IntPtr process, out ushort processMachine, out ushort nativeMachine);

        [DllImport("kernel32.dll", SetLastError = true)]
        public static extern IntPtr CreateToolhelp32Snapshot(uint flags, uint processId);

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        public static extern bool Process32First(IntPtr snapshot, ref ProcessEntry32 entry);

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        public static extern bool Process32Next(IntPtr snapshot, ref ProcessEntry32 entry);

        [DllImport("kernel32.dll", SetLastError = true)]
        public static extern bool CloseHandle(IntPtr handle);

        [DllImport("ole32.dll", CharSet = CharSet.Unicode)]
        public static extern int CLSIDFromProgID(string lpszProgID, out Guid lpclsid);

        [DllImport("oleaut32.dll")]
        public static extern int GetActiveObject(
            ref Guid rclsid,
            IntPtr reserved,
            [MarshalAs(UnmanagedType.IUnknown)] out object? ppunk);

        [DllImport("oleacc.dll")]
        public static extern int AccessibleObjectFromWindow(
            IntPtr hwnd,
            int dwId,
            ref Guid riid,
            [MarshalAs(UnmanagedType.Interface)] out object? ppvObject);

        [DllImport("ole32.dll")]
        public static extern int CoRegisterMessageFilter(
            [MarshalAs(UnmanagedType.Interface)] IOleMessageFilter? newFilter,
            [MarshalAs(UnmanagedType.Interface)] out IOleMessageFilter? oldFilter);

        [DllImport("user32.dll")]
        public static extern bool PeekMessage(out Message lpMsg, IntPtr hWnd, uint wMsgFilterMin, uint wMsgFilterMax, uint wRemoveMsg);

        [DllImport("user32.dll")]
        public static extern bool TranslateMessage(ref Message lpMsg);

        [DllImport("user32.dll")]
        public static extern IntPtr DispatchMessage(ref Message lpMsg);
    }
}
