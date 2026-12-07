using System.Diagnostics.CodeAnalysis;
using Xlflow.ExcelBridge.Contract;

namespace Xlflow.ExcelBridge.Services;

[SuppressMessage("Interoperability", "CA1416:Validate platform compatibility", Justification = "The .NET bridge only runs on Windows with Excel COM automation.")]
[SuppressMessage("Design", "CA1031:Do not catch general exception types", Justification = "Bridge services normalize Excel COM failures into structured responses.")]
public sealed class ExcelSessionService : ISessionService
{
    public BridgeResponse Execute(BridgeRequest request, SessionCommandArguments args, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();

        var action = (args.Action ?? "").Trim().ToLowerInvariant();
        return action switch
        {
            "start" => Start(request, args),
            "attach" => Attach(request, args),
            "status" => Status(request, args),
            "save" => Save(request, args),
            "stop" => Stop(request, args),
            _ => BridgeResponse.Failed(request, new BridgeError(
                Code: "session_args_invalid",
                Message: "-Action must be start, attach, status, stop, or save.",
                Phase: "session",
                Source: "xlflow")),
        };
    }

    private static BridgeResponse Start(BridgeRequest request, SessionCommandArguments args)
    {
        object? excel = null;
        object? workbook = null;
        var workbookPath = ExcelBridgeSupport.NormalizePath(args.WorkbookPath);

        try
        {
            CloseExistingSession(args.MetadataPath);

            var direct = ExcelBridgeSupport.OpenWorkbookDirect(workbookPath, true, disableAutomationMacros: false);
            excel = direct.Excel;
            workbook = direct.Workbook;
            var removedTransientArtifacts = RuntimeInjectionHelper.RemoveTransientRuntimeArtifacts(workbook);
            bool? dirty = null;
            if (ExcelBridgeSupport.TryGetWorkbookDirtyState(workbook, out var workbookDirty))
            {
                dirty = workbookDirty;
            }
            ExcelBridgeSupport.WriteSessionMetadata(args.MetadataPath, excel, workbookPath, "managed");

            var logs = new List<string> { "started xlflow Excel session" };
            if (removedTransientArtifacts > 0)
            {
                logs.Add($"removed {removedTransientArtifacts} stale xlflow runtime artifact(s); save the session to persist the cleanup");
            }

            return new BridgeResponse
            {
                RequestId = request.RequestId,
                Command = request.Command,
                Logs = logs,
                Extensions = new Dictionary<string, object?>
                {
                    ["target"] = ExcelBridgeSupport.BuildTargetPayload("live_session", workbookPath),
                    ["session"] = ExcelBridgeSupport.BuildSessionPayload(workbookPath, true, "managed", dirty, dirty != false),
                    ["workbook"] = ExcelBridgeSupport.BuildWorkbookPayload(workbookPath, true, "managed", false, false, dirty, dirty != false),
                },
            };
        }
        catch (Exception ex)
        {
            if (ex is SessionPoisonedException poisoned)
            {
                return BridgeResponse.Failed(request, new BridgeError(
                    Code: "session_poisoned",
                    Message: "The xlflow session was marked poisoned after an unsafe workbook or Excel COM failure. Run `xlflow session stop --discard --json` and start a fresh session.",
                    Phase: "session",
                    Source: "xlflow-excel-bridge",
                    HResult: poisoned.Metadata.HResult,
                    Details: new Dictionary<string, object?>
                    {
                        ["workbook_path"] = poisoned.Metadata.WorkbookPath,
                        ["excel_pid"] = poisoned.Metadata.Pid,
                        ["excel_hwnd"] = poisoned.Metadata.Hwnd,
                        ["poisoned_at"] = poisoned.Metadata.PoisonedAt,
                        ["poison_reason"] = poisoned.Metadata.PoisonReason,
                        ["last_command"] = poisoned.Metadata.LastCommand,
                    }));
            }
            return BridgeResponse.Failed(request, new BridgeError(
                Code: "session_failed",
                Message: ExcelBridgeSupport.FormatExceptionDetail(ex),
                Phase: "session",
                Source: ex.Source ?? "xlflow-excel-bridge"));
        }
        finally
        {
            ExcelBridgeSupport.ReleaseComObject(workbook);
            ExcelBridgeSupport.ReleaseComObject(excel);
        }
    }

    private static BridgeResponse Attach(BridgeRequest request, SessionCommandArguments args)
    {
        object? excel = null;
        object? workbook = null;
        var workbookPath = ExcelBridgeSupport.NormalizePath(args.WorkbookPath);

        try
        {
            var attachment = ExcelBridgeSupport.AttachToAlreadyOpenWorkbook(workbookPath);
            excel = attachment.Excel;
            workbook = attachment.Workbook;

            if (ExistingManagedSessionHasWorkbook(args.MetadataPath, workbookPath))
            {
                return BridgeResponse.Failed(request, new BridgeError(
                    Code: "session_attach_conflict",
                    Message: "A managed xlflow session is already active for the configured workbook. Run `xlflow session stop` before attaching it as an external session.",
                    Phase: "session.attach",
                    Source: "xlflow"));
            }

            CloseExistingSession(args.MetadataPath);
            RuntimeInjectionHelper.RemoveTransientRuntimeArtifacts(workbook);
            ExcelBridgeSupport.WriteSessionMetadata(args.MetadataPath, excel, workbookPath, "external");

            bool? dirty;
            var needsSave = false;
            if (!ExcelBridgeSupport.TryGetWorkbookDirtyState(workbook, out var workbookDirty))
            {
                dirty = null;
                needsSave = true;
            }
            else
            {
                dirty = workbookDirty;
                needsSave = workbookDirty;
            }

            var session = ExcelBridgeSupport.BuildSessionPayload(workbookPath, true, "external", dirty, needsSave);
            session["owner"] = "external";

            return new BridgeResponse
            {
                RequestId = request.RequestId,
                Command = request.Command,
                Logs = ["attached xlflow session to already-open workbook"],
                Extensions = new Dictionary<string, object?>
                {
                    ["target"] = ExcelBridgeSupport.BuildTargetPayload("live_session", workbookPath),
                    ["session"] = session,
                    ["workbook"] = ExcelBridgeSupport.BuildWorkbookPayload(workbookPath, true, "external", true, false, dirty, needsSave),
                },
            };
        }
        catch (Exception ex)
        {
            var message = ExcelBridgeSupport.FormatExceptionDetail(ex);
            var code = message.Contains("active_workbook_mismatch", StringComparison.OrdinalIgnoreCase)
                ? "active_workbook_mismatch"
                : message.Contains("active_workbook_not_found", StringComparison.OrdinalIgnoreCase)
                    ? "active_workbook_not_found"
                    : "session_attach_failed";
            return BridgeResponse.Failed(request, new BridgeError(
                Code: code,
                Message: message,
                Phase: "session.attach",
                Source: ex.Source ?? "xlflow-excel-bridge"));
        }
        finally
        {
            ExcelBridgeSupport.ReleaseComObject(workbook);
            ExcelBridgeSupport.ReleaseComObject(excel);
        }
    }

    private static bool ExistingManagedSessionHasWorkbook(string metadataPath, string workbookPath)
    {
        var metadata = ExcelBridgeSupport.ReadSessionMetadata(metadataPath);
        if (metadata is null || string.Equals(metadata.Owner, "external", StringComparison.OrdinalIgnoreCase))
        {
            return false;
        }
        if (!string.Equals(ExcelBridgeSupport.NormalizePath(metadata.WorkbookPath), workbookPath, StringComparison.OrdinalIgnoreCase))
        {
            return false;
        }

        object? excel = null;
        object? workbook = null;
        try
        {
            excel = ExcelBridgeSupport.GetSessionExcel(metadataPath);
            if (excel is null)
            {
                return false;
            }
            workbook = ExcelBridgeSupport.GetOpenWorkbook(excel, workbookPath);
            return workbook is not null;
        }
        catch (InvalidOperationException)
        {
            return false;
        }
        finally
        {
            ExcelBridgeSupport.ReleaseComObject(workbook);
            ExcelBridgeSupport.ReleaseComObject(excel);
        }
    }

    private static BridgeResponse Status(BridgeRequest request, SessionCommandArguments args)
    {
        object? excel = null;
        object? workbook = null;
        var workbookPath = ExcelBridgeSupport.NormalizePath(args.WorkbookPath);

        try
        {
            var metadata = ExcelBridgeSupport.ReadSessionMetadata(args.MetadataPath);
            var running = false;
            var open = false;
            bool? dirty = false;
            var mode = "none";
            var poisoned = metadata?.Poisoned ?? false;

            if (metadata is not null)
            {
                mode = string.Equals(metadata.Owner, "external", StringComparison.OrdinalIgnoreCase) ? "external" : "managed";
                excel = ExcelBridgeSupport.GetExcelFromSessionMetadata(args.MetadataPath);
                if (excel is not null)
                {
                    running = true;
                    try
                    {
                        workbook = ExcelBridgeSupport.GetOpenWorkbook(excel, workbookPath);
                        open = workbook is not null;
                        if (open && workbook is not null)
                        {
                            if (!ExcelBridgeSupport.TryGetWorkbookDirtyState(workbook, out var workbookDirty))
                            {
                                dirty = null;
                            }
                            else
                            {
                                dirty = workbookDirty;
                            }
                        }
                    }
                    catch (Exception)
                    {
                        open = false;
                    }
                }
            }

            var discardRequired = metadata is not null && ShouldDiscardUnsavedChanges(metadata);
            var externalDiscard = discardRequired
                && string.Equals(metadata?.Owner, "external", StringComparison.OrdinalIgnoreCase);
            var needsSave = NeedsSaveForStatus(running, open, dirty, metadata);
            var logs = new[] { running && open ? "xlflow session is running" : "xlflow session is not running" };
            var sessionPayload = BuildStatusSessionPayload(workbookPath, running, open, mode, dirty, needsSave);
            sessionPayload["owner"] = metadata?.Owner ?? "managed";
            sessionPayload["discard_required"] = discardRequired;
            if (metadata is not null)
            {
                sessionPayload["metadata"] = new Dictionary<string, object?>
                {
                    ["hwnd"] = metadata.Hwnd,
                    ["pid"] = metadata.Pid,
                    ["workbook_path"] = metadata.WorkbookPath,
                    ["owner"] = metadata.Owner,
                    ["poisoned"] = poisoned,
                    ["poisoned_at"] = metadata.PoisonedAt,
                    ["poison_reason"] = metadata.PoisonReason,
                    ["h_result"] = metadata.HResult,
                    ["last_command"] = metadata.LastCommand,
                    ["discard_unsaved_changes"] = metadata.DiscardUnsavedChanges,
                };
            }
            if (poisoned && metadata is not null)
            {
                sessionPayload["poisoned"] = true;
                sessionPayload["poisoned_at"] = metadata.PoisonedAt;
                sessionPayload["poison_reason"] = metadata.PoisonReason;
                sessionPayload["h_result"] = metadata.HResult;
                sessionPayload["last_command"] = metadata.LastCommand;
            }
            var extensions = new Dictionary<string, object?>
            {
                ["target"] = ExcelBridgeSupport.BuildTargetPayload(running && open ? "live_session" : "file", workbookPath),
                ["session"] = sessionPayload,
                ["workbook"] = ExcelBridgeSupport.BuildWorkbookPayload(workbookPath, running && open, mode, false, false, dirty, needsSave),
            };
            if (needsSave || poisoned)
            {
                var warnings = new List<Dictionary<string, object?>>();
                var hints = new List<Dictionary<string, object?>>();
                if (needsSave)
                {
                    warnings.Add(new Dictionary<string, object?>
                    {
                        ["code"] = "save_required",
                        ["message"] = "The live workbook is newer than disk. Run `xlflow save --session` to persist workbook changes.",
                    });
                }
                if (poisoned)
                {
                    warnings.Add(new Dictionary<string, object?>
                    {
                        ["code"] = "session_poisoned",
                        ["message"] = "The live Excel session was marked poisoned after an unsafe workbook or Excel COM failure.",
                    });
                    hints.Add(new Dictionary<string, object?>
                    {
                        ["code"] = externalDiscard
                            ? "discard_external_workbook"
                            : "restart_session",
                        ["message"] = externalDiscard
                            ? "Close the workbook in Excel without saving, then start or attach a fresh xlflow session."
                            : "Run `xlflow session stop --discard --json`, then `xlflow session start --json` before reusing this workbook.",
                    });
                }
                extensions["warnings"] = warnings;
                if (hints.Count > 0)
                {
                    extensions["hints"] = hints;
                }
            }

            return new BridgeResponse
            {
                RequestId = request.RequestId,
                Command = request.Command,
                Logs = logs,
                Extensions = extensions,
            };
        }
        catch (Exception ex)
        {
            if (ex is SessionPoisonedException poisoned)
            {
                return BridgeResponse.Failed(request, new BridgeError(
                    Code: "session_poisoned",
                    Message: "The xlflow session was marked poisoned after an unsafe workbook or Excel COM failure. Run `xlflow session stop --discard --json` and start a fresh session.",
                    Phase: "session",
                    Source: "xlflow-excel-bridge",
                    HResult: poisoned.Metadata.HResult,
                    Details: new Dictionary<string, object?>
                    {
                        ["workbook_path"] = poisoned.Metadata.WorkbookPath,
                        ["excel_pid"] = poisoned.Metadata.Pid,
                        ["excel_hwnd"] = poisoned.Metadata.Hwnd,
                        ["poisoned_at"] = poisoned.Metadata.PoisonedAt,
                        ["poison_reason"] = poisoned.Metadata.PoisonReason,
                        ["last_command"] = poisoned.Metadata.LastCommand,
                    }));
            }
            return BridgeResponse.Failed(request, new BridgeError(
                Code: "session_failed",
                Message: ExcelBridgeSupport.FormatExceptionDetail(ex),
                Phase: "session",
                Source: ex.Source ?? "xlflow-excel-bridge"));
        }
        finally
        {
            ExcelBridgeSupport.ReleaseComObject(workbook);
            ExcelBridgeSupport.ReleaseComObject(excel);
        }
    }

    private static BridgeResponse Save(BridgeRequest request, SessionCommandArguments args)
    {
        object? excel = null;
        object? workbook = null;
        var workbookPath = ExcelBridgeSupport.NormalizePath(args.WorkbookPath);

        try
        {
            var attached = ExcelBridgeSupport.AttachToSessionWorkbook(workbookPath, args.MetadataPath, args.UseSession);
            excel = attached.Excel;
            workbook = attached.Workbook;
            ExcelBridgeSupport.InvokeViaDynamic(workbook, "Save");
            var metadata = ExcelBridgeSupport.ReadSessionMetadata(args.MetadataPath);
            var owner = metadata?.Owner ?? "managed";
            ExcelBridgeSupport.WriteSessionMetadata(args.MetadataPath, excel, workbookPath, owner, metadata?.SessionId);

            var sessionLog = ExcelBridgeSupport.GetSessionUsageLog(attached.SessionMode);
            var logs = new List<string>();
            if (!string.IsNullOrWhiteSpace(sessionLog))
            {
                logs.Add(sessionLog);
            }
            logs.Add("saved xlflow session workbook");

            return new BridgeResponse
            {
                RequestId = request.RequestId,
                Command = request.Command,
                Logs = logs,
                Extensions = new Dictionary<string, object?>
                {
                    ["target"] = ExcelBridgeSupport.BuildTargetPayload("live_session", workbookPath),
                    ["session"] = ExcelBridgeSupport.BuildSessionPayload(workbookPath, true, attached.SessionMode, false, false),
                    ["workbook"] = ExcelBridgeSupport.BuildWorkbookPayload(workbookPath, true, attached.SessionMode, args.UseSession, true, false, false),
                },
            };
        }
        catch (Exception ex)
        {
            return BridgeResponse.Failed(request, new BridgeError(
                Code: "session_failed",
                Message: ExcelBridgeSupport.FormatExceptionDetail(ex),
                Phase: "session",
                Source: ex.Source ?? "xlflow-excel-bridge"));
        }
        finally
        {
            ExcelBridgeSupport.ReleaseComObject(workbook);
            ExcelBridgeSupport.ReleaseComObject(excel);
        }
    }

    private static BridgeResponse Stop(BridgeRequest request, SessionCommandArguments args)
    {
        object? excel = null;
        object? workbook = null;
        var workbookPath = ExcelBridgeSupport.NormalizePath(args.WorkbookPath);
        var removedStaleMetadata = false;
        var excelProcessId = 0;

        try
        {
            var metadata = ExcelBridgeSupport.ReadSessionMetadata(args.MetadataPath);
            if (metadata is null)
            {
                throw new InvalidOperationException("xlflow session is not running");
            }

            var externalOwner = string.Equals(metadata.Owner, "external", StringComparison.OrdinalIgnoreCase);
            var discardRequired = ShouldDiscardUnsavedChanges(metadata);
            if (RequiresExplicitDiscard(metadata, args.Discard))
            {
                return new BridgeResponse
                {
                    RequestId = request.RequestId,
                    Command = request.Command,
                    Status = BridgeStatus.Failed,
                    Error = new BridgeError(
                        Code: "session_discard_required",
                        Message: "The poisoned session may contain unsafe unsaved workbook state. Retry session stop with Discard=true.",
                        Phase: "session.stop",
                        Source: "xlflow-excel-bridge",
                        Details: new Dictionary<string, object?>
                        {
                            ["workbook_path"] = workbookPath,
                            ["excel_pid"] = metadata.Pid,
                            ["owner"] = metadata.Owner,
                            ["poison_reason"] = metadata.PoisonReason,
                        }),
                    Recovery = BuildRecovery(
                        required: true,
                        reason: "session_discard_required",
                        operation: "session stop",
                        excelProcessId: metadata.Pid,
                        cleanupConfirmed: false,
                        sessionActive: true,
                        sessionOwner: metadata.Owner),
                };
            }
            var discardUnsavedChanges = args.Discard;

            excel = ExcelBridgeSupport.GetSessionExcel(args.MetadataPath);
            if (excel is null)
            {
                var cleanupConfirmed = !ExcelBridgeSupport.IsExcelProcessRunning(metadata.Pid);
                if (args.Discard && !cleanupConfirmed && !externalOwner)
                {
                    return BuildCleanupUnconfirmedResponse(
                        request,
                        workbookPath,
                        metadata.Pid,
                        discardedUnsavedChanges: false);
                }
                if (!args.Discard || cleanupConfirmed)
                {
                    ExcelBridgeSupport.DeleteSessionMetadata(args.MetadataPath);
                    removedStaleMetadata = true;
                }
                return BuildStopResponse(
                    request,
                    workbookPath,
                    false,
                    removedStaleMetadata,
                    excelProcessId: metadata.Pid,
                    excelProcessExited: cleanupConfirmed,
                    recovery: args.Discard
                        ? BuildRecovery(
                            required: !cleanupConfirmed,
                            reason: cleanupConfirmed ? "managed_session_discarded" : "excel_cleanup_unconfirmed",
                            operation: "session stop",
                            excelProcessId: metadata.Pid,
                            cleanupConfirmed,
                            sessionActive: !cleanupConfirmed,
                            sessionOwner: metadata.Owner)
                        : null);
            }
            excelProcessId = ExcelBridgeSupport.GetExcelProcessId(excel);

            try
            {
                workbook = ExcelBridgeSupport.GetOpenWorkbook(excel, workbookPath);
            }
            catch (InvalidOperationException)
            {
                var cleanupConfirmed = !ExcelBridgeSupport.IsExcelProcessRunning(metadata.Pid);
                if (args.Discard && !cleanupConfirmed && !externalOwner)
                {
                    return BuildCleanupUnconfirmedResponse(
                        request,
                        workbookPath,
                        metadata.Pid,
                        discardedUnsavedChanges: false);
                }
                if (!args.Discard || cleanupConfirmed)
                {
                    ExcelBridgeSupport.DeleteSessionMetadata(args.MetadataPath);
                    removedStaleMetadata = true;
                }
                return BuildStopResponse(
                    request,
                    workbookPath,
                    false,
                    removedStaleMetadata,
                    excelProcessId: metadata.Pid,
                    excelProcessExited: cleanupConfirmed,
                    recovery: args.Discard
                        ? BuildRecovery(
                            required: !cleanupConfirmed,
                            reason: cleanupConfirmed ? "managed_session_discarded" : "excel_cleanup_unconfirmed",
                            operation: "session stop",
                            excelProcessId: metadata.Pid,
                            cleanupConfirmed,
                            sessionActive: !cleanupConfirmed,
                            sessionOwner: metadata.Owner)
                        : null);
            }

            if (!discardUnsavedChanges)
            {
                RuntimeInjectionHelper.RemoveTransientRuntimeArtifacts(workbook);
            }
            var wasDirtyKnown = ExcelBridgeSupport.TryGetWorkbookDirtyState(workbook, out var wasDirtyValue);
            var wasDirty = wasDirtyKnown && wasDirtyValue;
            if (externalOwner)
            {
                ExcelBridgeSupport.DeleteSessionMetadata(args.MetadataPath);
                return BuildStopResponse(
                    request,
                    workbookPath,
                    false,
                    false,
                    detachedExternal: true,
                    detachedDirty: wasDirtyKnown ? wasDirtyValue : null,
                    unsafeChangesNotDiscarded: discardUnsavedChanges,
                    recovery: discardUnsavedChanges
                        ? BuildRecovery(
                            required: true,
                            reason: "external_session_detached",
                            operation: "session stop",
                            excelProcessId: excelProcessId,
                            cleanupConfirmed: false,
                            sessionActive: false,
                            sessionOwner: "external")
                        : null);
            }
            if (wasDirty && !discardUnsavedChanges)
            {
                ExcelBridgeSupport.InvokeViaDynamic(workbook, "Save");
            }

            var excelProcessExited = ExcelBridgeSupport.CloseWorkbookAndQuitApplicationAndConfirmExit(workbook, excel, excelProcessId);
            workbook = null;
            excel = null;
            if (!excelProcessExited)
            {
                return BuildCleanupUnconfirmedResponse(
                    request,
                    workbookPath,
                    excelProcessId,
                    discardedUnsavedChanges: discardUnsavedChanges);
            }
            ExcelBridgeSupport.DeleteSessionMetadata(args.MetadataPath);
            return BuildStopResponse(
                request,
                workbookPath,
                wasDirty && !discardUnsavedChanges,
                false,
                discardedUnsavedChanges: discardUnsavedChanges,
                excelProcessId: excelProcessId,
                excelProcessExited: true,
                recovery: discardUnsavedChanges
                    ? BuildRecovery(
                        required: false,
                        reason: "managed_session_discarded",
                        operation: "session stop",
                        excelProcessId: excelProcessId,
                        cleanupConfirmed: true,
                        sessionActive: false,
                        sessionOwner: "managed")
                    : null);
        }
        catch (Exception ex)
        {
            return BridgeResponse.Failed(request, new BridgeError(
                Code: "session_failed",
                Message: ExcelBridgeSupport.FormatExceptionDetail(ex),
                Phase: "session",
                Source: ex.Source ?? "xlflow-excel-bridge"));
        }
        finally
        {
            ExcelBridgeSupport.ReleaseComObject(workbook);
            ExcelBridgeSupport.ReleaseComObject(excel);
        }
    }

    internal static BridgeResponse BuildCleanupUnconfirmedResponse(
        BridgeRequest request,
        string workbookPath,
        int excelProcessId,
        bool discardedUnsavedChanges)
    {
        return new BridgeResponse
        {
            RequestId = request.RequestId,
            Command = request.Command,
            Status = BridgeStatus.Failed,
            Error = new BridgeError(
                Code: "session_stop_cleanup_unconfirmed",
                Message: "The managed Excel session could not be confirmed stopped. Recovery remains required.",
                Phase: "session.stop",
                Source: "xlflow-excel-bridge",
                Details: new Dictionary<string, object?>
                {
                    ["workbook_path"] = workbookPath,
                    ["excel_pid"] = excelProcessId,
                    ["discarded_unsaved_changes"] = discardedUnsavedChanges,
                }),
            Recovery = BuildRecovery(
                required: true,
                reason: "excel_cleanup_unconfirmed",
                operation: "session stop",
                excelProcessId: excelProcessId,
                cleanupConfirmed: false,
                sessionActive: true,
                sessionOwner: "managed"),
        };
    }

    internal static BridgeResponse BuildStopResponse(
        BridgeRequest request,
        string workbookPath,
        bool autoSavedOnStop,
        bool removedStaleMetadata,
        bool detachedExternal = false,
        bool? detachedDirty = false,
        bool discardedUnsavedChanges = false,
        bool unsafeChangesNotDiscarded = false,
        int excelProcessId = 0,
        bool? excelProcessExited = null,
        BridgeRecovery? recovery = null)
    {
        var logs = new List<string>();
        if (detachedExternal)
        {
            logs.Add("detached external Excel session without closing workbook");
            if (detachedDirty != false)
            {
                logs.Add("SAVE REQUIRED: detached workbook has unsaved changes in Excel");
            }
        }
        if (autoSavedOnStop)
        {
            logs.Add("warning: session workbook had unsaved changes before stop");
            logs.Add("auto-saved workbook while stopping xlflow session; prefer xlflow save before stop");
        }
        if (discardedUnsavedChanges)
        {
            logs.Add("discarded unsafe unsaved workbook changes while stopping poisoned xlflow session");
        }
        if (unsafeChangesNotDiscarded)
        {
            logs.Add("UNSAFE CHANGES: close the external workbook in Excel without saving");
        }
        if (removedStaleMetadata)
        {
            logs.Add("cleaned stale xlflow session metadata");
        }
        logs.Add(detachedExternal ? "stopped xlflow external session" : "stopped xlflow Excel session");

        var extensions = new Dictionary<string, object?>
        {
            ["target"] = ExcelBridgeSupport.BuildTargetPayload("live_session", workbookPath),
            ["session"] = ExcelBridgeSupport.BuildSessionPayload(workbookPath, false, "none", false, false),
            ["workbook"] = new Dictionary<string, object?>
            {
                ["path"] = workbookPath,
                ["session"] = false,
                ["session_mode"] = "none",
                ["saved"] = !detachedExternal || detachedDirty == false,
                ["dirty"] = detachedExternal ? detachedDirty : false,
                ["needs_save"] = detachedExternal && detachedDirty != false,
                ["dirty_before_stop"] = detachedExternal ? detachedDirty : autoSavedOnStop,
                ["auto_saved_on_stop"] = autoSavedOnStop,
                ["detached_external"] = detachedExternal,
                ["discarded_unsaved_changes"] = discardedUnsavedChanges,
                ["unsafe_changes_not_discarded"] = unsafeChangesNotDiscarded,
            },
        };
        if (excelProcessId > 0 || excelProcessExited is not null)
        {
            extensions["excel_process"] = new Dictionary<string, object?>
            {
                ["pid"] = excelProcessId > 0 ? excelProcessId : null,
                ["exited"] = excelProcessExited,
            };
        }
        if (autoSavedOnStop || (detachedExternal && detachedDirty != false) || discardedUnsavedChanges || unsafeChangesNotDiscarded)
        {
            extensions["warnings"] = new[]
            {
                new Dictionary<string, object?>
                {
                    ["code"] = discardedUnsavedChanges
                        ? "unsafe_changes_discarded"
                        : unsafeChangesNotDiscarded
                            ? "unsafe_changes_not_discarded"
                            : "save_required",
                    ["message"] = discardedUnsavedChanges
                        ? "The poisoned session was closed without saving, so the unsafe VBA replacement was not persisted."
                        : unsafeChangesNotDiscarded
                            ? "The external workbook may contain a partial VBA replacement. Close it in Excel without saving."
                            : detachedExternal
                                ? "The detached external workbook has unsaved changes. Save it in Excel to persist the cleanup."
                                : "The live session workbook had unsaved changes and was saved while stopping the session.",
                },
            };
        }

        return new BridgeResponse
        {
            RequestId = request.RequestId,
            Command = request.Command,
            Logs = logs,
            Extensions = extensions,
            Recovery = recovery,
        };
    }

    internal static BridgeRecovery BuildRecovery(
        bool required,
        string reason,
        string operation,
        int excelProcessId,
        bool cleanupConfirmed,
        bool sessionActive,
        string sessionOwner)
    {
        return new BridgeRecovery
        {
            Required = required,
            Reason = reason,
            Operation = operation,
            ExcelProcessId = excelProcessId > 0 ? excelProcessId : null,
            CleanupConfirmed = cleanupConfirmed,
            Session = new BridgeRecoverySession
            {
                Active = sessionActive,
                Owner = string.IsNullOrWhiteSpace(sessionOwner) ? "managed" : sessionOwner,
            },
        };
    }

    internal static bool ShouldDiscardUnsavedChanges(SessionMetadata metadata)
    {
        return metadata.Poisoned && metadata.DiscardUnsavedChanges;
    }

    internal static bool RequiresExplicitDiscard(SessionMetadata metadata, bool discardRequested)
    {
        return ShouldDiscardUnsavedChanges(metadata) && !discardRequested;
    }

    internal static Dictionary<string, object?> BuildStatusSessionPayload(
        string workbookPath, bool running, bool open, string mode, bool? dirty, bool needsSave)
    {
        var payload = ExcelBridgeSupport.BuildSessionPayload(workbookPath, running && open, mode, dirty, needsSave);
        payload["running"] = running;
        payload["workbook_open"] = open;
        return payload;
    }

    internal static bool NeedsSaveForStatus(
        bool running,
        bool open,
        bool? dirty,
        SessionMetadata? metadata)
    {
        return running
            && open
            && (dirty is null || dirty == true)
            && (metadata is null || !ShouldDiscardUnsavedChanges(metadata));
    }

    private static void CloseExistingSession(string metadataPath)
    {
        var metadata = ExcelBridgeSupport.ReadSessionMetadata(metadataPath);
        if (metadata is null)
        {
            return;
        }
        if (string.Equals(metadata.Owner, "external", StringComparison.OrdinalIgnoreCase))
        {
            ExcelBridgeSupport.DeleteSessionMetadata(metadataPath);
            return;
        }

        object? excel = null;
        object? workbook = null;
        var excelProcessId = 0;
        try
        {
            excel = ExcelBridgeSupport.GetSessionExcel(metadataPath);
            if (excel is null)
            {
                ExcelBridgeSupport.DeleteSessionMetadata(metadataPath);
                return;
            }
            excelProcessId = ExcelBridgeSupport.GetExcelProcessId(excel);

            try
            {
                workbook = ExcelBridgeSupport.GetOpenWorkbook(excel, metadata.WorkbookPath);
            }
            catch (InvalidOperationException)
            {
                ExcelBridgeSupport.DeleteSessionMetadata(metadataPath);
                return;
            }

            if (!ShouldDiscardUnsavedChanges(metadata)
                && ExcelBridgeSupport.TryGetWorkbookDirtyState(workbook, out var wasDirty)
                && wasDirty)
            {
                ExcelBridgeSupport.InvokeViaDynamic(workbook, "Save");
            }

            ExcelBridgeSupport.CloseWorkbookAndQuitApplication(workbook, excel, excelProcessId);
            workbook = null;
            excel = null;
            ExcelBridgeSupport.DeleteSessionMetadata(metadataPath);
        }
        finally
        {
            ExcelBridgeSupport.ReleaseComObject(workbook);
            ExcelBridgeSupport.ReleaseComObject(excel);
        }
    }

}
