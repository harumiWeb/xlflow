import * as vscode from "vscode";
import type { XlflowChannels } from "./logging";
import { runXlflowJsonCommand } from "./xlflow";

export const supportedCapabilityVersion = 3;
export const supportedCapabilityVersions = [1, 2, 3] as const;

export interface XlflowBackendCapability {
  requires_excel: boolean;
  selection?: string;
}

export interface XlflowCommandCapability {
  cli_paths: string[];
  resource_scope: string;
  operation_kind: string;
  parallel_safe: boolean;
  retryable_when_busy: boolean;
  default_wait_policy: string;
  recovery_behavior: string;
  requires_excel: boolean;
  default_backend?: string;
  backends?: Record<string, XlflowBackendCapability>;
}

export interface XlflowCapabilities {
  capability_version: number;
  commands: Record<string, XlflowCommandCapability>;
  excel_execution_supported?: boolean;
}

interface XlflowCapabilitiesEnvelope {
  status?: string;
  capabilities?: unknown;
}

export interface XlflowBusyOperation {
  busy: boolean;
  command?: string;
  operationKind?: string;
  resourceScope?: string;
  pid?: number;
  startedAt?: string;
}

export interface XlflowCapabilityOperation {
  commandID: string;
  capability: XlflowCommandCapability;
}

export interface XlflowCapabilityHooks {
  currentBusyOperation(): XlflowBusyOperation | undefined;
  operationStarted(operation: XlflowCapabilityOperation): void;
  operationFinished(): void;
  refreshStatus(): Promise<void>;
}

export class XlflowCapabilitiesService {
  private loadPromise: Promise<XlflowCapabilities | undefined> | undefined;

  constructor(
    private readonly channels: XlflowChannels,
    private readonly hooks: XlflowCapabilityHooks,
  ) {}

  async load(): Promise<XlflowCapabilities | undefined> {
    if (this.loadPromise === undefined) {
      const pending = this.loadOnce();
      this.loadPromise = pending;
      try {
        const capabilities = await pending;
        // A missing/older CLI must not disable coordination for the rest of this
        // extension session: a later availability or path change may make it usable.
        if (capabilities === undefined && this.loadPromise === pending) {
          this.loadPromise = undefined;
        }
        return capabilities;
      } catch (error) {
        if (this.loadPromise === pending) {
          this.loadPromise = undefined;
        }
        throw error;
      }
    }
    return this.loadPromise;
  }

  invalidate(): void {
    this.loadPromise = undefined;
  }

  async beforeManagedCommand(
    args: string[],
  ): Promise<XlflowCapabilityOperation | undefined | "blocked"> {
    const operation = await this.operationForArgs(args);
    if (!(await this.executionSupported(args, operation))) {
      return "blocked";
    }
    if (operation === undefined || !isWorkbookExclusive(operation.capability)) {
      return operation;
    }
    if (!args.includes("--wait")) {
      const busy = await this.refreshBusyOperation();
      if (busy?.busy === true) {
        showBusyAdvisory(operation, busy);
        return "blocked";
      }
    }
    this.hooks.operationStarted(operation);
    return operation;
  }

  async afterManagedCommand(operation: XlflowCapabilityOperation | undefined): Promise<void> {
    if (operation === undefined || !isWorkbookExclusive(operation.capability)) {
      return;
    }
    this.hooks.operationFinished();
    await this.hooks.refreshStatus();
  }

  async beforeTerminalCommand(args: string[]): Promise<boolean> {
    const operation = await this.operationForArgs(args);
    if (!(await this.executionSupported(args, operation))) {
      return false;
    }
    if (
      operation === undefined ||
      !isWorkbookExclusive(operation.capability) ||
      args.includes("--wait")
    ) {
      return true;
    }
    const busy = await this.refreshBusyOperation();
    if (busy?.busy !== true) {
      return true;
    }
    showBusyAdvisory(operation, busy);
    return false;
  }

  async capabilityForArgs(args: string[]): Promise<XlflowCommandCapability | undefined> {
    return (await this.operationForArgs(args))?.capability;
  }

  private async loadOnce(): Promise<XlflowCapabilities | undefined> {
    const result = await runXlflowJsonCommand<XlflowCapabilitiesEnvelope>(
      ["--json", "capabilities"],
      "xlflow capabilities",
      this.channels.output,
      { requireWorkspace: false, showCliUnavailable: false, skipCoordination: true },
    );
    const capabilities = result.exitCode === 0 ? parseCapabilitiesEnvelope(result.json) : undefined;
    await vscode.commands.executeCommand(
      "setContext",
      "xlflow.excelExecutionSupported",
      capabilities?.excel_execution_supported ?? process.platform === "win32",
    );
    return capabilities;
  }

  private async executionSupported(
    args: string[],
    operation: XlflowCapabilityOperation | undefined,
  ): Promise<boolean> {
    const capabilities = await this.load();
    const supported = capabilities?.excel_execution_supported ?? process.platform === "win32";
    if (
      supported ||
      !(operation ? requiresExcelExecution(operation, args) : legacyRequiresExcel(args))
    ) {
      return true;
    }
    void vscode.window.showWarningMessage(
      vscode.l10n.t(
        "This operation requires Windows Excel. Local file and source workflows remain available.",
      ),
    );
    return false;
  }

  private async operationForArgs(args: string[]): Promise<XlflowCapabilityOperation | undefined> {
    const capabilities = await this.load();
    if (capabilities === undefined) {
      return undefined;
    }
    return capabilityOperationForArgs(capabilities, args);
  }

  private async refreshBusyOperation(): Promise<XlflowBusyOperation | undefined> {
    const busy = this.hooks.currentBusyOperation();
    if (busy?.busy !== true) {
      return undefined;
    }
    try {
      await this.hooks.refreshStatus();
    } catch {
      // Retain the existing advisory guard if a status refresh itself fails.
      return busy;
    }
    const refreshed = this.hooks.currentBusyOperation();
    return refreshed?.busy === true ? refreshed : undefined;
  }
}

// Older CLIs do not advertise portable new/init. Keep known live entry points
// conservative while source operations continue to work without metadata.
function legacyRequiresExcel(args: string[]): boolean {
  const live = new Set([
    "new",
    "init",
    "run",
    "test",
    "build",
    "session",
    "save",
    "attach",
    "check",
    "macros",
    "runner",
    "process",
    "edit",
    "ui",
    "export-image",
  ]);
  return (
    args.some((arg) => live.has(arg)) ||
    args.includes("--session") ||
    args.includes("--backend=excel") ||
    (args.includes("--backend") && args[args.indexOf("--backend") + 1] === "excel") ||
    (args.includes("form") &&
      args.some((arg) => ["build", "apply", "snapshot", "export-image"].includes(arg)))
  );
}

export function parseCapabilitiesEnvelope(value: unknown): XlflowCapabilities | undefined {
  if (!isRecord(value) || value.status !== "ok" || !isRecord(value.capabilities)) {
    return undefined;
  }
  const raw = value.capabilities;
  if (
    typeof raw.capability_version !== "number" ||
    !supportedCapabilityVersions.includes(raw.capability_version as 1 | 2 | 3) ||
    !isRecord(raw.commands)
  ) {
    return undefined;
  }
  const commands: Record<string, XlflowCommandCapability> = {};
  for (const [id, descriptor] of Object.entries(raw.commands)) {
    const parsed = parseCommandCapability(descriptor, raw.capability_version);
    if (parsed !== undefined) {
      commands[id] = parsed;
    }
  }
  const execution =
    isRecord(value.diagnostics) && isRecord(value.diagnostics.execution)
      ? value.diagnostics.execution
      : undefined;
  const excelSupported =
    execution && typeof execution.native_excel_available === "boolean"
      ? execution.native_excel_available ||
        (execution.windows_delegation_supported === true && execution.wsl_requested === true)
      : undefined;
  return {
    capability_version: raw.capability_version,
    commands,
    ...(excelSupported === undefined ? {} : { excel_execution_supported: excelSupported }),
  };
}

export function requiresExcelExecution(
  operation: XlflowCapabilityOperation,
  args: string[],
): boolean {
  if (args.includes("--session") || args.includes("--session=true")) return true;
  if (operation.commandID === "module.install")
    return args.includes("--push") || args.includes("--push=true");
  if (operation.commandID === "build" && args.includes("--dry-run")) return false;
  const backendIndex = args.indexOf("--backend");
  const backend =
    args.find((arg) => arg.startsWith("--backend="))?.slice("--backend=".length) ??
    (backendIndex >= 0 ? args[backendIndex + 1] : operation.capability.default_backend);
  const selected = backend ? operation.capability.backends?.[backend] : undefined;
  return selected?.requires_excel ?? operation.capability.requires_excel;
}

export function capabilityOperationForArgs(
  capabilities: XlflowCapabilities,
  args: string[],
): XlflowCapabilityOperation | undefined {
  let best: XlflowCapabilityOperation | undefined;
  let bestMatchLength = 0;
  for (const [commandID, capability] of Object.entries(capabilities.commands)) {
    const matchLength = matchedCliPathLength(args, capability.cli_paths);
    if (matchLength === undefined) {
      continue;
    }
    if (best === undefined || matchLength > bestMatchLength) {
      best = { commandID, capability };
      bestMatchLength = matchLength;
    }
  }
  return best;
}

export function isWorkbookExclusive(capability: XlflowCommandCapability): boolean {
  return capability.resource_scope === "workbook" && capability.parallel_safe === false;
}

function parseCommandCapability(
  value: unknown,
  capabilityVersion: number,
): XlflowCommandCapability | undefined {
  if (
    !isRecord(value) ||
    !Array.isArray(value.cli_paths) ||
    !value.cli_paths.every(isNonEmptyString)
  ) {
    return undefined;
  }
  const resourceScope = value.resource_scope;
  const operationKind = value.operation_kind;
  const defaultWaitPolicy = value.default_wait_policy;
  const recoveryBehavior = value.recovery_behavior;
  if (
    !isNonEmptyString(resourceScope) ||
    !isNonEmptyString(operationKind) ||
    !isNonEmptyString(defaultWaitPolicy) ||
    !isNonEmptyString(recoveryBehavior)
  ) {
    return undefined;
  }
  if (
    typeof value.parallel_safe !== "boolean" ||
    typeof value.retryable_when_busy !== "boolean" ||
    typeof value.requires_excel !== "boolean"
  ) {
    return undefined;
  }
  const result: XlflowCommandCapability = {
    cli_paths: value.cli_paths,
    resource_scope: resourceScope,
    operation_kind: operationKind,
    parallel_safe: value.parallel_safe,
    retryable_when_busy: value.retryable_when_busy,
    default_wait_policy: defaultWaitPolicy,
    recovery_behavior: recoveryBehavior,
    requires_excel: value.requires_excel,
  };
  if (
    capabilityVersion >= 2 &&
    (value.default_backend !== undefined || value.backends !== undefined)
  ) {
    if (!isNonEmptyString(value.default_backend) || !isRecord(value.backends)) {
      return undefined;
    }
    const backends: Record<string, XlflowBackendCapability> = {};
    for (const [name, backend] of Object.entries(value.backends)) {
      if (
        !isNonEmptyString(name) ||
        !isRecord(backend) ||
        typeof backend.requires_excel !== "boolean"
      ) {
        return undefined;
      }
      const selection = backend.selection;
      const parsedBackend: XlflowBackendCapability = { requires_excel: backend.requires_excel };
      if (capabilityVersion >= 3 && selection !== undefined) {
        if (!isNonEmptyString(selection)) {
          return undefined;
        }
        parsedBackend.selection = selection;
      }
      backends[name] = parsedBackend;
    }
    if (backends[value.default_backend] === undefined) {
      return undefined;
    }
    result.default_backend = value.default_backend;
    result.backends = backends;
  }
  return result;
}

function matchedCliPathLength(args: string[], cliPaths: string[]): number | undefined {
  const selectorOffset = commandSelectorOffset(args);
  if (selectorOffset === undefined) {
    return undefined;
  }
  let bestLength: number | undefined;
  for (const path of cliPaths) {
    const cliPath = cliPathParts(path);
    if (cliPath.every((part, index) => args[selectorOffset + index] === part)) {
      bestLength = Math.max(bestLength ?? 0, cliPath.length);
    }
  }
  return bestLength;
}

function commandSelectorOffset(args: string[]): number | undefined {
  for (let index = 0; index < args.length; index += 1) {
    const arg = args[index];
    if (arg === "--") {
      return undefined;
    }
    if (!arg.startsWith("-")) {
      return index;
    }
    if (isGlobalBooleanFlag(arg)) {
      continue;
    }
    if (isGlobalValueFlag(arg)) {
      if (!arg.includes("=")) {
        index += 1;
      }
      continue;
    }
    // The selector cannot be identified safely when an unknown option precedes it.
    return undefined;
  }
  return undefined;
}

function isGlobalBooleanFlag(arg: string): boolean {
  return (
    arg === "--json" || arg.startsWith("--json=") || arg === "--wait" || arg.startsWith("--wait=")
  );
}

function isGlobalValueFlag(arg: string): boolean {
  return (
    arg === "--bridge" ||
    arg.startsWith("--bridge=") ||
    arg === "--wait-timeout" ||
    arg.startsWith("--wait-timeout=")
  );
}

function cliPathParts(path: string): string[] {
  // The public contract keeps selectors as complete CLI-path strings, e.g. "form build".
  return path.trim().split(/\s+/).filter(Boolean);
}

function showBusyAdvisory(operation: XlflowCapabilityOperation, busy: XlflowBusyOperation): void {
  const owner = busy.command ?? vscode.l10n.t("another xlflow operation");
  void vscode.window.showWarningMessage(
    vscode.l10n.t(
      "{command} is currently using this workbook. {requested} was not started; retry after it completes or use an explicit wait action.",
      { command: owner, requested: operation.commandID },
    ),
  );
}

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null;
}

function isNonEmptyString(value: unknown): value is string {
  return typeof value === "string" && value.trim().length > 0;
}
