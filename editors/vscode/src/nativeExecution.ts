import type { XlflowCapabilityOperation } from "./capabilities";

// CLI execution metadata is authoritative. Unknown/old metadata remains
// distinct so the caller can apply one conservative legacy policy.
export function parseExecutionSupport(diagnostics: unknown): boolean | undefined {
  if (!record(diagnostics) || !record(diagnostics.execution)) return undefined;
  const execution = diagnostics.execution;
  if (typeof execution.native_excel_available !== "boolean") return undefined;
  return (
    execution.native_excel_available ||
    (execution.windows_delegation_supported === true && execution.wsl_requested === true)
  );
}

function record(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null;
}

function flagValue(args: string[], name: string): string | undefined {
  let value: string | undefined;
  for (let i = 0; i < args.length && args[i] !== "--"; i++) {
    if (args[i] === name) value = args[i + 1];
    else if (args[i].startsWith(name + "=")) value = args[i].slice(name.length + 1);
  }
  return value?.trim().toLowerCase();
}

function enabled(args: string[], name: string): boolean {
  let value = false;
  for (const arg of args) {
    if (arg === "--") break;
    if (arg === name) value = true;
    else if (arg.startsWith(name + "="))
      value = ["1", "t", "true"].includes(arg.slice(name.length + 1).toLowerCase());
  }
  return value;
}

export function requiresExcelExecution(
  operation: XlflowCapabilityOperation,
  args: string[],
): boolean {
  if (enabled(args, "--session")) return true;
  if (operation.commandID === "module.install") return enabled(args, "--push");
  if (operation.commandID === "build" && enabled(args, "--dry-run")) return false;
  const backend = flagValue(args, "--backend") ?? operation.capability.default_backend;
  const selected = backend ? operation.capability.backends?.[backend] : undefined;
  return selected?.requires_excel ?? operation.capability.requires_excel;
}

export function legacyRequiresExcel(args: string[]): boolean {
  const command = args.find((arg) => !arg.startsWith("-"));
  const live = new Set([
    "new",
    "init",
    "run",
    "build",
    "session",
    "save",
    "attach",
    "check",
    "macros",
    "list",
    "runner",
    "process",
    "edit",
    "ui",
    "export-image",
  ]);
  if (command === "test") return !args.includes("list");
  if (command === "pull" || command === "push") return flagValue(args, "--backend") !== "file";
  if (command === "module" && args.includes("install")) return enabled(args, "--push");
  if (command === "inspect" && args.includes("form")) return true;
  if (command === "build" && enabled(args, "--dry-run")) return false;
  if (enabled(args, "--session") || flagValue(args, "--backend") === "excel") return true;
  if (command === "form")
    return args.some((arg) =>
      ["build", "apply", "snapshot", "export-image", "migrate"].includes(arg),
    );
  if (command === "type") return args.includes("init") || args.includes("refresh");
  return command !== undefined && live.has(command);
}
