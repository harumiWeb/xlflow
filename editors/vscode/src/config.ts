import * as vscode from "vscode";

export type TraceServer = "off" | "messages" | "verbose";

export interface XlflowConfig {
  path: string;
  lspEnabled: boolean;
  lspPortableOnly: boolean;
  lspLogFile: string;
  lspLogFileConfigured: boolean;
  lspPerformanceLogging: boolean;
  lspTraceServer: TraceServer;
  codeLensEnabled: boolean;
  codeLensRunProcedure: boolean;
  codeLensRunTests: boolean;
  codeLensUserFormEvents: boolean;
  runSaveBeforeRun: boolean;
  completionTriggerSuggestInStatements: boolean;
  completionProgIdsInStrings: boolean;
  testingAutoDiscover: boolean;
}

/**
 * The Extension Host launch configuration uses this variable to point at the
 * Go binary built from the current checkout. It is intentionally an
 * environment variable rather than a workspace setting so F5 does not alter
 * the user's normal xlflow executable selection.
 */
export const vscodeDebugExecutableEnvironmentVariable = "XLFLOW_VSCODE_DEBUG_PATH";

export function vscodeDebugExecutablePath(
  environment: NodeJS.ProcessEnv = process.env,
): string | undefined {
  const value = environment[vscodeDebugExecutableEnvironmentVariable]?.trim();
  return value === undefined || value.length === 0 ? undefined : value;
}

export function effectiveXlflowPath(
  configuredPath: string,
  environment: NodeJS.ProcessEnv = process.env,
): string {
  return vscodeDebugExecutablePath(environment) ?? (configuredPath.trim() || "xlflow");
}

export function readConfig(): XlflowConfig {
  const config = vscode.workspace.getConfiguration("xlflow");
  return {
    path: effectiveXlflowPath(readString(config, "path", "xlflow")),
    lspEnabled: config.get<boolean>("lsp.enabled", true),
    lspPortableOnly: config.get<boolean>("lsp.portableOnly", false),
    lspLogFile: readString(config, "lsp.logFile", ".xlflow/lsp.log"),
    lspLogFileConfigured: hasConfiguredValue(config, "lsp.logFile"),
    lspPerformanceLogging: config.get<boolean>("lsp.performanceLogging", false),
    lspTraceServer: readTraceServer(config),
    codeLensEnabled: config.get<boolean>("codeLens.enabled", true),
    codeLensRunProcedure: config.get<boolean>("codeLens.runProcedure", true),
    codeLensRunTests: config.get<boolean>("codeLens.runTests", true),
    codeLensUserFormEvents: config.get<boolean>("codeLens.userFormEvents", false),
    runSaveBeforeRun: config.get<boolean>("run.saveBeforeRun", true),
    completionTriggerSuggestInStatements: config.get<boolean>(
      "completion.triggerSuggestInStatements",
      true,
    ),
    completionProgIdsInStrings: config.get<boolean>("completion.progIdsInStrings", true),
    testingAutoDiscover: config.get<boolean>("testing.autoDiscover", true),
  };
}

function hasConfiguredValue(config: vscode.WorkspaceConfiguration, key: string): boolean {
  const inspected = config.inspect(key);
  return (
    inspected?.globalValue !== undefined ||
    inspected?.workspaceValue !== undefined ||
    inspected?.workspaceFolderValue !== undefined
  );
}

function readString(config: vscode.WorkspaceConfiguration, key: string, fallback: string): string {
  const value = config.get<string>(key, fallback).trim();
  return value.length === 0 ? fallback : value;
}

function readTraceServer(config: vscode.WorkspaceConfiguration): TraceServer {
  const value = config.get<string>("lsp.trace.server", "messages");
  if (value === "off" || value === "messages" || value === "verbose") {
    return value;
  }
  return "messages";
}
