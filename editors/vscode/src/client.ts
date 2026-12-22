import type { ChildProcess } from "child_process";
import * as vscode from "vscode";
import {
  LanguageClient,
  LanguageClientOptions,
  ServerOptions,
  Trace,
  TransportKind,
} from "vscode-languageclient/node";
import type { XlflowCliAvailabilityService } from "./cliAvailability";
import { readConfig, TraceServer, XlflowConfig } from "./config";
import { lspPolicyArgs, portableLspFailure } from "./lspPolicy";
import { XlflowChannels } from "./logging";
import { readFormsRootFromToml } from "./sidebar";
import {
  hasCompletionResult,
  hasDefinitionResult,
  hasHoverResult,
  completionResultCount,
  StartupTelemetry,
} from "./startupTelemetry";
import { resolveWorkspaceRoot } from "./xlflow";
import type {
  UserFormEventEditRequest,
  UserFormEventEditResult,
  UserFormEventsRequest,
  UserFormEventsResult,
} from "./userFormEditor/events";
import type {
  PreviewResult,
  EditResult,
  CopyResult,
  SemanticOperation,
} from "./userFormEditor/protocol";
import { isProductivityOperation } from "./userFormEditor/protocol";

class StartupLanguageClient extends LanguageClient {
  public constructor(
    id: string,
    name: string,
    serverOptions: ServerOptions,
    private readonly executable: string,
    clientOptions: LanguageClientOptions,
    private readonly current: () => boolean,
    private readonly onInitialized: () => void,
  ) {
    super(id, name, serverOptions, clientOptions);
  }

  private child?: ChildProcess;
  private uncertain = false;
  private exited: Promise<void> = Promise.resolve();
  private stopRejected = false;

  public get ownsChild(): boolean {
    return this.uncertain || this.child !== undefined;
  }

  // Keep the dependency's executable transport and delayed process cleanup.
  protected override async createMessageTransports(encoding: string) {
    if (!this.current() || this.ownsChild) throw new Error("LSP launch superseded or still owned");
    this.uncertain = true;
    try {
      return await super.createMessageTransports(encoding);
    } catch (error) {
      // 10.0.0 executable/stdio: only the no-pid branch rejects with this
      // primitive string. Recheck this contract on dependency upgrades.
      const failure = "Launching server using command " + this.executable + " failed.";
      if (typeof error === "string" && (error === failure || error.startsWith(failure + " "))) {
        this.uncertain = false;
      }
      throw error;
    } finally {
      const child = this.serverProcess;
      if (child) {
        this.uncertain = false;
        this.child = child;
        this.exited = new Promise<void>((resolve) => {
          const finish = () => {
            if (this.child === child) this.child = undefined;
            resolve();
          };
          child.once("exit", finish);
          child.once("close", finish);
          if (child.exitCode != null || child.signalCode != null) finish();
        });
      }
    }
  }

  public async stopAndConfirm(): Promise<void> {
    if (this.stopRejected && !this.ownsChild) return;
    try {
      await this.stop();
    } catch (error) {
      this.stopRejected = true;
      throw error;
    }
    if (this.uncertain || (this.stopRejected && this.child)) {
      throw new Error("LSP process exit still unconfirmed");
    }
    await this.exited;
  }

  public pendingStart?: Promise<void>;

  public override async start(): Promise<void> {
    // The library can call start again after a connection closes.
    if (!this.current()) return;
    const pending = super.start();
    this.pendingStart = pending;
    try {
      await pending;
      if (this.current()) this.onInitialized();
    } finally {
      if (this.pendingStart === pending) this.pendingStart = undefined;
    }
  }
}

export function userFormSpecLSPGlob(formsRoot = "src/forms"): string {
  const normalizedRoot = formsRoot.replace(/\\/g, "/").replace(/^\/+|\/+$/g, "");
  return `**/${normalizedRoot || "src/forms"}/specs/*.{yaml,yml,json}`;
}

export class XlflowLanguageClientManager implements vscode.Disposable {
  private readonly previewState = new vscode.EventEmitter<void>();
  public readonly onDidChangePreviewConnection = this.previewState.event;
  private previewGeneration = 0;

  public async requestUserFormPreview(document: vscode.TextDocument): Promise<PreviewResult> {
    const client = this.client;
    const generation = this.previewGeneration;
    const folder = vscode.workspace.getWorkspaceFolder(document.uri);
    if (!client || !client.isRunning())
      throw new Error(vscode.l10n.t("Enable xlflow LSP to use the UserForm Designer."));
    if (folder?.uri.toString() !== this.workspaceFolderKey) {
      throw new Error(
        vscode.l10n.t("Select this form's project in xlflow before opening its designer."),
      );
    }
    const experimental = client.initializeResult?.capabilities.experimental as
      | {
          userFormPreview?: boolean;
          userFormEdit?: boolean;
          userFormPropertyEdit?: boolean;
          userFormPropertyEditors?: number;
          userFormStructuralEdit?: boolean;
          userFormParentEdit?: boolean;
          userFormPageEdit?: boolean;
          userFormTabEdit?: boolean;
          userFormProductivityEdit?: boolean;
          userFormEvents?: number;
        }
      | undefined;
    if (experimental?.userFormPreview !== true)
      throw new Error(vscode.l10n.t("Update xlflow to a version supporting UserForm previews."));
    const result = await client.sendRequest<PreviewResult>("xlflow/userFormPreview", {
      uri: document.uri.toString(),
      version: document.version,
      text: document.getText(),
      ...(experimental.userFormPropertyEditors === 1 ? { propertyEditorVersion: 1 } : {}),
    });
    if (generation !== this.previewGeneration || client !== this.client)
      throw new Error("The language server connection changed.");
    return {
      ...result,
      editable: experimental.userFormEdit === true,
      propertyEditorVersion: experimental.userFormPropertyEditors === 1 ? 1 : undefined,
      propertyEditable:
        experimental.userFormPropertyEdit === true && result.propertyGrid !== undefined,
      structuralEditable: experimental.userFormStructuralEdit === true,
      parentEditable: experimental.userFormParentEdit === true,
      pageEditable: experimental.userFormPageEdit === true,
      tabEditable: experimental.userFormTabEdit === true,
      productivityEditable: experimental.userFormProductivityEdit === true,
      eventEditable: experimental.userFormEvents === 1,
    };
  }

  public async requestUserFormEdit(
    document: vscode.TextDocument,
    version: number,
    text: string,
    operations: SemanticOperation[],
  ): Promise<EditResult> {
    const client = this.client;
    const generation = this.previewGeneration;
    const folder = vscode.workspace.getWorkspaceFolder(document.uri);
    if (!client?.isRunning() || folder?.uri.toString() !== this.workspaceFolderKey)
      throw new Error(
        vscode.l10n.t("Select this form's project and enable xlflow LSP to edit the form."),
      );
    const experimental = client.initializeResult?.capabilities.experimental as
      | {
          userFormEdit?: boolean;
          userFormPropertyEdit?: boolean;
          userFormPropertyEditors?: number;
          userFormStructuralEdit?: boolean;
          userFormParentEdit?: boolean;
          userFormPageEdit?: boolean;
          userFormTabEdit?: boolean;
          userFormProductivityEdit?: boolean;
        }
      | undefined;
    if (
      operations.some(
        (op) =>
          op.type === "setGeometry" ||
          ((op.type === "setControlProperty" || op.type === "setFormProperty") &&
            typeof op.value === "object" &&
            op.value !== null),
      ) &&
      experimental?.userFormPropertyEditors !== 1
    )
      throw new Error(vscode.l10n.t("Update xlflow to support UserForm property editors."));
    if (operations.some(isProductivityOperation) && experimental?.userFormProductivityEdit !== true)
      throw new Error(
        vscode.l10n.t("Update xlflow to a version supporting Designer productivity edits."),
      );
    if (
      operations.some((op) =>
        [
          "moveControls",
          "alignControls",
          "distributeControls",
          "sameSizeControls",
          "reorderControls",
        ].includes(op.type),
      ) &&
      experimental?.userFormEdit !== true
    )
      throw new Error(vscode.l10n.t("Update xlflow to a version supporting UserForm edits."));
    if (
      operations.some((op) => op.type === "removeControls" || op.type === "pasteControls") &&
      experimental?.userFormStructuralEdit !== true
    )
      throw new Error(
        vscode.l10n.t("Update xlflow to a version supporting UserForm structural edits."),
      );
    if (
      operations.some((op) => op.type === "setTabOrder") &&
      experimental?.userFormPropertyEdit !== true
    )
      throw new Error(
        vscode.l10n.t("Update xlflow to a version supporting UserForm property edits."),
      );
    if (
      operations.some((op) => op.type === "pasteControls" && op.parentId !== "") &&
      experimental?.userFormParentEdit !== true
    )
      throw new Error(
        vscode.l10n.t("Changing parents requires an xlflow version supporting parent edits."),
      );
    if (
      operations.some(
        (op) => op.type === "moveControl" || op.type === "resizeControl" || op.type === "setParent",
      ) &&
      experimental?.userFormEdit !== true
    )
      throw new Error(vscode.l10n.t("Update xlflow to a version supporting UserForm edits."));
    if (
      operations.some((op) => op.type === "addControl" || op.type === "removeControl") &&
      experimental?.userFormStructuralEdit !== true
    )
      throw new Error(
        vscode.l10n.t("Update xlflow to a version supporting UserForm structural edits."),
      );
    if (
      operations.some(
        (op) =>
          op.type === "setParent" ||
          (op.type === "addControl" && op.control.parentId !== undefined),
      ) &&
      experimental?.userFormParentEdit !== true
    )
      throw new Error(
        vscode.l10n.t("Changing parents requires an xlflow version supporting parent edits."),
      );
    if (
      operations.some((op) => op.type === "setFormProperty" || op.type === "setControlProperty") &&
      experimental?.userFormPropertyEdit !== true
    )
      throw new Error(
        vscode.l10n.t("Update xlflow to a version supporting UserForm property edits."),
      );
    if (
      operations.some(
        (op) =>
          ["addPage", "removePage", "reorderPage"].includes(op.type) ||
          (op.type === "addControl" && op.control.type === "MultiPage"),
      ) &&
      experimental?.userFormPageEdit !== true
    )
      throw new Error(
        vscode.l10n.t(
          "Collection editing requires an xlflow version supporting Page or tab edits.",
        ),
      );
    if (
      operations.some(
        (op) =>
          ["addTab", "removeTab", "reorderTab", "setTabProperty"].includes(op.type) ||
          (op.type === "addControl" && op.control.type === "TabStrip"),
      ) &&
      experimental?.userFormTabEdit !== true
    )
      throw new Error(
        vscode.l10n.t(
          "Collection editing requires an xlflow version supporting Page or tab edits.",
        ),
      );
    const result = await client.sendRequest<EditResult>("xlflow/userFormEdit", {
      uri: document.uri.toString(),
      version,
      text,
      operations,
    });
    if (generation !== this.previewGeneration || client !== this.client)
      throw new Error(vscode.l10n.t("The language server connection changed."));
    return result;
  }
  public async requestUserFormPicture(
    request: import("./userFormEditor/pictures").PictureValidationRequest,
  ): Promise<import("./userFormEditor/pictures").PictureValidationResult> {
    const client = this.client;
    const generation = this.previewGeneration;
    const uri = vscode.Uri.parse(request.uri);
    if (
      !client?.isRunning() ||
      vscode.workspace.getWorkspaceFolder(uri)?.uri.toString() !== this.workspaceFolderKey ||
      (
        client.initializeResult?.capabilities.experimental as
          | { userFormPicture?: boolean }
          | undefined
      )?.userFormPicture !== true
    )
      throw new Error(vscode.l10n.t("Update xlflow to support UserForm picture selection."));
    const result = await client.sendRequest<
      import("./userFormEditor/pictures").PictureValidationResult
    >("xlflow/userFormPicture", request);
    if (generation !== this.previewGeneration || client !== this.client)
      throw new Error(vscode.l10n.t("The language server connection changed."));
    return result;
  }
  public async requestUserFormCopy(
    document: vscode.TextDocument,
    version: number,
    text: string,
    controlIds: string[],
  ): Promise<CopyResult> {
    const client = this.client;
    const generation = this.previewGeneration;
    const folder = vscode.workspace.getWorkspaceFolder(document.uri);
    if (!client?.isRunning() || folder?.uri.toString() !== this.workspaceFolderKey)
      throw new Error(
        vscode.l10n.t("Select this form's project and enable xlflow LSP to edit the form."),
      );
    const experimental = client.initializeResult?.capabilities.experimental as
      | { userFormProductivityEdit?: boolean }
      | undefined;
    if (experimental?.userFormProductivityEdit !== true)
      throw new Error(
        vscode.l10n.t("Update xlflow to a version supporting Designer productivity edits."),
      );
    const result = await client.sendRequest<CopyResult>("xlflow/userFormCopy", {
      uri: document.uri.toString(),
      version,
      text,
      controlIds,
    });
    if (generation !== this.previewGeneration || client !== this.client)
      throw new Error(vscode.l10n.t("The language server connection changed."));
    return result;
  }

  public async requestUserFormEvents(
    document: vscode.TextDocument,
    request: UserFormEventsRequest,
  ): Promise<UserFormEventsResult> {
    const client = this.client;
    const generation = this.previewGeneration;
    const folder = vscode.workspace.getWorkspaceFolder(document.uri);
    const experimental = client?.initializeResult?.capabilities.experimental as
      | { userFormEvents?: number }
      | undefined;
    if (
      !client?.isRunning() ||
      folder?.uri.toString() !== this.workspaceFolderKey ||
      experimental?.userFormEvents !== 1
    )
      throw new Error(vscode.l10n.t("Update xlflow to a version supporting UserForm events."));
    if (request.uri !== document.uri.toString())
      throw new Error(vscode.l10n.t("The UserForm source changed. Retry the event operation."));
    const result = await client.sendRequest<UserFormEventsResult>("xlflow/userFormEvents", request);
    if (generation !== this.previewGeneration || client !== this.client)
      throw new Error(vscode.l10n.t("The language server connection changed."));
    return result;
  }

  public async requestUserFormEventEdit(
    document: vscode.TextDocument,
    request: UserFormEventEditRequest,
  ): Promise<UserFormEventEditResult> {
    const client = this.client;
    const generation = this.previewGeneration;
    const folder = vscode.workspace.getWorkspaceFolder(document.uri);
    const codeUri = vscode.Uri.parse(request.codeURI);
    const codeFolder = vscode.workspace.getWorkspaceFolder(codeUri);
    const experimental = client?.initializeResult?.capabilities.experimental as
      | { userFormEvents?: number }
      | undefined;
    if (
      !client?.isRunning() ||
      folder?.uri.toString() !== this.workspaceFolderKey ||
      codeFolder?.uri.toString() !== this.workspaceFolderKey ||
      codeUri.scheme !== "file" ||
      experimental?.userFormEvents !== 1
    )
      throw new Error(vscode.l10n.t("Update xlflow to a version supporting UserForm events."));
    if (request.uri !== document.uri.toString())
      throw new Error(vscode.l10n.t("The UserForm source changed. Retry the event operation."));
    const result = await client.sendRequest<UserFormEventEditResult>(
      "xlflow/userFormEventEdit",
      request,
    );
    if (generation !== this.previewGeneration || client !== this.client)
      throw new Error(vscode.l10n.t("The language server connection changed."));
    return result;
  }
  private client: StartupLanguageClient | undefined;
  private retiring: StartupLanguageClient | undefined;
  private epoch = 0;
  private cancelDiscovery?: () => void;

  private invalidateStart(): number {
    const epoch = ++this.epoch;
    this.cancelDiscovery?.();
    this.cancelDiscovery = undefined;
    return epoch;
  }

  private async discoverProject(current: () => boolean) {
    const cancelled = new Promise<undefined>((resolve) => {
      this.cancelDiscovery = () => resolve(undefined);
    });
    // Only abandon discovery. Once a client exists, startup and retirement
    // must finish under the existing process ownership rules.
    const discover = async () => {
      const folder = await resolveWorkspaceRoot({ prompt: false, fallbackToFirst: true });
      if (!current()) return;
      this.startup?.mark("workspaceResolutionComplete");
      this.startup?.mark("projectConfigDiscoveryStart");
      const [xlflowProject, formSpecGlob] = await Promise.all([
        hasXlflowConfig(folder),
        userFormSpecGlobForWorkspace(folder),
      ]);
      return { folder, xlflowProject, formSpecGlob };
    };
    try {
      return await Promise.race([discover(), cancelled]);
    } finally {
      this.cancelDiscovery = undefined;
    }
  }

  private disposed = false;
  private lifecycle = Promise.resolve();

  private enqueue(operation: () => Promise<void>): Promise<void> {
    const result = this.lifecycle.then(operation);
    this.lifecycle = result.catch(() => undefined);
    return result;
  }

  private workspaceFolderKey: string | undefined;
  private suggestTimer: NodeJS.Timeout | undefined;
  private stateSubscription: vscode.Disposable | undefined;
  private hasStarted = false;
  private startup: StartupTelemetry | undefined;

  public constructor(
    private readonly channels: XlflowChannels,
    cliAvailabilityOrStartup?: XlflowCliAvailabilityService | StartupTelemetry,
    startup?: StartupTelemetry,
  ) {
    // Keep the pre-#757 constructor shape source-compatible for callers that
    // still pass the availability service. The service is no longer a startup
    // dependency because process launch is the availability check.
    this.startup =
      startup ??
      (cliAvailabilityOrStartup instanceof StartupTelemetry ? cliAvailabilityOrStartup : undefined);
  }

  public start(): Promise<void> {
    const epoch = this.epoch;
    return this.enqueue(() => this.startOwned(epoch));
  }

  private async startOwned(epoch: number): Promise<void> {
    const current = () => !this.disposed && epoch === this.epoch;
    if (!current()) return;
    if (this.retiring) await this.stopOwned();
    if (!current()) return;
    const config = readConfig();
    if (!config.lspEnabled) {
      this.hasStarted = true;
      this.channels.output.info("xlflow LSP is disabled by xlflow.lsp.enabled.");
      return;
    }
    if (this.client !== undefined) {
      return;
    }
    if (this.startup !== undefined) {
      if (this.startup.isEnabled !== config.lspPerformanceLogging) {
        this.startup = this.startup.withEnabled(config.lspPerformanceLogging);
      } else if (this.hasStarted) {
        this.startup = this.startup.newAttempt();
      }
    }
    this.hasStarted = true;

    this.startup?.mark("workspaceResolutionStart");

    if (!current()) return;
    const discovered = await this.discoverProject(current);
    if (!discovered || !current() || this.client) return;
    const { folder, xlflowProject, formSpecGlob } = discovered;
    const cwd = folder?.uri.fsPath;
    const workspaceFolderKey = folder?.uri.toString();
    this.startup?.mark("projectConfigDiscoveryComplete");
    const latest = readConfig();
    if (
      !latest.lspEnabled ||
      latest.path !== config.path ||
      latest.lspPortableOnly !== config.lspPortableOnly
    )
      return;
    const args = lspServerArgsForProject(config, xlflowProject);
    const codeLens = lspCodeLensOptions(config, xlflowProject);
    const startupEnv =
      this.startup?.isEnabled === true
        ? { ...process.env, XLFLOW_LSP_STARTUP_ID: this.startup.id }
        : undefined;
    const serverOptions: ServerOptions = {
      command: config.path,
      args,
      transport: TransportKind.stdio,
      options:
        cwd === undefined && startupEnv === undefined
          ? undefined
          : { ...(cwd === undefined ? {} : { cwd }), env: startupEnv },
    };
    let telemetry = this.startup;
    const clientOptions: LanguageClientOptions = {
      documentSelector: [
        { scheme: "file", language: "vba" },
        { scheme: "file", pattern: "**/*.{bas,cls,frm}" },
        { scheme: "file", pattern: formSpecGlob },
      ],
      synchronize: {
        fileEvents: [
          vscode.workspace.createFileSystemWatcher("**/*.{bas,cls,frm}"),
          vscode.workspace.createFileSystemWatcher(formSpecGlob),
        ],
      },
      outputChannel: this.channels.output,
      traceOutputChannel: this.channels.trace,
      initializationOptions: {
        codeLens,
        declarationPriority: declarationPriorityInitializationOptions(),
      },
      middleware: {
        didOpen: (document, next) => {
          const requestTelemetry = telemetry;
          return next(document).then(() => {
            requestTelemetry?.mark("firstDidOpenSent");
          });
        },
        provideHover: async (document, position, token, next) => {
          const requestTelemetry = telemetry;
          const result = await next(document, position, token);
          if (!token.isCancellationRequested && hasHoverResult(result)) {
            requestTelemetry?.mark("firstHoverHandled", { resultCount: 1 });
          }
          return result;
        },
        provideDefinition: async (document, position, token, next) => {
          const requestTelemetry = telemetry;
          const result = await next(document, position, token);
          if (!token.isCancellationRequested && hasDefinitionResult(result)) {
            const resultCount = Array.isArray(result) ? result.length : 1;
            requestTelemetry?.mark("firstDefinitionHandled", { resultCount });
          }
          return result;
        },
        provideCompletionItem: async (document, position, context, token, next) => {
          const requestTelemetry = telemetry;
          const result = await next(document, position, context, token);
          if (!token.isCancellationRequested && hasCompletionResult(result)) {
            requestTelemetry?.mark("firstCompletionHandled", {
              resultCount: completionResultCount(result),
            });
          }
          return result;
        },
      },
    };

    const client: StartupLanguageClient = new StartupLanguageClient(
      "xlflow-vscode",
      "xlflow",
      serverOptions,
      config.path,
      clientOptions,
      () => current() && this.client === client,
      () => telemetry?.mark("initializedSent"),
    );
    this.client = client;
    let processStartObserved = false;
    const stateSubscription = client.onDidChangeState((event) => {
      if (!current() || this.client !== client) return;
      this.previewGeneration++;
      this.previewState.fire();
      // State.Starting is the closest public boundary to child-process spawn;
      // the language-client package does not expose the enum from its node entrypoint.
      if (event.newState === 3) {
        const restarting = processStartObserved;
        if (restarting && telemetry?.isEnabled === true) {
          telemetry = telemetry.newAttempt();
          this.startup = telemetry;
          if (startupEnv !== undefined) {
            startupEnv.XLFLOW_LSP_STARTUP_ID = telemetry.id;
          }
          telemetry.mark("languageClientStart");
        }
        processStartObserved = true;
        telemetry?.mark("serverProcessSpawned");
        if (restarting) {
          telemetry?.mark("initializeRequestSent");
        }
      } else if (event.newState === 2) {
        telemetry?.mark("initializeResponseReceived");
      } else if (event.newState === 4) {
        telemetry?.mark("languageClientStartFailed", { outcome: "error" });
      }
    });
    this.stateSubscription = stateSubscription;

    const startAttemptTelemetry = telemetry;
    try {
      startAttemptTelemetry?.mark("languageClientStart");
      // start() publishes State.Starting before its first asynchronous
      // connection step, so the process boundary is observed before the
      // initialize request is recorded below.
      const startPromise = client.start();
      startAttemptTelemetry?.mark("initializeRequestSent");
      await startPromise;
      if (!current()) return;
      this.workspaceFolderKey = workspaceFolderKey;
      this.previewGeneration++;
      this.previewState.fire();
      await client.setTrace(toProtocolTrace(config.lspTraceServer));
      if (!current()) return;
      this.notifyActiveDocument(vscode.window.activeTextEditor?.document);
      const logDescription = args.includes("--log-file")
        ? ` with log file ${config.lspLogFile}`
        : " without workspace log file";
      this.channels.output.info(
        `Started xlflow lsp --stdio${cwd === undefined ? "" : ` in ${cwd}`}${logDescription}`,
      );
    } catch (error) {
      try {
        await this.stopOwned();
      } catch (cleanupError) {
        this.channels.output.error(`Failed to stop xlflow lsp: ${String(cleanupError)}`);
      }
      startAttemptTelemetry?.mark("languageClientStartFailed", { outcome: "error" });
      this.channels.output.error(`Failed to start xlflow lsp --stdio: ${String(error)}`);
      if (config.lspPortableOnly) {
        throw new Error(`${portableLspFailure} ${String(error)}`);
      }
      throw error;
    }
  }

  public stop(): Promise<void> {
    this.invalidateStart();
    return this.enqueue(() => this.stopOwned());
  }

  private async stopOwned(): Promise<void> {
    this.previewGeneration++;
    this.previewState.fire();
    const client = this.retiring ?? this.client;
    this.retiring = client;
    this.client = undefined;
    this.workspaceFolderKey = undefined;
    this.stateSubscription?.dispose();
    this.stateSubscription = undefined;
    this.clearPendingSuggest();
    // Never drop a rejected stop or launch over a client still starting.
    if (client) {
      await client.pendingStart?.catch(() => undefined);
      try {
        await client.stopAndConfirm();
      } catch (error) {
        if (!client.ownsChild) {
          this.retiring = undefined;
          throw error;
        }
        this.channels.output.error(
          "LSP stop was not confirmed; the previous client remains owned and a replacement will not launch. If stopping keeps failing, reload the VS Code window before retrying. " +
            String(error),
        );
        throw error;
      }
      this.retiring = undefined;
    }
  }

  public async restart(): Promise<void> {
    this.channels.output.info("Restarting xlflow language server.");
    const epoch = this.invalidateStart();
    await this.enqueue(async () => {
      await this.stopOwned();
      await this.startOwned(epoch);
    });
  }

  public async restartIfWorkspaceChanged(): Promise<void> {
    if (this.client === undefined) {
      if (this.cancelDiscovery && !this.disposed) await this.restart();
      return;
    }
    const epoch = this.epoch;
    const folder = await resolveWorkspaceRoot({ prompt: false, fallbackToFirst: true });
    if (epoch !== this.epoch || this.disposed) return;
    const nextWorkspaceFolderKey = folder?.uri.toString();
    if (nextWorkspaceFolderKey === this.workspaceFolderKey) {
      return;
    }
    this.channels.output.info("Restarting xlflow language server for selected workspace change.");
    await this.restart();
  }

  public notifyActiveDocument(document: vscode.TextDocument | undefined): void {
    if (this.client === undefined) {
      return;
    }
    void this.client
      .sendNotification("xlflow/didChangeActiveDocument", {
        uri: document?.languageId === "vba" ? document.uri.toString() : null,
      })
      .catch(() => undefined);
  }

  public scheduleSuggest(document: vscode.TextDocument): void {
    const config = readConfig();
    if (!config.completionTriggerSuggestInStatements && !config.completionProgIdsInStrings) {
      return;
    }

    const editor = vscode.window.activeTextEditor;
    if (editor === undefined || editor.document !== document || document.languageId !== "vba") {
      return;
    }

    const position = editor.selection.active;
    const linePrefix = document.lineAt(position.line).text.slice(0, position.character);
    if (config.completionTriggerSuggestInStatements && isDocCommentSnippetPrefix(linePrefix)) {
      this.clearPendingSuggest();
      this.suggestTimer = setTimeout(() => {
        this.suggestTimer = undefined;
        void vscode.commands.executeCommand("editor.action.quickFix");
      }, 75);
      return;
    }

    if (
      (config.completionTriggerSuggestInStatements && isAnnotationCommentPrefix(linePrefix)) ||
      (config.completionTriggerSuggestInStatements && isStatementPrefix(linePrefix)) ||
      (config.completionProgIdsInStrings && isProgIdStringPrefix(linePrefix))
    ) {
      this.clearPendingSuggest();
      this.suggestTimer = setTimeout(() => {
        this.suggestTimer = undefined;
        void vscode.commands.executeCommand("editor.action.triggerSuggest");
      }, 75);
    }
  }

  public dispose(): void {
    this.clearPendingSuggest();
    if (this.disposed) return;
    this.disposed = true;
    void this.stop()
      .catch((error) => this.channels.output.error("Failed to stop xlflow lsp: " + String(error)))
      .finally(() => this.previewState.dispose());
  }

  private clearPendingSuggest(): void {
    if (this.suggestTimer !== undefined) {
      clearTimeout(this.suggestTimer);
      this.suggestTimer = undefined;
    }
  }
}

export function declarationPriorityInitializationOptions(): {
  activeDocumentUri: string | null;
  openDocumentUris: string[];
} {
  const active = vscode.window.activeTextEditor?.document;
  const openDocumentUris = vscode.workspace.textDocuments
    .filter((document) => document.languageId === "vba")
    .map((document) => document.uri.toString());
  return {
    activeDocumentUri: active?.languageId === "vba" ? active.uri.toString() : null,
    openDocumentUris: [...new Set(openDocumentUris)],
  };
}

export async function lspServerArgs(
  config: Pick<
    XlflowConfig,
    "lspLogFile" | "lspLogFileConfigured" | "lspPerformanceLogging" | "lspPortableOnly"
  >,
  folder: vscode.WorkspaceFolder | undefined,
): Promise<string[]> {
  return lspServerArgsForProject(config, await hasXlflowConfig(folder));
}

export function lspServerArgsForProject(
  config: Pick<
    XlflowConfig,
    "lspLogFile" | "lspLogFileConfigured" | "lspPerformanceLogging" | "lspPortableOnly"
  >,
  xlflowProject: boolean,
): string[] {
  const args = ["lsp", "--stdio", ...lspPolicyArgs(config)];
  if (config.lspLogFileConfigured || xlflowProject) {
    args.push("--log-file", config.lspLogFile);
  }
  if (config.lspPerformanceLogging) {
    args.push("--performance-log");
  }
  return args;
}

export interface LSPCodeLensOptions {
  enabled: boolean;
  runProcedure: boolean;
  runTests: boolean;
  userFormEvents: boolean;
}

export function lspCodeLensOptions(
  config: Pick<
    XlflowConfig,
    "codeLensEnabled" | "codeLensRunProcedure" | "codeLensRunTests" | "codeLensUserFormEvents"
  >,
  xlflowProject: boolean,
): LSPCodeLensOptions {
  return {
    enabled: xlflowProject && config.codeLensEnabled,
    runProcedure: config.codeLensRunProcedure,
    runTests: config.codeLensRunTests,
    userFormEvents: config.codeLensUserFormEvents,
  };
}

async function hasXlflowConfig(folder: vscode.WorkspaceFolder | undefined): Promise<boolean> {
  if (folder === undefined) {
    return false;
  }
  try {
    const stat = await vscode.workspace.fs.stat(vscode.Uri.joinPath(folder.uri, "xlflow.toml"));
    return (stat.type & vscode.FileType.File) !== 0;
  } catch {
    return false;
  }
}

async function userFormSpecGlobForWorkspace(
  folder: vscode.WorkspaceFolder | undefined,
): Promise<string> {
  if (folder === undefined) {
    return userFormSpecLSPGlob();
  }
  try {
    const configUri = vscode.Uri.joinPath(folder.uri, "xlflow.toml");
    const bytes = await vscode.workspace.fs.readFile(configUri);
    return userFormSpecLSPGlob(readFormsRootFromToml(Buffer.from(bytes).toString("utf8")));
  } catch {
    return userFormSpecLSPGlob();
  }
}

function toProtocolTrace(trace: TraceServer): Trace {
  switch (trace) {
    case "off":
      return Trace.Off;
    case "verbose":
      return Trace.Verbose;
    case "messages":
      return Trace.Messages;
  }
}

export function isStatementPrefix(linePrefix: string): boolean {
  const typed = linePrefix.trimStart();
  if (typed.length === 0 || /[."'():=]/.test(typed)) {
    return false;
  }
  return /^(o|op|opt|opti|optio|option|option\s+\w*|p|pu|pub|publ|publi|public|public\s+\w*|pr|pri|priv|priva|privat|private|private\s+\w*|f|fr|fri|frie|frien|friend|friend\s+\w*|s|su|sub|fu|fun|func|funct|functi|functio|function|d|di|dim|dim\s+\w*|c|co|con|cons|const|t|ty|typ|type|e|en|enu|enum|declare|declare\s+\w*)$/i.test(
    typed,
  );
}

export function isDocCommentSnippetPrefix(linePrefix: string): boolean {
  return /^\s*'''$/.test(linePrefix);
}

export function isAnnotationCommentPrefix(linePrefix: string): boolean {
  return /^\s*'\s*@\w*$/.test(linePrefix);
}

export function isProgIdStringPrefix(linePrefix: string): boolean {
  return /\b(CreateObject|GetObject)\s*\(\s*"[^"]*$/i.test(linePrefix);
}
