// Production modules with fake VS Code, LanguageClient and update process boundaries.
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const { EventEmitter } = require("node:events");
const esbuild = require("esbuild");

async function main() {
  let cli = "xlflow";
  let enabled = true;
  let workspaceURI = "file:///fake";
  const hooks = {};
  const active = new Set();
  const history = [];
  function deferred() {
    const result = {};
    result.promise = new Promise((resolve, reject) => {
      result.resolve = resolve;
      result.reject = reject;
    });
    return result;
  }
  function gate(key) {
    const entered = deferred();
    const wait = deferred();
    hooks[key] = () => {
      delete hooks[key];
      entered.resolve();
      return wait.promise;
    };
    return { entered: entered.promise, release: wait.resolve, reject: wait.reject };
  }
  let portable = false,
    oldCLI = false,
    holdUpdate = false;
  const registrations = new Map();
  const launches = [],
    checks = [],
    updates = [],
    warnings = [],
    notices = [],
    pending = [];
  const checkPaths = [];
  const listeners = new Set();
  function signalChange() {
    for (const callback of listeners) callback({ affectsConfiguration: () => true });
  }
  const vscode = {
    ProgressLocation: { Notification: 1 },
    EventEmitter: class {
      event() {
        return { dispose() {} };
      }
      fire() {}
      dispose() {}
    },
    Uri: { parse: (value) => value, joinPath: () => "config" },
    FileType: { File: 1 },
    l10n: { t: (text) => text },
    workspace: {
      textDocuments: [],
      onDidChangeConfiguration: (callback) => {
        listeners.add(callback);
        return { dispose: () => listeners.delete(callback) };
      },
      fs: {
        stat: async () => {
          await hooks.project?.();
          return { type: 1 };
        },
        readFile: async () => {
          await hooks.read?.();
          return Buffer.alloc(0);
        },
      },
      getConfiguration: () => ({
        get: (key, fallback) => {
          if (key === "path") return cli;
          if (key === "lsp.enabled") return enabled;
          return key === "lsp.portableOnly" ? portable : fallback;
        },
        inspect: () => undefined,
      }),
      createFileSystemWatcher: () => ({ dispose() {} }),
    },
    commands: {
      registerCommand: (name, handler) => {
        registrations.set(name, handler);
        return { dispose() {} };
      },
    },
    window: {
      withProgress: (_options, run) => run(),
      showErrorMessage: async () => hooks.errorAction?.(),
      showWarningMessage: async (message) => warnings.push(message),
      showInformationMessage: async (message) => {
        notices.push(message);
      },
    },
  };
  const childProcess = {
    spawn(command, args) {
      if (args.includes("--check")) {
        checks.push(args);
        checkPaths.push(command);
        const child = new EventEmitter();
        child.stdout = new EventEmitter();
        child.stderr = new EventEmitter();
        queueMicrotask(async () => {
          if (hooks.checkSpawnError) {
            delete hooks.checkSpawnError;
            child.emit("error", new Error("fake check spawn failure"));
            child.emit("close", -1);
            return;
          }
          child.emit("spawn");
          await hooks.check?.();
          if (hooks.busyCheck) {
            delete hooks.busyCheck;
            child.stdout.emit(
              "data",
              Buffer.from(
                JSON.stringify({
                  error: { code: "workbook_busy", details: { retryable: true } },
                }),
              ),
            );
            child.emit("close", 1);
          } else child.emit("close", oldCLI ? 2 : 0);
        });
        return child;
      }
      if (args[0] === "lsp") {
        if (command === "invalid-spawn") throw new Error("invalid spawn");
        const child = new EventEmitter();
        child.command = command;
        child.args = args;
        child.once("exit", () => active.delete(child));
        child.once("close", () => active.delete(child));
        if (command === "missing-A") {
          queueMicrotask(() => child.emit("error", new Error("ENOENT")));
        } else {
          child.pid = 123;
          active.add(child);
          queueMicrotask(() => child.emit("spawn"));
        }
        return child;
      }
      updates.push({ command, args });
      const child = new EventEmitter();
      child.stdout = new EventEmitter();
      child.stderr = new EventEmitter();
      child.kill = () => {};
      const finish = () => {
        child.stdout.emit(
          "data",
          Buffer.from(
            JSON.stringify({
              status: "ok",
              update: { current_version: "1.0.0", latest_version: "1.0.1", update_available: true },
            }),
          ),
        );
        child.emit("close", 0);
      };
      if (holdUpdate) pending.push(finish);
      else queueMicrotask(finish);
      return child;
    },
  };
  class LanguageClient {
    constructor(_id, _name, options) {
      this.options = options;
    }
    onDidChangeState() {
      return { dispose() {} };
    }
    async createMessageTransports() {
      if (this.options.command === "wrong-command-failure")
        throw "Launching server using command another-cli failed.";
      if (this.options.command === "error-object-failure")
        throw new Error("Launching server using command error-object-failure failed.");
      this.childFake = childProcess.spawn(this.options.command, this.options.args);
      const child = this.childFake;
      await new Promise((resolve, reject) => {
        child.once("spawn", resolve);
        child.once("error", (error) =>
          reject(
            "Launching server using command " + this.options.command + " failed. " + String(error),
          ),
        );
      });
      this.serverProcess = child;
      if (this.options.command === "live-transport-failure") {
        child.postSpawnFailure = true;
        throw "Launching server using command live-transport-failure failed.";
      }
      if (this.options.command === "already-exited") {
        child.exitCode = 0;
        child.emit("exit", 0, null);
      }
    }
    async start() {
      try {
        await this.createMessageTransports("utf8");
      } catch (error) {
        this.failedSpawn = true;
        throw error;
      }
      launches.push(this.childFake.args);
      history.push([this.childFake.command, this.childFake.args.includes("--portable-only")]);
      await hooks.start?.();
      if (oldCLI) throw new Error("unknown flag: --portable-only");
    }
    async stop() {
      this.serverProcess = undefined;
      if (this.failedSpawn || this.childFake?.postSpawnFailure) throw new Error("StartFailed");
      if (this.logicalStopped) return;
      await hooks.stop?.();
      if (this.childFake.simulateTimeout) {
        this.logicalStopped = true;
        throw new Error("stop timeout");
      }
      if (this.childFake.delayExit) {
        this.childFake.delayExit();
        return;
      }
      this.childFake.emit("exit", 0, null);
    }
    async setTrace() {
      await hooks.trace?.();
    }
    async sendNotification() {}
  }
  const cache = {};
  const xlflow = {
    resolveWorkspaceRoot: async () => {
      await hooks.root?.();
      return { uri: { fsPath: "/fake", toString: () => workspaceURI } };
    },
    runXlflowCommand: (...args) => load("xlflow").runXlflowCommand(...args),
  };
  function load(name) {
    if (cache[name]) return cache[name];
    const clientRefIndex = process.argv.indexOf("--client-source-ref");
    const updateRefIndex = process.argv.indexOf("--update-source-ref");
    const prelaunchRefIndex = process.argv.indexOf("--prelaunch-source-ref");
    const source =
      prelaunchRefIndex !== -1 && ["client", "commands", "xlflow"].includes(name)
        ? require("node:child_process").execFileSync(
            "rtk",
            [
              "proxy",
              "git",
              "show",
              `${process.argv[prelaunchRefIndex + 1]}:editors/vscode/src/${name}.ts`,
            ],
            { encoding: "utf8" },
          )
        : name === "client" && clientRefIndex !== -1
          ? require("node:child_process").execFileSync(
              "rtk",
              [
                "proxy",
                "git",
                "show",
                `${process.argv[clientRefIndex + 1]}:editors/vscode/src/client.ts`,
              ],
              { encoding: "utf8" },
            )
          : name === "updateCheck" && updateRefIndex !== -1
            ? require("node:child_process").execFileSync(
                "rtk",
                [
                  "proxy",
                  "git",
                  "show",
                  `${process.argv[updateRefIndex + 1]}:editors/vscode/src/updateCheck.ts`,
                ],
                { encoding: "utf8" },
              )
            : fs.readFileSync(path.join(__dirname, "../src", `${name}.ts`), "utf8");
    const code = esbuild.transformSync(source, {
      loader: "ts",
      format: "cjs",
      target: "node20",
    }).code;
    const module = { exports: {} };
    const requireFake = (id) => {
      if (id === "vscode") return vscode;
      if (id === "child_process") return childProcess;
      if (id === "vscode-languageclient/node")
        return {
          LanguageClient,
          TransportKind: { stdio: 0 },
          Trace: { Off: 0, Messages: 1, Verbose: 2 },
        };
      if (id === "./xlflow") return xlflow;
      if (id === "./startupTelemetry") return { StartupTelemetry: class {} };
      if (id === "./logging") return { appendProcessOutput() {} };
      if (id === "./userFormBuild") return { UserFormBuildController: class {} };
      if (
        [
          "./sidebar",
          "./languageAssociation",
          "./userFormEditor/protocol",
          "./session",
          "./projectState",
          "./logging",
          "./cliAvailability",
        ].includes(id)
      )
        return {};
      return id.startsWith("./") ? load(id.slice(2)) : require(id);
    };
    new Function("require", "module", "exports", code)(requireFake, module, module.exports);
    return (cache[name] = module.exports);
  }
  const { readConfig } = load("config");
  const { XlflowLanguageClientManager, lspServerArgsForProject } = load("client");
  const { lspCheckArgs } = load("lspPolicy");
  const { XlflowUpdateService } = load("updateCheck");
  const errors = [];
  const channels = {
    output: {
      info() {},
      error(message) {
        errors.push(message);
      },
      appendLine() {},
      show() {},
    },
    trace: {},
  };
  const context = {
    subscriptions: [],
    globalState: { get: () => undefined, update: async () => {} },
  };
  const manager = new XlflowLanguageClientManager(channels);
  portable = true;
  let confirmed = 0;
  for (const bad of ["missing-A"]) {
    const owner = new XlflowLanguageClientManager(channels);
    cli = bad;
    await assert.rejects(owner.start(), /will not retry/);
    assert.equal(active.size, 0);
    cli = "fixed-B";
    const recovered = await owner.restart().then(
      () => true,
      () => false,
    );
    console.log("failedSpawn", bad, { recovered, live: active.size, retained: !!owner.retiring });
    if (recovered && active.size === 1 && !owner.retiring) confirmed++;
    if (recovered) await owner.stop();
  }
  for (const event of ["exit", "close"]) {
    const owner = new XlflowLanguageClientManager(channels);
    cli = "old";
    portable = false;
    await owner.start();
    const child = [...active][0];
    child.simulateTimeout = true;
    cli = "selected-B";
    portable = true;
    await assert.rejects(owner.restart(), /stop timeout/);
    const blocked = await owner.restart().then(
      () => false,
      () => true,
    );
    console.log("stopRetry", event, { blocked, live: active.size, retained: !!owner.retiring });
    if (blocked && active.size === 1 && owner.retiring) confirmed++;
    child.emit(event, 0, null);
    await owner.restart();
    assert.deepEqual(history.at(-1), ["selected-B", true]);
    assert.equal(active.size, 1);
    await owner.stop();
  }
  assert.equal(confirmed, 3);
  const ambiguous = new XlflowLanguageClientManager(channels);
  cli = "invalid-spawn";
  await assert.rejects(ambiguous.start(), /will not retry/);
  cli = "corrected";
  await assert.rejects(ambiguous.restart(), /StartFailed/);
  assert.ok(ambiguous.retiring);
  console.log("unknown transport exception remains blocked");

  for (const command of ["wrong-command-failure", "error-object-failure"]) {
    const owner = new XlflowLanguageClientManager(channels);
    cli = command;
    await assert.rejects(owner.start(), /will not retry/);
    cli = "corrected";
    await assert.rejects(owner.restart(), /StartFailed/);
    assert.ok(owner.retiring, "wrong command or Error object is not confirmed no-PID failure");
    assert.equal(active.size, 0);
  }
  const transportFailure = new XlflowLanguageClientManager(channels);
  cli = "live-transport-failure";
  await assert.rejects(transportFailure.start(), /will not retry/);
  assert.equal(active.size, 1);
  const capturedChild = [...active][0];
  cli = "corrected";
  await assert.rejects(transportFailure.restart(), /StartFailed/);
  assert.equal(active.size, 1, "actual child outranks a primitive-looking failure");
  capturedChild.emit("close", 1, null);
  await transportFailure.restart();
  await transportFailure.stop();
  const alreadyExited = new XlflowLanguageClientManager(channels);
  cli = "already-exited";
  await alreadyExited.start();
  assert.equal(
    alreadyExited.client.ownsChild,
    false,
    "exitCode handles a notification before capture",
  );
  await alreadyExited.stop();
  cli = "corrected";
  console.log(
    "primitive exact-command/type guards, live-child precedence and already-exited capture passed",
  );

  const postSpawn = new XlflowLanguageClientManager(channels);
  const initializing = gate("start");
  const launch = postSpawn.start();
  await initializing.entered;
  const live = [...active][0];
  live.postSpawnFailure = true;
  initializing.reject(new Error("initialization failed after spawn"));
  await assert.rejects(launch, /will not retry/);
  await assert.rejects(postSpawn.restart(), /StartFailed/);
  assert.equal(active.size, 1);
  assert.ok(postSpawn.retiring);
  live.emit("exit", 1, null);
  await postSpawn.restart();
  assert.equal(active.size, 1);
  await postSpawn.stop();
  console.log("post-spawn StartFailed held until exit");
  const disposing = new XlflowLanguageClientManager(channels);
  await disposing.start();
  const survivor = [...active][0];
  survivor.simulateTimeout = true;
  disposing.dispose();
  await disposing.lifecycle;
  assert.ok(disposing.retiring);
  await disposing.start();
  assert.equal(active.size, 1);
  survivor.emit("close", 0, null);
  await disposing.stop();
  assert.equal(active.size, 0);
  console.log("dispose retains rejected child until close, no relaunch");
  const delayed = new XlflowLanguageClientManager(channels);
  await delayed.start();
  const oldChild = [...active][0];
  const logical = deferred();
  oldChild.delayExit = logical.resolve;
  const replacementAfterExit = delayed.restart();
  await logical.promise;
  assert.equal(active.size, 1);
  assert.equal(delayed.retiring.ownsChild, true);
  oldChild.emit("exit", 0, null);
  await replacementAfterExit;
  oldChild.emit("close", 0, null);
  assert.equal(active.size, 1);
  await delayed.stop();
  history.length = 0;
  cli = "xlflow";

  portable = false;
  const first = gate("root");
  const oldStart = manager.start();
  await first.entered;
  portable = true;
  const nextStart = manager.restart();
  first.release();
  await Promise.all([oldStart, nextStart]);
  console.log("discovery overlap", history, active.size);
  assert.deepEqual(history, [["xlflow", true]]);
  await manager.stop();
  assert.equal(active.size, 0);
  for (const phase of ["root", "project", "start", "trace"]) {
    for (const action of ["stop", "dispose", "burst", "disable"]) {
      const owner = new XlflowLanguageClientManager(channels);
      portable = false;
      enabled = true;
      cli = "old";
      history.length = 0;
      const wait = gate(phase);
      const starting = owner.start();
      await wait.entered;
      portable = true;
      cli = "new";
      const requests = [starting];
      if (action === "stop") requests.push(owner.stop());
      if (action === "dispose") owner.dispose();
      if (action === "disable") {
        enabled = false;
        requests.push(owner.restart());
      }
      if (action === "burst") {
        requests.push(owner.restart());
        portable = false;
        requests.push(owner.restart());
        portable = true;
        requests.push(owner.restart(), owner.start());
      }
      wait.release();
      await Promise.all(requests);
      if (action === "dispose") await owner.start();
      const expected = phase === "start" || phase === "trace" ? [["old", false]] : [];
      if (action === "burst") expected.push(["new", true]);
      assert.deepEqual(history, expected, phase + "/" + action);
      assert.equal(active.size, action === "burst" ? 1 : 0);
      await owner.stop();
      assert.equal(active.size, 0);
    }
  }
  enabled = true;
  portable = false;
  cli = "xlflow";
  history.length = 0;
  await Promise.all([manager.start(), manager.start()]);
  assert.equal(active.size, 1);
  const heldStop = gate("stop");
  portable = true;
  const r = manager.restart();
  await heldStop.entered;
  assert.equal(history.length, 1);
  const refused = new Error("stop refused");
  heldStop.reject(refused);
  await assert.rejects(r, (error) => error === refused);
  assert.equal(active.size, 1);
  const refusedAgain = gate("stop");
  const again = manager.restart();
  await refusedAgain.entered;
  refusedAgain.reject(new Error("stop refused again"));
  await assert.rejects(again, /stop refused again/);
  assert.equal(active.size, 1);
  assert.equal(history.length, 1, "repeated unconfirmed stop blocks every replacement");
  assert.ok(errors.some((message) => message.includes("reload the VS Code window")));
  await manager.restart();
  assert.deepEqual(history, [
    ["xlflow", false],
    ["xlflow", true],
  ]);
  assert.equal(active.size, 1);
  await manager.stop();
  const failed = gate("start");
  const rejected = manager.start();
  await failed.entered;
  const replacement = manager.restart();
  failed.reject(new Error("unsupported"));
  await assert.rejects(rejected, /will not retry/);
  await replacement;
  assert.equal(active.size, 1);
  await manager.stop();
  assert.equal(active.size, 0);
  const stale = gate("root");
  const pendingStart = manager.start();
  await stale.entered;
  cli = "changed-before-event";
  const count = history.length;
  stale.release();
  await pendingStart;
  assert.equal(history.length, count);
  await manager.restart();
  assert.deepEqual(history.at(-1), ["changed-before-event", true]);
  const beforeWorkspaceRestart = history.length;
  workspaceURI = "file:///changed-workspace";
  await manager.restartIfWorkspaceChanged();
  assert.equal(
    history.length,
    beforeWorkspaceRestart + 1,
    "workspace restart must use the same queue without nesting it",
  );
  assert.equal(active.size, 1);
  const prior = manager.client;
  const workspace = gate("root");
  const selected = manager.restartIfWorkspaceChanged();
  await workspace.entered;
  await manager.stop();
  workspace.release();
  await selected;
  await prior.start();
  assert.equal(active.size, 0, "no stale workspace or library restart");
  cli = "xlflow";
  const stalled = gate("start");
  const interrupted = manager.start();
  await stalled.entered;
  const stopped = gate("stop");
  stalled.reject(new Error("start failed"));
  await stopped.entered;
  stopped.reject(new Error("cleanup failed"));
  await assert.rejects(interrupted, /will not retry/);
  assert.equal(active.size, 1, "failed cleanup remains owned");
  const held = gate("stop");
  const retry = manager.restart();
  await held.entered;
  assert.equal(active.size, 1);
  const priorCount = history.length;
  held.release();
  await retry;
  assert.equal(history.length, priorCount + 1);
  assert.equal(active.size, 1);
  await manager.stop();
  console.log("path drift, stale workspace and library restart, failed cleanup retry passed");
  console.log("16 deferred cases, duplicate start, stop retry and startup rejection passed");

  // Exercise the actual configuration event callback, not a copy of its order.
  const extensionSource = fs.readFileSync(path.join(__dirname, "../src/extension.ts"), "utf8");
  const callbackStart = extensionSource.indexOf(
    "async (event) => {",
    extensionSource.indexOf("vscode.workspace.onDidChangeConfiguration("),
  );
  const callbackEnd = extensionSource.indexOf("\n    }),", callbackStart);
  assert.ok(callbackStart !== -1 && callbackEnd !== -1);
  const callbackCode = esbuild.transformSync(
    "module.exports = " + extensionSource.slice(callbackStart, callbackEnd + 6),
    { loader: "ts", format: "cjs", target: "node20" },
  ).code;
  function configurationHandler(owner) {
    const module = { exports: {} };
    new Function(
      "module",
      "clientManager",
      "channels",
      "capabilitiesService",
      "rulesRegistry",
      "cliAvailability",
      "updateService",
      "refreshSelectedProject",
      "testController",
      callbackCode,
    )(
      module,
      owner,
      channels,
      { invalidate() {}, load() {} },
      { invalidate() {}, load: async () => {} },
      {
        invalidateSelection() {},
        refresh: async () => {
          await hooks.refresh?.();
        },
        current() {},
      },
      { invalidateSelection() {}, checkAutomatic: async () => {} },
      async () => {},
      { refreshAuto: async () => {} },
    );
    return module.exports;
  }
  const event = { affectsConfiguration: (key) => key === "xlflow.path" || key === "xlflow.lsp" };
  const eventOwner = new XlflowLanguageClientManager(channels);
  portable = false;
  cli = "before-event";
  history.length = 0;
  const discovery = gate("root");
  const availability = gate("refresh");
  const eventStart = eventOwner.start();
  await discovery.entered;
  portable = true;
  cli = "selected-B";
  const changed = configurationHandler(eventOwner)(event);
  await availability.entered;
  discovery.release();
  await eventStart;
  assert.ok(history.every(([command, protectedMode]) => command === "selected-B" && protectedMode));
  availability.release();
  await changed;
  assert.deepEqual(history, [["selected-B", true]]);
  await eventOwner.stop();
  assert.equal(active.size, 0);

  portable = false;
  cli = "already-running";
  history.length = 0;
  await eventOwner.start();
  const blockedStop = gate("stop");
  const blockedAvailability = gate("refresh");
  portable = true;
  cli = "selected-C";
  const rejectedChange = configurationHandler(eventOwner)(event);
  await Promise.all([blockedStop.entered, blockedAvailability.entered]);
  blockedStop.reject(new Error("event stop refused"));
  await new Promise((resolve) => setImmediate(resolve));
  assert.ok(
    errors.some((message) => message.includes("event stop refused")),
    "restart rejection is handled before availability resolves",
  );
  assert.equal(history.length, 1);
  assert.equal(active.size, 1);
  blockedAvailability.release();
  await rejectedChange;
  await eventOwner.stop();
  assert.equal(active.size, 0);
  console.log(
    "repeated stop rejection, workspace internal restart and real config-event availability/rejection ordering passed",
  );
  cli = "xlflow";
  portable = false;

  const service = new XlflowUpdateService(context);
  load("commands").registerCommands(context, manager, {}, service, channels, {}, {}, {});
  const runner = load("xlflow");
  let begun = 0;
  let finished = 0;
  runner.setXlflowCliAvailabilityService({
    ensureAvailable: async () => {
      return (await hooks.availability?.()) !== false;
    },
  });
  runner.setXlflowCapabilitiesService({
    beforeManagedCommand: async () => {
      if ((await hooks.preflight?.()) === "blocked") return "blocked";
      begun++;
      return { id: begun };
    },
    afterManagedCommand: async () => {
      finished++;
    },
    capabilityForArgs: async () => ({ retryable_when_busy: true }),
  });
  const check = registrations.get("xlflow.checkEnvironment");
  const warningCaseIndex = process.argv.indexOf("--check-warning-case");
  const warningModes =
    warningCaseIndex !== -1
      ? [process.argv[warningCaseIndex + 1]]
      : [
          "unavailable",
          "blocked",
          "availability-policy",
          "path",
          "policy",
          "aba",
          "silent-path",
          "spawn-error",
          "busy-unavailable",
          "busy-blocked",
          "executed",
        ];
  for (const mode of warningModes) {
    cli = "warning-A";
    portable = true;
    oldCLI = true;
    const before = warnings.length;
    const beforeChecks = checks.length;
    let wait;
    if (mode === "unavailable") {
      hooks.availability = async () => {
        warnings.push("existing CLI unavailable");
        return false;
      };
    } else if (mode.startsWith("busy-")) {
      hooks.busyCheck = true;
      hooks.errorAction = () => {
        if (mode === "busy-unavailable") hooks.availability = async () => false;
        else hooks.preflight = async () => "blocked";
        return "Retry";
      };
    } else if (mode === "blocked") hooks.preflight = async () => "blocked";
    else if (mode === "spawn-error") hooks.checkSpawnError = true;
    else if (mode !== "executed")
      wait = gate(mode === "availability-policy" ? "availability" : "check");
    const request = check();
    if (wait) {
      await wait.entered;
      if (mode === "path" || mode === "silent-path" || mode === "aba") cli = "warning-B";
      else portable = false;
      if (mode !== "silent-path") signalChange();
      if (mode === "aba") {
        cli = "warning-A";
        signalChange();
      }
      wait.release(mode === "availability-policy" ? false : undefined);
    }
    await request;
    const expected = mode === "unavailable" || mode === "executed" ? 1 : 0;
    assert.equal(warnings.length - before, expected, `portable warning publication ${mode}`);
    if (mode === "unavailable") assert.equal(warnings.at(-1), "existing CLI unavailable");
    if (["unavailable", "blocked", "availability-policy"].includes(mode)) {
      assert.equal(checks.length, beforeChecks, "preflight refusal never executes the check");
    }
    console.log("check warning control passed", mode);
    for (const key of [
      "availability",
      "preflight",
      "check",
      "checkSpawnError",
      "busyCheck",
      "errorAction",
    ])
      delete hooks[key];
  }
  if (warningCaseIndex !== -1) return;
  oldCLI = false;
  let staleChecks = 0;
  for (const phase of ["availability", "preflight"]) {
    for (const change of ["policy", "path", "both", "aba", "silent"]) {
      cli = "cli-a";
      portable = false;
      const wait = gate(phase);
      const count = checks.length;
      const request = check();
      await wait.entered;
      if (change !== "path") portable = true;
      if (change !== "policy") cli = "cli-b";
      if (change !== "silent") signalChange();
      if (change === "aba") {
        cli = "cli-a";
        portable = false;
        signalChange();
      }
      wait.release();
      await request;
      console.log(
        "check",
        phase,
        change,
        checks.length === count ? "cancelled" : [checkPaths.at(-1), checks.at(-1)],
      );
      if (checks.length !== count) staleChecks++;
    }
  }
  assert.equal(begun, finished);
  console.log("stale checks launched", staleChecks, "out of 10");
  cli = "cli-b";
  portable = true;
  signalChange();
  await check();
  assert.equal(checkPaths.at(-1), "cli-b");
  assert.deepEqual(checks.at(-1), ["--json", "lsp", "--check", "--portable-only"]);
  let blocked = 0;
  for (const phase of ["root", "project", "read"]) {
    for (const action of ["restart", "stop", "disable", "dispose", "workspace"]) {
      const owner = new XlflowLanguageClientManager(channels);
      enabled = true;
      workspaceURI = "file:///old";
      cli = "old";
      portable = false;
      const count = history.length;
      const prior = gate(phase);
      const obsolete = owner.start();
      await prior.entered;
      cli = "healthy";
      portable = true;
      workspaceURI = "file:///healthy";
      let next;
      if (action === "stop") next = owner.stop();
      else if (action === "dispose") {
        owner.dispose();
        next = owner.lifecycle;
      } else if (action === "workspace") next = owner.restartIfWorkspaceChanged();
      else {
        enabled = action !== "disable";
        next = owner.restart();
      }
      let completed = false;
      const pair = Promise.all([obsolete, next]).then(() => {
        completed = true;
      });
      await new Promise((resolve) => setImmediate(resolve));
      if (!completed) {
        blocked++;
        continue;
      }
      await pair;
      const starts = action === "restart" || action === "workspace";
      assert.deepEqual(history.slice(count), starts ? [["healthy", true]] : []);
      if (action === "restart") prior.reject(new Error("late lookup failed"));
      if (action === "workspace") prior.release();
      await new Promise((resolve) => setImmediate(resolve));
      assert.deepEqual(history.slice(count), starts ? [["healthy", true]] : []);
      await owner.stop();
      assert.equal(active.size, 0);
    }
  }
  console.log("blocked without completing stale discovery", blocked, "out of 15");
  assert.deepEqual({ stale: staleChecks, blocked }, { stale: 0, blocked: 0 });
  // An already-started busy check is not cancelled; its later retry must still
  // use the original launch guard after the prompt's asynchronous boundary.
  const checksBeforeBusy = checks.length;
  const busyPrompt = gate("errorAction");
  hooks.busyCheck = true;
  const busy = check();
  await busyPrompt.entered;
  portable = false;
  signalChange();
  busyPrompt.release("Retry");
  await busy;
  assert.equal(checks.length, checksBeforeBusy + 1, "stale busy retry never spawns");
  assert.equal(begun, finished, "abandoned check/retry releases every managed operation");
  console.log("busy retry retains original launch guard and balanced managed cleanup");
  enabled = true;
  workspaceURI = "file:///fake";
  portable = false;

  const available = { ok: true, executable: "fake-xlflow", version: "1.0.0" };
  cli = available.executable;
  for (const enabled of [false, true]) {
    portable = enabled;
    const config = readConfig();
    assert.equal(config.lspPortableOnly, enabled);
    assert.deepEqual(lspCheckArgs(config), [
      "lsp",
      "--check",
      ...(enabled ? ["--portable-only"] : []),
    ]);
    for (const project of [false, true]) {
      const args = lspServerArgsForProject(config, project);
      assert.equal(args.includes("--portable-only"), enabled);
      assert.equal(args.includes("--log-file"), project);
    }
    await manager.restart();
    await registrations.get("xlflow.checkEnvironment")();
    assert.equal(launches.at(-1).includes("--portable-only"), enabled);
    assert.equal(checks.at(-1).includes("--portable-only"), enabled);
    await manager.stop();
  }
  oldCLI = true;
  const previousLaunches = launches.length,
    previousChecks = checks.length;
  await assert.rejects(manager.start(), /Update xlflow.*will not retry/);
  await registrations.get("xlflow.checkEnvironment")();
  assert.equal(launches.length, previousLaunches + 1);
  assert.equal(checks.length, previousChecks + 1);
  assert.ok(warnings.at(-1).includes("will not retry"));
  assert.ok(launches.at(-1).includes("--portable-only"));
  assert.ok(checks.at(-1).includes("--portable-only"));
  await service.checkAutomatic(available);
  assert.equal(updates.length, 0);
  await service.checkManual(available);
  assert.equal(updates.length, 1, "manual update remains available");
  portable = false;
  await service.checkAutomatic(available);
  assert.equal(updates.length, 2, "default automatic update remains available");
  portable = true;
  const otherCLI = { ok: true, executable: "cli-b", version: "2.0.0" };
  cli = otherCLI.executable;
  await service.checkAutomatic(otherCLI);
  assert.equal(
    service.current().kind,
    "unknown",
    "portable CLI path change clears the previous CLI result",
  );
  assert.equal(updates.length, 2, "identity invalidation never starts automatic network");
  await service.checkManual(otherCLI);
  assert.equal(updates.at(-1).command, "cli-b", "manual check uses the selected executable");
  assert.equal(service.current().kind, "available", "manual check can populate the new selection");
  await service.checkAutomatic({ ...otherCLI, version: "3.0.0" });
  assert.equal(
    service.current().kind,
    "unknown",
    "same executable version change clears the old result",
  );
  cli = "missing-cli";
  await service.checkAutomatic({
    ok: false,
    executable: "missing-cli",
    reason: "notFound",
    message: "missing",
  });
  assert.equal(service.current().kind, "unknown");
  assert.equal(
    new XlflowUpdateService(context).current().kind,
    "unknown",
    "reload begins without a stale result",
  );
  holdUpdate = true;
  portable = false;
  cli = available.executable;
  const beforeInFlight = updates.length;
  const inFlight = service.checkAutomatic(available);
  assert.equal(updates.length, beforeInFlight + 1);
  portable = true;
  cli = otherCLI.executable;
  const previousNotices = notices.length;
  await service.checkAutomatic(otherCLI);
  assert.equal(updates.length, beforeInFlight + 1, "opt-in admits no new automatic update");
  pending.shift()();
  await inFlight;
  assert.equal(
    service.current().kind,
    "unknown",
    "late previous-CLI response cannot repopulate status",
  );
  assert.equal(notices.length, previousNotices, "in-flight result does not prompt after opt-in");

  portable = false;
  cli = available.executable;
  const oldPending = service.checkAutomatic(available);
  portable = true;
  cli = otherCLI.executable;
  await service.checkAutomatic(otherCLI);
  const newPending = service.checkManual(otherCLI);
  const requestsWithBothPending = updates.length;
  assert.equal(pending.length, 2, "manual new-CLI request must not borrow the old request");
  pending.shift()();
  await oldPending;
  const sameSelection = service.checkManual(otherCLI);
  assert.equal(
    updates.length,
    requestsWithBothPending,
    "old completion must not clear the new pending request",
  );
  pending.shift()();
  await Promise.all([newPending, sameSelection]);
  assert.equal(service.current().kind, "available");
  assert.equal(active.size, 0, "no fake client remains live");
  assert.equal(pending.length, 0, "every fake update request settled");
  assert.deepEqual(Object.keys(hooks), [], "every deferred lifecycle gate was consumed");
  console.log(
    "portable LSP config/check/launch, old CLI fail-closed, automatic/manual/in-flight update controls passed (fake boundaries)",
  );
}

let completed = false;
process.once("beforeExit", () => {
  if (!completed) throw new Error("unsettled fake lifecycle");
});
main()
  .finally(() => {
    completed = true;
  })
  .catch((error) => {
    console.error(error);
    process.exitCode = 1;
  });
