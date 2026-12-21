// Production modules with fake VS Code, LanguageClient and update process boundaries.
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const { EventEmitter } = require("node:events");
const esbuild = require("esbuild");

async function main() {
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
  const vscode = {
    EventEmitter: class {
      event() {
        return { dispose() {} };
      }
      fire() {}
      dispose() {}
    },
    Uri: { parse: (value) => value },
    l10n: { t: (text) => text },
    workspace: {
      textDocuments: [],
      getConfiguration: () => ({
        get: (key, fallback) => (key === "lsp.portableOnly" ? portable : fallback),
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
      showWarningMessage: async (message) => warnings.push(message),
      showInformationMessage: async (message) => {
        notices.push(message);
      },
    },
  };
  const childProcess = {
    spawn(command, args) {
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
    async start() {
      launches.push(this.options.args);
      if (oldCLI) throw new Error("unknown flag: --portable-only");
    }
    async stop() {}
    async setTrace() {}
    async sendNotification() {}
  }
  const cache = {};
  const xlflow = {
    resolveWorkspaceRoot: async () => undefined,
    runXlflowCommand: async (args) => {
      checks.push(args);
      return oldCLI ? 2 : 0;
    },
  };
  function load(name) {
    if (cache[name]) return cache[name];
    const code = esbuild.transformSync(
      fs.readFileSync(path.join(__dirname, "../src", `${name}.ts`), "utf8"),
      { loader: "ts", format: "cjs", target: "node20" },
    ).code;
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
  const channels = { output: { info() {}, error() {}, appendLine() {}, show() {} }, trace: {} };
  const context = {
    subscriptions: [],
    globalState: { get: () => undefined, update: async () => {} },
  };
  const manager = new XlflowLanguageClientManager(channels);
  const service = new XlflowUpdateService(context);
  load("commands").registerCommands(context, manager, {}, service, channels, {}, {}, {});
  const available = { ok: true, executable: "fake-xlflow", version: "1.0.0" };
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
  holdUpdate = true;
  const inFlight = service.checkAutomatic(available);
  assert.equal(updates.length, 3);
  portable = true;
  const previousNotices = notices.length;
  await service.checkAutomatic(available);
  assert.equal(updates.length, 3, "opt-in admits no new automatic update");
  pending.shift()();
  await inFlight;
  assert.equal(notices.length, previousNotices, "in-flight result does not prompt after opt-in");
  console.log(
    "portable LSP config/check/launch, old CLI fail-closed, automatic/manual/in-flight update controls passed (fake boundaries)",
  );
}

main().catch((error) => {
  console.error(error);
  process.exitCode = 1;
});
