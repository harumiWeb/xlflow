// Real service + SessionManager; only VS Code and the CLI process boundary are stubbed.
// Fixture: native arm64 run49317916175, source merge7f2350e3, PR head448a1929.
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const { execFileSync } = require("node:child_process");
const esbuild = require("esbuild");

const fixture = JSON.parse(
  fs.readFileSync(path.join(__dirname, "fixtures/capabilities-darwin-448.json"), "utf8"),
);
const sourceRoot = path.join(__dirname, "../src");
const refIndex = process.argv.indexOf("--source-ref");
const sourceRef = refIndex === -1 ? undefined : process.argv[refIndex + 1];

function harness(envelope, platform = "darwin") {
  const warnings = [],
    cliCalls = [];
  let currentEnvelope = envelope;
  const vscode = {
    StatusBarAlignment: { Left: 1 },
    EventEmitter: class {
      event() {}
      fire() {}
      dispose() {}
    },
    ThemeColor: class {},
    window: {
      createStatusBarItem: () => ({ show() {}, dispose() {} }),
      showWarningMessage: async (message) => {
        warnings.push(message);
      },
    },
    commands: { executeCommand: async () => {} },
    l10n: { t: (text) => text },
  };
  const modules = {};
  let service;
  const xlflow = {
    xlflowCapabilities: () => service,
    resolveWorkspaceRoot: async () => ({ uri: { fsPath: "portable-project" } }),
    runXlflowJsonCommand: async (args) => {
      if (args.includes("capabilities"))
        return { exitCode: currentEnvelope ? 0 : 1, json: currentEnvelope };
      const operation = await service.beforeManagedCommand(args);
      if (operation === "blocked") return { exitCode: -1, stdout: "", stderr: "" };
      cliCalls.push(args);
      await service.afterManagedCommand(operation);
      return { exitCode: 0, json: { status: "ok", session: { active: false } } };
    },
  };
  function load(name) {
    if (modules[name]) return modules[name];
    const source = sourceRef
      ? execFileSync("git", ["show", `${sourceRef}:editors/vscode/src/${name}.ts`], {
          cwd: path.join(__dirname, "../../.."),
          encoding: "utf8",
        })
      : fs.readFileSync(path.join(sourceRoot, `${name}.ts`), "utf8");
    const code = esbuild.transformSync(source, {
      loader: "ts",
      format: "cjs",
      target: "node20",
    }).code;
    const module = { exports: {} };
    const localRequire = (name) =>
      name === "vscode"
        ? vscode
        : name === "./xlflow"
          ? xlflow
          : name.startsWith("./")
            ? load(name.slice(2))
            : require(name);
    new Function("require", "module", "exports", "process", code)(
      localRequire,
      module,
      module.exports,
      { ...process, platform },
    );
    return (modules[name] = module.exports);
  }
  const { XlflowCapabilitiesService, parseCapabilitiesEnvelope } = load("capabilities");
  const { SessionManager } = load("session");
  const sessions = new SessionManager({ output: { appendLine() {}, show() {} } });
  sessions.setProjectKind("ready");
  service = new XlflowCapabilitiesService(
    { output: {} },
    {
      currentBusyOperation: () => sessions.currentBusyOperation(),
      operationStarted: (operation) => sessions.setManagedOperation(operation),
      operationFinished: () => sessions.setManagedOperation(undefined),
      refreshStatus: () => sessions.refreshStatus(),
    },
  );
  return {
    sessions,
    service,
    warnings,
    cliCalls,
    xlflow,
    parseCapabilitiesEnvelope,
    setEnvelope: (value) => {
      currentEnvelope = value;
      service.invalidate();
    },
  };
}

async function main() {
  // The same false execution capability applies to Mac, Linux and opt-out WSL.
  const localWSL = structuredClone(fixture);
  Object.assign(localWSL.diagnostics.execution, {
    windows_delegation_supported: true,
    wsl_requested: false,
  });
  for (const { platform, envelope } of [
    { platform: "darwin", envelope: fixture },
    { platform: "linux", envelope: fixture },
    { platform: "linux", envelope: localWSL },
  ]) {
    const h = harness(envelope, platform);
    await h.sessions.refreshStatus(); // activation / initial workspace refresh
    h.service.invalidate();
    await h.sessions.refreshStatus(); // configuration / workspace change
    await h.xlflow.runXlflowJsonCommand(["push"]); // file command completion refresh
    assert.equal(h.sessions.currentSnapshot().state, "inactive");
    assert.equal(h.sessions.currentSnapshot().session.mode, "file");
    assert.equal(h.sessions.currentSnapshot().lastError, undefined);
    assert.deepEqual(h.warnings, []);
    assert.deepEqual(h.cliCalls, [["push"]]);
    assert.equal(await h.service.beforeManagedCommand(["run", "Main.Run"]), "blocked");
    assert.equal(await h.service.beforeTerminalCommand(["session", "start"]), false);
    assert.equal(h.warnings.length, 2, "explicit live requests still warn and refuse");
    await h.sessions.refreshStatus({ prompt: true, showOutput: true });
    assert.equal(h.warnings.length, 3, "explicit session status retains the live guard");
    await h.sessions.refreshStatus();
    assert.equal(
      h.sessions.currentSnapshot().lastError,
      undefined,
      "automatic refresh clears stale explicit errors",
    );
    const delegated = structuredClone(fixture);
    Object.assign(delegated.diagnostics.execution, {
      windows_delegation_supported: true,
      wsl_requested: true,
    });
    h.setEnvelope(delegated);
    await h.sessions.refreshStatus();
    assert.equal(
      h.cliCalls.filter((args) => args.includes("session")).length,
      1,
      "opt-in execution refreshes real session status",
    );
    assert.equal(h.sessions.currentSnapshot().lastError, undefined);
    h.setEnvelope(envelope);
    await h.sessions.refreshStatus();
    assert.equal(
      h.sessions.currentSnapshot().session.mode,
      "file",
      "config opt-out clears live state quietly",
    );
  }
  const legacy = harness(undefined);
  await legacy.sessions.refreshStatus();
  assert.equal(legacy.sessions.currentSnapshot().state, "inactive");
  assert.deepEqual(legacy.warnings, []);
  const windows = harness(undefined, "win32");
  await windows.sessions.refreshStatus();
  assert.equal(windows.cliCalls.length, 1, "legacy native Windows behavior is preserved");

  const cliIndex = process.argv.indexOf("--cli");
  const envelopeIndex = process.argv.indexOf("--envelope");
  if (cliIndex !== -1 || envelopeIndex !== -1) {
    const envelope = JSON.parse(
      cliIndex !== -1
        ? execFileSync(process.argv[cliIndex + 1], ["capabilities", "--json"], { encoding: "utf8" })
        : fs.readFileSync(process.argv[envelopeIndex + 1], "utf8"),
    );
    const current = harness(envelope, process.platform);
    const parsed = current.parseCapabilitiesEnvelope(envelope);
    assert.ok(parsed);
    assert.deepEqual(
      Object.keys(parsed.commands).sort(),
      Object.keys(envelope.capabilities.commands).sort(),
      "real CLI descriptors must all survive the extension parser",
    );
    assert.ok(parsed.commands.doctor);
    if (parsed.commands.doctor.default_backend === "file") {
      assert.deepEqual(parsed.commands.doctor.backends, { file: { requires_excel: false } });
    }
    await current.sessions.refreshStatus();
    assert.deepEqual(current.warnings, []);
    assert.equal(current.cliCalls.length, parsed.excel_execution_supported ? 1 : 0);
    assert.equal(current.sessions.currentSnapshot().lastError, undefined);
    console.log("real CLI JSON -> extension parser contract passed");
  }
  console.log(
    "real capability service/session refresh contract passed (retained native Darwin evidence)",
  );
}

main().catch((error) => {
  console.error(error);
  process.exitCode = 1;
});
