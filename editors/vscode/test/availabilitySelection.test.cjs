// Actual availability/update services; version and update subprocesses are fakes.
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const { EventEmitter } = require("node:events");
const esbuild = require("esbuild");
const requests = [];
let cli = "A",
  portable = true;
const notices = [];
const vscode = {
  EventEmitter: class {
    listeners = new Set();
    event = (listener) => {
      this.listeners.add(listener);
      return { dispose: () => this.listeners.delete(listener) };
    };
    fire(value) {
      for (const listener of this.listeners) listener(value);
    }
    dispose() {
      this.listeners.clear();
    }
  },
  Uri: { parse: (value) => value },
  l10n: { t: (text) => text },
  workspace: {
    getConfiguration: () => ({
      get: (key, fallback) =>
        key === "path" ? cli : key === "lsp.portableOnly" ? portable : fallback,
      inspect: () => undefined,
    }),
  },
  window: {
    showWarningMessage: async (message) => {
      notices.push(message);
    },
    showInformationMessage: async (message) => {
      notices.push(message);
    },
  },
};
const childProcess = {
  spawn(command, args) {
    const child = new EventEmitter();
    child.stdout = new EventEmitter();
    child.stderr = new EventEmitter();
    const record = {
      command,
      kind: args.includes("version") ? "version" : "update",
      settled: false,
      child,
    };
    record.finish = (version = "1.0.0") => {
      assert.equal(record.settled, false);
      record.settled = true;
      child.stdout.emit(
        "data",
        Buffer.from(
          record.kind === "version"
            ? `xlflow ${version}\n`
            : JSON.stringify({
                status: "ok",
                update: {
                  current_version: version,
                  latest_version: "9.0.0",
                  update_available: true,
                },
              }),
        ),
      );
      child.emit("close", 0);
    };
    child.kill = () => {
      if (!record.settled) {
        record.settled = true;
        child.emit("close", 143);
      }
    };
    requests.push(record);
    return child;
  },
};
const cache = {};
function load(name) {
  if (cache[name]) return cache[name];
  const refIndex = process.argv.indexOf("--source-ref");
  const source =
    refIndex !== -1 && ["cliAvailability", "updateCheck"].includes(name)
      ? require("node:child_process").execFileSync(
          "rtk",
          ["proxy", "git", "show", `${process.argv[refIndex + 1]}:editors/vscode/src/${name}.ts`],
          { encoding: "utf8" },
        )
      : fs.readFileSync(path.join(__dirname, "../src", `${name}.ts`), "utf8");
  const code = esbuild.transformSync(source, {
    loader: "ts",
    format: "cjs",
    target: "node20",
  }).code;
  const module = { exports: {} };
  new Function("require", "module", "exports", code)(
    (id) =>
      id === "vscode"
        ? vscode
        : id === "child_process"
          ? childProcess
          : id.startsWith("./")
            ? load(id.slice(2))
            : require(id),
    module,
    module.exports,
  );
  return (cache[name] = module.exports);
}
const tick = () => new Promise((resolve) => setImmediate(resolve));
function pending(command, kind) {
  const result = requests.filter((r) => !r.settled && r.command === command && r.kind === kind);
  assert.equal(result.length, 1, `single pending ${command}/${kind}`);
  return result[0];
}
async function main() {
  const { XlflowCliAvailabilityService } = load("cliAvailability");
  const { XlflowUpdateService } = load("updateCheck");
  if (process.argv.includes("--stale-manual-only")) {
    cli = "configured-B";
    const owner = new XlflowUpdateService(
      { globalState: { get: () => undefined, update: async () => {} } },
      {
        current: () => undefined,
        refresh: async () => ({ ok: true, executable: cli, version: "2.0.0" }),
      },
    );
    const manual = owner.checkManual({ ok: true, executable: "stale-A", version: "1.0.0" });
    await tick();
    const request = requests.find((r) => r.kind === "update");
    assert.ok(request);
    request.finish("2.0.0");
    await manual;
    console.log(JSON.stringify({ configured: cli, executed: request.command }));
    assert.equal(request.command, cli, "stale availability cannot execute old CLI");
    return;
  }
  const service = new XlflowCliAvailabilityService();
  const publications = [];
  service.onDidChangeAvailability((value) => publications.push(value.executable));
  const a = service.refresh(),
    sameA = service.refresh();
  assert.equal(requests.length, 1);
  cli = "B";
  assert.equal(service.current(), undefined, "old availability is hidden immediately");
  const b = service.refresh(),
    sameB = service.refresh();
  assert.equal(requests.length, 2, "changed selection does not borrow A probe");
  pending("A", "version").finish();
  await tick();
  assert.deepEqual(publications, [], "old probe must not publish");
  pending("B", "version").finish("2.0.0");
  const results = await Promise.all([a, sameA, b, sameB]);
  assert.ok(results.every((result) => result.executable === "B"));
  assert.deepEqual(publications, ["B"]);

  const aba = new XlflowCliAvailabilityService();
  const abaPublications = [];
  aba.onDidChangeAvailability((value) => abaPublications.push(value.version));
  cli = "ABA-A";
  const oldA = aba.refresh();
  const oldProbe = pending(cli, "version");
  cli = "ABA-B";
  const oldB = aba.refresh();
  const bProbe = pending(cli, "version");
  cli = "ABA-A";
  const freshA = aba.refresh();
  const aProbes = requests.filter((r) => !r.settled && r.command === cli && r.kind === "version");
  assert.equal(aProbes.length, 2);
  aProbes[1].finish("3.0.0");
  await freshA;
  oldProbe.finish("1.0.0");
  bProbe.finish("2.0.0");
  assert.ok((await Promise.all([oldA, oldB])).every((result) => result.version === "xlflow 3.0.0"));
  assert.deepEqual(abaPublications, ["xlflow 3.0.0"]);

  cli = "B";
  const context = { globalState: { get: () => undefined, update: async () => {} } };
  const updates = new XlflowUpdateService(context, service);
  const cachedB = service.current();
  const populate = updates.checkManual(cachedB);
  pending("B", "update").finish("2.0.0");
  await populate;
  assert.equal(updates.current().kind, "available");
  cli = "C";
  const cAvailability = service.refresh();
  assert.equal(updates.current().kind, "unknown", "configured path alone invalidates status");
  const manualOld = updates.checkManual(cachedB),
    manualCurrent = updates.checkManual(undefined);
  assert.equal(
    requests.filter((r) => !r.settled && r.kind === "update").length,
    0,
    "stale B snapshot never executes B",
  );
  assert.equal(requests.filter((r) => !r.settled && r.command === "C").length, 1);
  pending("C", "version").finish("3.0.0");
  await cAvailability;
  await tick();
  assert.equal(
    requests.filter((r) => !r.settled && r.kind === "update").length,
    1,
    "same current selection shares update",
  );
  const updateCount = requests.filter((r) => r.kind === "update").length;
  await updates.checkAutomatic(cachedB);
  assert.equal(
    requests.filter((r) => r.kind === "update").length,
    updateCount,
    "portable automatic check starts no update",
  );
  pending("C", "update").finish("3.0.0");
  await Promise.all([manualOld, manualCurrent]);
  assert.equal(updates.current().kind, "available");

  const cachedC = service.current();
  const reprobe = service.refresh();
  pending("C", "version").finish("4.0.0");
  await reprobe;
  assert.equal(updates.current().kind, "unknown", "new version invalidates old status");
  const late = updates.checkManual(cachedC);
  await tick();
  const beforeNotice = notices.length;
  cli = "D";
  pending("C", "update").finish("4.0.0");
  await late;
  assert.equal(updates.current().kind, "unknown");
  assert.equal(
    notices.length,
    beforeNotice,
    "path flip without select callback suppresses old result/prompt",
  );

  portable = false;
  const automatic = updates.checkAutomatic(cachedC);
  assert.equal(
    requests.filter((r) => !r.settled && r.command === "D" && r.kind === "version").length,
    1,
  );
  portable = true;
  const beforeAutomatic = requests.filter((r) => r.kind === "update").length;
  pending("D", "version").finish("5.0.0");
  await automatic;
  assert.equal(
    requests.filter((r) => r.kind === "update").length,
    beforeAutomatic,
    "portable flip during availability blocks execution",
  );

  const d = service.current();
  const subscription = updates.onDidChangeUpdate((status) => {
    if (status.kind === "checking") cli = "E";
  });
  await updates.checkManual(d);
  subscription.dispose();
  assert.equal(
    requests.filter((r) => r.command === "D" && r.kind === "update").length,
    0,
    "last-moment selection flip is checked before spawn",
  );
  assert.ok(requests.every((r) => r.settled));
  console.log(
    "availability/update selection controls passed: pending migration, single-flight, ABA generation, stale manual, version, publish/execute rechecks, portable automatic and in-flight prompt boundaries",
  );
}
let completed = false;
process.once("beforeExit", () => {
  if (!completed) throw new Error("unsettled selection fixture");
});
main()
  .finally(() => {
    completed = true;
    for (const request of requests) request.child.kill();
  })
  .catch((error) => {
    console.error(error);
    process.exitCode = 1;
  });
