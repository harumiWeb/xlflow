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
    record.fail = () => {
      assert.equal(record.settled, false);
      record.settled = true;
      child.emit("error", new Error("fake update failure"));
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

function pathChangeHandler(availability, updates) {
  const refIndex = process.argv.indexOf("--source-ref");
  const source =
    refIndex === -1
      ? fs.readFileSync(path.join(__dirname, "../src/extension.ts"), "utf8")
      : require("node:child_process").execFileSync(
          "rtk",
          ["proxy", "git", "show", `${process.argv[refIndex + 1]}:editors/vscode/src/extension.ts`],
          { encoding: "utf8" },
        );
  const start = source.indexOf(
    "async (event) => {",
    source.indexOf("vscode.workspace.onDidChangeConfiguration("),
  );
  const end = source.indexOf("\n    }),", start);
  assert.ok(start !== -1 && end !== -1);
  const code = esbuild.transformSync("module.exports = " + source.slice(start, end + 6), {
    loader: "ts",
    format: "cjs",
    target: "node20",
  }).code;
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
    code,
  )(
    module,
    { restart: async () => {} },
    {
      output: {
        error: (error) => {
          throw error;
        },
      },
    },
    { invalidate() {}, load() {} },
    { invalidate() {}, load: async () => {} },
    availability,
    updates,
    async () => {},
    { refreshAuto: async () => {} },
  );
  return () => module.exports({ affectsConfiguration: (key) => key === "xlflow.path" });
}

async function eventABA(XlflowCliAvailabilityService, XlflowUpdateService) {
  const availability = new XlflowCliAvailabilityService();
  const writes = [];
  const updates = new XlflowUpdateService(
    {
      globalState: {
        get: () => undefined,
        update: async (...args) => {
          writes.push(args);
        },
      },
    },
    availability,
  );
  const statuses = [];
  updates.onDidChangeUpdate((status) => statuses.push(status.kind));
  const change = pathChangeHandler(availability, updates);
  portable = true;
  cli = "event-A";
  const first = availability.refresh();
  pending(cli, "version").finish("1.0.0");
  await first;
  const old = updates.checkManual(availability.current());
  const oldUpdate = pending(cli, "update");
  cli = "event-B";
  const b = change();
  const bProbe = pending(cli, "version");
  if (!process.argv.includes("--pending-result-only")) {
    assert.equal(statuses.at(-1), "unknown", "path event clears update status before probe await");
  }
  cli = "event-A";
  const a = change();
  const aProbe = pending(cli, "version");
  const noticeCount = notices.length;
  oldUpdate.finish("1.0.0");
  await old;
  assert.equal(
    updates.current().kind,
    "unknown",
    "ABA rejects old result while new A probe is pending",
  );
  assert.equal(notices.length, noticeCount, "ABA cannot display an old CLI prompt");
  assert.deepEqual(writes, [], "manual result does not publish automatic timing");
  aProbe.finish("3.0.0");
  bProbe.finish("2.0.0");
  await Promise.all([a, b]);
  assert.equal(availability.current().version, "xlflow 3.0.0");

  // Even the same path/version is a new selection after two configuration events.
  const stale = updates.checkManual(availability.current());
  const staleUpdate = pending(cli, "update");
  cli = "event-B";
  const secondB = change();
  const secondBProbe = pending(cli, "version");
  cli = "event-A";
  const secondA = change();
  const secondAProbe = pending(cli, "version");
  secondAProbe.finish("3.0.0");
  secondBProbe.finish("2.0.0");
  await Promise.all([secondA, secondB]);
  const fresh = updates.checkManual(availability.current());
  const aUpdates = requests.filter((r) => !r.settled && r.command === cli && r.kind === "update");
  assert.equal(aUpdates.length, 2, "new generation never borrows old same-path/version request");
  staleUpdate.finish("3.0.0");
  await stale;
  assert.equal(
    updates.current().kind,
    "checking",
    "old result cannot replace current check status",
  );
  aUpdates.find((r) => r !== staleUpdate).finish("3.0.0");
  await fresh;
  assert.equal(updates.current().kind, "available");
  const before = requests.length;
  await updates.checkAutomatic(availability.current());
  assert.equal(requests.length, before, "portable automatic suppression survives invalidation");
  updates.dispose();
  availability.dispose();
  console.log(
    "actual path-event ABA: pending and same-version old result rejected; current manual succeeds; automatic suppressed",
  );
}

async function automaticPolicy(XlflowUpdateService, mode) {
  cli = "policy-" + mode;
  portable = false;
  const statuses = [],
    writes = [];
  const owner = new XlflowUpdateService({
    globalState: {
      get: () => undefined,
      update: async (...args) => writes.push(args),
    },
  });
  owner.onDidChangeUpdate((status) => statuses.push(status.kind));
  const availability = { ok: true, executable: cli, version: "1.0.0" };
  const automatic = owner.checkAutomatic(availability);
  const old = pending(cli, "update");
  const beforeNotices = notices.length;
  portable = true;
  let manual;
  if (mode === "manual-join") {
    manual = owner.checkManual(availability);
    assert.equal(
      requests.filter((r) => !r.settled && r.command === cli && r.kind === "update").length,
      2,
      "explicit portable manual check must not borrow a discarded automatic result",
    );
  }
  if (mode === "error") old.fail();
  else old.finish();
  await automatic;
  assert.ok(
    !statuses.includes("available") && !statuses.includes("error"),
    "automatic result publishes no success/error status after opt-in",
  );
  assert.equal(notices.length, beforeNotices, "automatic result has no prompt after opt-in");
  assert.deepEqual(writes, [], "discarded automatic result does not update lastChecked");
  if (manual) {
    pending(cli, "update").finish();
    await manual;
    assert.equal(owner.current().kind, "available", "explicit manual result remains available");
    assert.ok(notices.length > beforeNotices);
  }
  owner.dispose();
  console.log("automatic policy result control passed", mode);
}

const sharedPolicyModes = [
  "checking-success",
  "checking-error",
  "later-manual",
  "prelaunch-policy",
  "join-before-success",
  "join-before-error",
  "multi-join-before",
  "join-before-manual-error",
  "join-before-policy-return",
  "default-sharing",
  "stale-path",
  "owner-live-success",
  "owner-live-error",
  "owner-completed-success",
  "owner-completed-error",
];

async function sharedAutomaticPolicy(XlflowUpdateService, mode) {
  cli = "shared-" + mode;
  portable = false;
  let joinedActive = false;
  const writes = [],
    statuses = [];
  const owner = new XlflowUpdateService({
    globalState: {
      get: () => undefined,
      update: async (...args) => writes.push(args),
    },
  });
  owner.onDidChangeUpdate((status) => {
    statuses.push(status.kind);
    if (mode === "prelaunch-policy" && status.kind === "checking") portable = true;
    if (mode === "join-before-policy-return" && joinedActive && status.kind === "unknown") {
      portable = false;
    }
  });
  const availability = { ok: true, executable: cli, version: "1.0.0" };
  const before = requests.length,
    beforeNotices = notices.length;
  const automatic = owner.checkAutomatic(availability);
  if (mode === "prelaunch-policy") {
    await automatic;
    assert.equal(requests.length, before, "opt-in before spawn starts no automatic request");
    assert.equal(
      owner.current().kind,
      "unknown",
      "prelaunch invalidation clears its checking state",
    );
    assert.equal(statuses.at(-1), "unknown");
    owner.dispose();
    console.log("shared automatic policy control passed", mode);
    return;
  }
  const old = pending(cli, "update");
  const joined =
    mode.startsWith("join-before") ||
    mode === "multi-join-before" ||
    mode === "default-sharing" ||
    mode === "stale-path";
  const manuals = joined ? [owner.checkManual(availability)] : [];
  joinedActive = joined;
  if (mode === "multi-join-before") manuals.push(owner.checkManual(availability));
  assert.equal(
    requests.length,
    before + 1,
    "normal same-selection calls share the automatic request",
  );
  portable = mode !== "default-sharing";
  if (mode.startsWith("owner-")) manuals.push(owner.checkManual(availability));
  if (mode === "stale-path") {
    cli = "replacement";
    owner.invalidateSelection();
  }
  if (mode.startsWith("owner-completed")) {
    const manualRequest = requests.slice(before).find((r) => r !== old && !r.settled);
    assert.ok(manualRequest);
    manualRequest.finish();
    await Promise.all(manuals);
    assert.equal(owner.current().kind, "available");
  }
  const unknownBefore = statuses.filter((kind) => kind === "unknown").length;
  if (mode.endsWith("error") && mode !== "join-before-manual-error") old.fail();
  else old.finish();
  await automatic;
  await tick();
  if (mode.startsWith("owner-")) {
    const expected = mode.startsWith("owner-completed") ? "available" : "checking";
    assert.equal(owner.current().kind, expected, "discard must not clear newer manual ownership");
    assert.equal(statuses.filter((kind) => kind === "unknown").length, unknownBefore);
  } else if (mode.startsWith("checking") || mode === "later-manual") {
    assert.equal(
      owner.current().kind,
      "unknown",
      "discarded request terminates its own checking state",
    );
    assert.equal(statuses.at(-1), "unknown", "consumers receive the terminal state");
    assert.equal(notices.length, beforeNotices);
  }
  if (joined && mode !== "default-sharing" && mode !== "stale-path") {
    assert.equal(
      requests.length,
      before + 2,
      "joined explicit callers share one fresh manual request",
    );
  }
  if (mode === "later-manual") manuals.push(owner.checkManual(availability));
  if (
    manuals.length &&
    mode !== "stale-path" &&
    mode !== "default-sharing" &&
    !mode.startsWith("owner-completed")
  ) {
    const request = pending(cli, "update");
    if (mode === "join-before-manual-error") request.fail();
    else request.finish();
  }
  await Promise.all(manuals);
  if (mode === "stale-path") {
    assert.equal(requests.length, before + 1, "a changed selection never retries the old CLI");
    assert.equal(notices.length, beforeNotices);
  } else if (manuals.length) {
    assert.equal(owner.current().kind, mode === "join-before-manual-error" ? "error" : "available");
    assert.ok(notices.length > beforeNotices, "an explicit current caller receives its result");
  }
  assert.equal(writes.length, mode === "default-sharing" ? 1 : 0);
  assert.ok(requests.slice(before).every((r) => r.settled));
  owner.dispose();
  console.log("shared automatic policy control passed", mode);
}

const producerModes = [
  "off-success-last",
  "off-error-last",
  "off-success-first",
  "off-error-first",
  "on-success-last",
  "on-error-last",
  "manual-error-success",
  "manual-error-error",
  "joined-older-manual",
  "manuals-share",
  "auto-shares-manual",
  "default-shared-auto",
  "prompt-after-manual",
  "path-aba",
];

async function producerOwnership(XlflowUpdateService, mode) {
  cli = "producer-" + mode;
  portable = false;
  const before = requests.length,
    beforeNotices = notices.length,
    writes = [];
  let releaseTiming;
  const owner = new XlflowUpdateService({
    globalState: {
      get: () => undefined,
      update: async (...args) => {
        writes.push(args);
        if (mode === "prompt-after-manual") {
          await new Promise((resolve) => (releaseTiming = resolve));
        }
      },
    },
  });
  const availability = { ok: true, executable: cli, version: "1.0.0" };
  if (mode === "manuals-share" || mode === "auto-shares-manual") {
    portable = true;
    const first = owner.checkManual(availability);
    let second;
    if (mode === "manuals-share") second = owner.checkManual(availability);
    else {
      portable = false;
      second = owner.checkAutomatic(availability);
    }
    assert.equal(requests.length, before + 1, "same current producer is shared");
    pending(cli, "update").finish("2.0.0");
    await Promise.all([first, second]);
    assert.equal(owner.current().info.currentVersion, "2.0.0");
    assert.ok(notices.length > beforeNotices);
    assert.equal(writes.length, 0, "sharing manual work does not create automatic timing");
    owner.dispose();
    return;
  }
  const automatic = owner.checkAutomatic(availability);
  const old = pending(cli, "update");
  const joined =
    mode === "joined-older-manual" || mode === "default-shared-auto"
      ? owner.checkManual(availability)
      : undefined;
  if (mode === "default-shared-auto") {
    old.finish("1.0.0");
    await Promise.all([automatic, joined]);
    assert.equal(requests.length, before + 1);
    assert.equal(owner.current().info.currentVersion, "1.0.0");
    assert.equal(writes.length, 1);
    assert.ok(notices.length > beforeNotices);
    owner.dispose();
    return;
  }
  if (mode === "prompt-after-manual") {
    old.finish("1.0.0");
    await tick();
    assert.equal(typeof releaseTiming, "function", "automatic prompt awaits timing publication");
  }
  portable = true;
  if (mode === "path-aba") {
    cli = "replacement";
    owner.invalidateSelection();
    cli = availability.executable;
    owner.invalidateSelection();
  }
  const manual = owner.checkManual(availability);
  const fresh = requests.slice(before).find((request) => request !== old && !request.settled);
  assert.ok(fresh, "portable manual request has a distinct producer");
  const oldFirst = mode.endsWith("first");
  const finishOld = () => {
    if (mode.includes("error") && !mode.endsWith("success")) old.fail();
    else old.finish("1.0.0");
  };
  if (oldFirst) {
    portable = false;
    finishOld();
    await automatic;
    assert.equal(owner.current().kind, "checking", "old producer cannot replace pending manual");
    assert.equal(
      notices.length,
      beforeNotices,
      "old producer cannot prompt while manual is pending",
    );
  }
  if (mode.startsWith("manual-error")) fresh.fail();
  else fresh.finish("2.0.0");
  await manual;
  const expected = JSON.parse(JSON.stringify(owner.current()));
  const afterManualNotices = notices.length;
  assert.equal(expected.kind, mode.startsWith("manual-error") ? "error" : "available");
  if (!mode.startsWith("on-")) portable = false;
  if (mode === "prompt-after-manual") releaseTiming();
  else if (!oldFirst) finishOld();
  await automatic;
  if (joined) await joined;
  assert.deepEqual(
    JSON.parse(JSON.stringify(owner.current())),
    expected,
    "older producer must preserve the newer manual result after opt-out",
  );
  assert.equal(notices.length, afterManualNotices, "old result cannot display a superseded prompt");
  assert.equal(requests.length, before + 2, "older joined intent cannot start a third recovery");
  assert.equal(writes.length, mode === "prompt-after-manual" ? 1 : 0);
  assert.ok(requests.slice(before).every((request) => request.settled));
  owner.dispose();
  console.log("update producer ownership control passed", mode);
}

async function main() {
  const { XlflowCliAvailabilityService } = load("cliAvailability");
  const { XlflowUpdateService } = load("updateCheck");
  const producerCaseIndex = process.argv.indexOf("--producer-case");
  if (producerCaseIndex !== -1) {
    await producerOwnership(XlflowUpdateService, process.argv[producerCaseIndex + 1]);
    return;
  }
  const sharedCaseIndex = process.argv.indexOf("--shared-policy-case");
  if (sharedCaseIndex !== -1) {
    await sharedAutomaticPolicy(XlflowUpdateService, process.argv[sharedCaseIndex + 1]);
    return;
  }
  const policyCaseIndex = process.argv.indexOf("--automatic-policy-case");
  if (policyCaseIndex !== -1) {
    await automaticPolicy(XlflowUpdateService, process.argv[policyCaseIndex + 1]);
    return;
  }
  if (process.argv.includes("--event-aba-only")) {
    await eventABA(XlflowCliAvailabilityService, XlflowUpdateService);
    return;
  }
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
  await eventABA(XlflowCliAvailabilityService, XlflowUpdateService);
  for (const mode of ["success", "error", "manual-join"]) {
    await automaticPolicy(XlflowUpdateService, mode);
  }
  for (const mode of sharedPolicyModes) await sharedAutomaticPolicy(XlflowUpdateService, mode);
  for (const mode of producerModes) await producerOwnership(XlflowUpdateService, mode);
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
