// Fixed-dependency source contract. Extracted methods use fake collaborators;
// no dependency instance, real process, OS timer, kill or private API is invoked.
const fs = require("node:fs");
const path = require("node:path");
const crypto = require("node:crypto");
const assert = require("node:assert/strict");
const { EventEmitter } = require("node:events");
const dependency = path.resolve(
  path.dirname(require.resolve("vscode-languageclient/node")),
  "../..",
);
const read = (name) => fs.readFileSync(path.join(dependency, name), "utf8");
assert.equal(
  JSON.parse(read("package.json")).version,
  "10.0.0",
  "re-audit transport ownership on dependency upgrades",
);
assert.equal(
  JSON.parse(fs.readFileSync(path.join(__dirname, "../package.json"), "utf8")).dependencies[
    "vscode-languageclient"
  ],
  "10.0.0",
);
assert.match(
  fs.readFileSync(path.join(__dirname, "../pnpm-lock.yaml"), "utf8"),
  /vscode-languageclient:\s*\n\s*specifier: 10\.0\.0\s*\n\s*version: 10\.0\.0/,
);
const hashes = {
  "lib/common/client.js": "576fbc47d8d1631e982708b93ded7650d34e8efa9cf4692d3c6dc6e7657e31ac",
  "lib/node/main.js": "85306d0d9cc627860a993844b9159bf892902520059d101b0219dee44647c1fe",
  "lib/node/main.d.ts": "a9f4d4a6f37c0123692dad695d9deba25f06c74d6d80b9179c707b09320329f4",
  "lib/node/processes.js": "fcbebfc164974332f16b91b5fa872d70cc6d482813382702557d528fae1f2a16",
};
for (const [name, expected] of Object.entries(hashes)) {
  assert.equal(
    crypto
      .createHash("sha256")
      .update(fs.readFileSync(path.join(dependency, name)))
      .digest("hex"),
    expected,
    `${name}: re-audit source contract before changing this pin`,
  );
}
const node = read("lib/node/main.js"),
  common = read("lib/common/client.js");
function cut(text, begin, end) {
  const first = text.indexOf(begin),
    last = text.indexOf(end, first);
  assert.ok(first >= 0 && last > first);
  return text.slice(first, last);
}
const transports = cut(node, "    createMessageTransports(_encoding)", "    _getRuntimePath(");
const startError = node.slice(node.indexOf("function handleChildProcessStartError("));
const shutdown = cut(common, "    async shutdown(mode, timeout = 2000)", "    cleanUp(mode)");
const nodeShutdown = cut(
  node,
  "    shutdown(mode, timeout = 2000)",
  "    checkProcessDied(childProcess)",
);
const states = { Initial: 0, Starting: 1, Running: 2, Stopped: 3, Stopping: 4, StartFailed: 5 };
let timeout, lastChild, spawnOptions, spawnArgs;
const fakeCP = {
  spawn(command, args, options) {
    lastChild = new EventEmitter();
    spawnOptions = options;
    spawnArgs = args;
    if (command === "missing-A") {
      const child = lastChild;
      queueMicrotask(() => child.emit("error", new Error("ENOENT")));
    } else lastChild.pid = 42;
    return lastChild;
  },
};
const Probe = new Function(
  "cp",
  "readline",
  "Is",
  "TransportKind",
  "Executable",
  "NodeModule",
  "node_1",
  "ClientState",
  "ShutdownMode",
  "vscode_languageserver_protocol_1",
  startError +
    " class Base { " +
    shutdown +
    " } return class Probe extends Base { " +
    transports +
    " " +
    nodeShutdown +
    " }",
)(
  fakeCP,
  { createInterface: () => new EventEmitter() },
  { func: (value) => typeof value === "function" },
  { stdio: 1 },
  { is: () => true },
  { is: () => false },
  { StreamMessageReader: class {}, StreamMessageWriter: class {} },
  states,
  { Stop: 0 },
  {
    RAL: () => ({
      timer: {
        setTimeout: (callback, milliseconds) => {
          assert.equal(milliseconds, 2000);
          timeout = callback;
        },
      },
    }),
  },
);
function fixture(command) {
  const checks = [];
  return Object.assign(new Probe(), {
    _serverOptions: {
      command,
      args: ["lsp", "--stdio", "--portable-only"],
      transport: 1,
      options: { cwd: "fake", env: { XLFLOW_LSP_STARTUP_ID: "probe" } },
    },
    _getServerWorkingDir: async () => undefined,
    _ignoredRegistrations: new Set(),
    cleanUp() {},
    cleanUpChannel() {},
    info() {},
    error() {},
    activeConnection() {
      return this.connection;
    },
    checkProcessDied(child) {
      checks.push(child);
    },
    checks,
  });
}
async function main() {
  const missing = fixture("missing-A");
  await assert.rejects(
    missing.createMessageTransports(),
    (error) =>
      typeof error === "string" &&
      (error === "Launching server using command missing-A failed." ||
        error.startsWith("Launching server using command missing-A failed. ")),
  );
  assert.equal(missing._serverProcess, undefined);
  missing.$state = states.StartFailed;
  await assert.rejects(missing.shutdown(0), /not running/);
  await assert.rejects(missing.shutdown(0), /not running/);
  const live = fixture("valid");
  await live.createMessageTransports();
  const child = lastChild;
  assert.equal(live._serverProcess, child);
  assert.equal(spawnOptions.cwd, "fake");
  assert.equal(spawnOptions.env.XLFLOW_LSP_STARTUP_ID, "probe");
  assert.notEqual(spawnOptions.detached, true);
  assert.deepEqual(
    spawnArgs,
    ["lsp", "--stdio", "--portable-only", "--stdio"],
    "retain the existing Executable argv convention",
  );
  live.$state = states.Running;
  live.connection = { shutdown: () => new Promise(() => {}) };
  const failedStop = live.shutdown(0);
  timeout();
  await assert.rejects(failedStop, /timed out/);
  assert.equal(live.$state, states.Stopped);
  assert.equal(live._serverProcess, undefined);
  await live.shutdown(0);
  assert.deepEqual(live.checks, [child], "existing delayed cleanup remains scheduled once");
  console.log(
    "vscode-languageclient 10.0.0 exact pin/source, no-PID primitive failure and Executable shutdown/cleanup contract passed (extracted source/fakes only)",
  );
}
main().catch((error) => {
  console.error(error);
  process.exitCode = 1;
});
