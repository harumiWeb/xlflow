"""Measure actual accepted Full stdio LSP publications, with protocol barriers.

Only called by the developer collector against invocation-owned workspaces.
Telemetry is used for completion evidence, never as a performance measurement.
"""

import json
from pathlib import Path
import queue
import subprocess
import sys
import threading
import time


class Client:
    def __init__(self, request):
        self.events = queue.Queue()
        self.log_path = Path(request["workspace"]) / "metrics-lsp-stderr.log"
        self.process = subprocess.Popen(
            [request["server"], "serve", request["workspace"], request["metadata"]],
            stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.PIPE,
            cwd=request["workspace"],
        )
        self.next_id = 0
        self.published = {}
        self.log_tail = []
        self.semantic_ready = False
        threading.Thread(target=self.read_stdout, daemon=True).start()
        threading.Thread(target=self.read_stderr, daemon=True).start()
        try:
            root_uri = Path(request["workspace"]).as_uri()
            self.call("initialize", {"processId": None, "rootUri": root_uri,
                                     "capabilities": {"textDocument": {"publishDiagnostics": {"versionSupport": True}}}})
            self.send("initialized", {})
            if not self.semantic_ready:
                self.until(lambda kind, value: kind == "log" and self.initial_index_finished(value))
        except BaseException:
            if self.process.poll() is None:
                self.process.kill()
            self.process.wait(timeout=15)
            raise

    @staticmethod
    def initial_index_finished(line):
        # Corpus syntax recovery can legitimately make the project incomplete.
        # Completion is observable even when no successful readiness event is
        # emitted. Never reinterpret the completion marker as binding completeness.
        return 'event="semanticIndexReady"' in line or ('operation="workspaceSymbols/index/initial"' in line and "file_count=" in line)

    def read_stdout(self):
        try:
            while True:
                headers = {}
                while True:
                    line = self.process.stdout.readline()
                    if not line:
                        raise EOFError("LSP stdout closed")
                    if line in (b"\r\n", b"\n"):
                        break
                    key, value = line.decode("ascii").split(":", 1)
                    headers[key.lower()] = value.strip()
                length = int(headers["content-length"])
                body = b""
                while len(body) < length:
                    block = self.process.stdout.read(length - len(body))
                    if not block:
                        raise EOFError("truncated LSP message")
                    body += block
                self.events.put(("message", json.loads(body)))
        except Exception as exc:
            self.events.put(("error", str(exc)))

    def read_stderr(self):
        with self.log_path.open("ab") as log:
            for line in self.process.stderr:
                log.write(line)
                log.flush()
                self.events.put(("log", line.decode("utf-8", "replace").strip()))

    def send(self, method, params, request_id=None):
        message = {"jsonrpc": "2.0", "method": method, "params": params}
        if request_id is not None:
            message["id"] = request_id
        body = json.dumps(message, ensure_ascii=False).encode("utf-8")
        self.process.stdin.write(f"Content-Length: {len(body)}\r\n\r\n".encode("ascii") + body)
        self.process.stdin.flush()

    def until(self, predicate):
        deadline = time.monotonic() + 180
        while True:
            try:
                kind, value = self.events.get(timeout=max(0.001, deadline - time.monotonic()))
            except queue.Empty as exc:
                raise RuntimeError("LSP completion unverified: " + "\n".join(self.log_tail[-8:])) from exc
            if kind == "error":
                raise RuntimeError(value)
            if kind == "log":
                self.semantic_ready |= self.initial_index_finished(value)
                self.log_tail.append(value)
                self.log_tail = self.log_tail[-30:]
            if kind == "message" and value.get("method") == "textDocument/publishDiagnostics":
                params = value["params"]
                self.published[params["uri"]] = params["diagnostics"]
            if kind == "message" and "method" in value and "id" in value:
                # The server may ask to register capabilities or configure itself.
                response = {"jsonrpc": "2.0", "id": value["id"], "result": None}
                body = json.dumps(response).encode()
                self.process.stdin.write(f"Content-Length: {len(body)}\r\n\r\n".encode() + body)
                self.process.stdin.flush()
            if predicate(kind, value):
                return value

    def call(self, method, params):
        self.next_id += 1
        request_id = self.next_id
        self.send(method, params, request_id)
        response = self.until(lambda kind, value: kind == "message" and value.get("id") == request_id and "method" not in value)
        if "error" in response:
            raise RuntimeError(str(response["error"]))
        return response.get("result")

    def full(self, uri, version):
        self.until(lambda kind, value: kind == "log" and 'phase="full"' in value
                   and f'uri="{uri}"' in value and f"version={version} " in value
                   and 'outcome="ok"' in value and "discarded=false" in value)
        # Full telemetry follows publication. A later protocol response proves
        # the stdout reader has consumed the preceding publication as well.
        self.call("textDocument/hover", {"textDocument": {"uri": uri}, "position": {"line": 0, "character": 0}})
        if uri not in self.published:
            raise RuntimeError("Full completion lacked a diagnostic publication")
        return normalize(self.published[uri])

    def close(self):
        if self.process.poll() is None:
            try:
                self.call("shutdown", None)
                self.send("exit", None)
                self.process.stdin.close()
                self.process.wait(timeout=15)
            finally:
                if self.process.poll() is None:
                    self.process.kill()
                    self.process.wait(timeout=15)


def normalize(diagnostics):
    # Keep exact identity and multiplicity; source paths and prose are irrelevant.
    return sorted([{"code": d.get("code"), "severity": d.get("severity"), "range": d["range"]}
                   for d in diagnostics], key=lambda d: json.dumps(d, sort_keys=True))


def run(request, warm):
    client = Client(request)
    result = {}
    try:
        for mapped, logical in sorted(request["mappings"].items()):
            if logical not in request["files"]:
                continue
            path = Path(request["workspace"]) / mapped
            uri = path.as_uri()
            source = path.read_text(encoding="utf-8")
            client.send("textDocument/didOpen", {"textDocument": {"uri": uri, "languageId": "vba", "version": 1, "text": source}})
            first = client.full(uri, 1)
            if warm:
                eof = {"line": source.count("\n"), "character": len(source.rsplit("\n", 1)[-1].encode("utf-16-le")) // 2}
                # Real ranged incremental edit in an unsaved LSP overlay. A
                # trailing comment changes no existing gold source positions.
                client.send("textDocument/didChange", {"textDocument": {"uri": uri, "version": 2},
                            "contentChanges": [{"range": {"start": eof, "end": eof},
                                                "text": "\n' catalogmetrics incremental control\n"}]})
                second = client.full(uri, 2)
                if first != second:
                    raise RuntimeError(f"warm/full diagnostic drift: {logical}")
            result[logical] = first
        return result
    finally:
        client.close()


def main():
    request = json.loads(Path(sys.argv[1]).read_text(encoding="utf-8"))
    observed = run(request, warm=True)
    fresh = run(request, warm=False)
    if observed != fresh:
        raise RuntimeError("warm versus fresh LSP diagnostic drift")
    rows = []
    for file, diagnostics in sorted(observed.items()):
        for d in diagnostics:
            r = d["range"]
            rows.append({"surface": "lsp", "file": file, "code": str(d["code"]),
                         "severity": {1: "error", 2: "warning", 3: "info", 4: "hint"}.get(d["severity"], "unknown"),
                         "range": {"start_line": r["start"]["line"], "start_column": r["start"]["character"],
                                   "end_line": r["end"]["line"], "end_column": r["end"]["character"]}})
    print(json.dumps(rows, sort_keys=True))


if __name__ == "__main__":
    main()
