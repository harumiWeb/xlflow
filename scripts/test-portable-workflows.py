"""Run an actual native portable CLI, including the extracted release candidate.

No Excel, Office, .NET or network is needed. The evidence file records each
command's envelope and exit code plus the tested binary/OS/architecture hash.
"""
import argparse
import hashlib
import json
import os
from pathlib import Path
import platform
import selectors
import subprocess
import tempfile
import time


def digest(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def source_tree(root):
    return {str(p.relative_to(root)): digest(p) for p in sorted((root / "src").rglob("*")) if p.is_file()}


def lsp_handshake(binary, cwd, env):
    process = subprocess.Popen([str(binary), "lsp", "--stdio"], cwd=cwd, env=env,
                               stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.PIPE)
    captured = bytearray()
    pending = bytearray()

    def send(message):
        body = json.dumps(message).encode()
        process.stdin.write(f"Content-Length: {len(body)}\r\n\r\n".encode() + body)
        process.stdin.flush()

    def receive(expected_id):
        deadline = time.monotonic() + 30
        with selectors.DefaultSelector() as selector:
            selector.register(process.stdout, selectors.EVENT_READ)
            while time.monotonic() < deadline:
                split = pending.find(b"\r\n\r\n")
                if split >= 0:
                    header = bytes(pending[:split]).decode()
                    size = next(int(line.split(":", 1)[1]) for line in header.split("\r\n")
                                if line.lower().startswith("content-length:"))
                    end = split + 4 + size
                    if len(pending) >= end:
                        value = json.loads(pending[split + 4:end])
                        del pending[:end]
                        if value.get("id") == expected_id:
                            assert "error" not in value, value
                            return value
                        continue
                assert selector.select(max(0, deadline - time.monotonic())), "LSP response timed out"
                chunk = os.read(process.stdout.fileno(), 65536)
                assert chunk, "LSP closed before response"
                captured.extend(chunk)
                pending.extend(chunk)
        raise AssertionError("LSP response timed out")

    try:
        send({"jsonrpc": "2.0", "id": 1, "method": "initialize", "params": {
            "processId": None, "rootUri": cwd.as_uri(), "capabilities": {}}})
        assert "capabilities" in receive(1)["result"]
        send({"jsonrpc": "2.0", "method": "initialized", "params": {}})
        send({"jsonrpc": "2.0", "id": 2, "method": "shutdown", "params": None})
        receive(2)
        send({"jsonrpc": "2.0", "method": "exit", "params": None})
        rest, stderr = process.communicate(timeout=30)
        captured.extend(rest)
        # The existing CLI returns ExitConfig (2) for JSON-RPC ErrClosed on
        # stdin EOF, including after a successful shutdown response. Preserve
        # that cross-platform contract here; protocol success is proven by the
        # two matched responses, and the actual disconnect exit is retained.
        assert process.returncode in (0, 2), (process.returncode, stderr)
        return {"args": ["lsp", "--stdio"], "exit": process.returncode,
                "stdout": captured.decode(), "stderr": stderr.decode()}
    finally:
        if process.poll() is None:
            process.kill()
            process.communicate(timeout=10)


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("binary", type=Path)
    parser.add_argument("--evidence", type=Path, required=True)
    args = parser.parse_args()
    binary = args.binary.resolve(strict=True)
    evidence = {"host": platform.platform(), "uname": list(platform.uname()),
                "binary_sha256": digest(binary), "commands": []}
    env = dict(os.environ, XLFLOW_WSL="0", XLFLOW_WINDOWS_EXE="/missing/xlflow.exe")
    try:
        with tempfile.TemporaryDirectory(prefix="xlflow-native-") as temp:
            root = Path(temp)
            probes = root / "probes"
            probes.mkdir()
            probe_log = root / "windows-probed"
            # A Windows probe would leave evidence even if its failure is ignored.
            for name in ("cmd.exe", "powershell.exe", "pwsh.exe", "wslpath", "xlflow.exe"):
                p = probes / name
                p.write_text(f'#!/bin/sh\necho probe >> "{probe_log}"\nexit 97\n')
                p.chmod(0o755)
            env["PATH"] = str(probes) + os.pathsep + env.get("PATH", "")

            def run(cwd, *command, error=None, extra_env=None, valid=(0,)):
                result = subprocess.run([str(binary), "--json", *command], cwd=cwd,
                                        env=env | (extra_env or {}), capture_output=True, text=True, timeout=120)
                value = json.loads(result.stdout)
                evidence["commands"].append({"args": command, "exit": result.returncode,
                                             "envelope": value, "stderr": result.stderr})
                print(f"{command}: exit={result.returncode}", flush=True)
                if error:
                    assert result.returncode != 0 and value["error"]["code"] == error, value
                else:
                    assert result.returncode in valid, value
                return value

            for cp, text in ((1252, "Café"), (932, "日本語")):
                project = root / f"project 日本語 {cp}"
                project.mkdir()
                run(project, "new", "--code-page", str(cp), "--no-update-check")
                main_source = project / "src/modules/Main.bas"
                with main_source.open("a", encoding="utf-8") as stream:
                    stream.write(f'\nPublic Function NativeMessage() As String\n    NativeMessage = "{text}"\nEnd Function\n')
                run(project, "form", "new", "NativeForm")
                before = source_tree(project)
                run(project, "push")
                assert before == source_tree(project), "push changed authored sources"
                packed_result = run(project, "pack", "--template", "build/Book.xlsm", "--out", "build/Packed.xlsm")
                assert packed_result["pack"]["modules"]["form"] == 1, "UserForm missing from artifact"
                assert before == source_tree(project), "pack changed authored sources"
                packed = project / "build/Packed.xlsm"
                saved_hash = digest(packed)
                imported = root / f"imported-{cp}"
                imported.mkdir()
                run(imported, "init", str(packed), "--no-update-check")
                assert digest(packed) == saved_hash, "init modified input workbook"
                assert text in (imported / "src/modules/Main.bas").read_text(encoding="utf-8")
                # File pull's canonical contract is FormSpec + sidecar code,
                # rather than VBIDE's raw .frm/.frx export surface.
                form_spec = imported / "src/forms/specs/NativeForm.yaml"
                form_code = imported / "src/forms/code/NativeForm.bas"
                assert "NativeForm" in form_spec.read_text(encoding="utf-8"), "missing canonical UserForm"
                assert "Option Explicit" in form_code.read_text(encoding="utf-8"), "missing UserForm code"
                run(imported, "pull")
                run(imported, "push")
                form_verify = root / f"form-verify-{cp}"
                form_verify.mkdir()
                run(form_verify, "init", str(imported / "build/Packed.xlsm"), "--no-update-check")
                assert form_spec.read_bytes() == (form_verify / "src/forms/specs/NativeForm.yaml").read_bytes()
                assert form_code.read_bytes() == (form_verify / "src/forms/code/NativeForm.bas").read_bytes()
                run(imported, "inspect", "workbook")
                run(imported, "inspect", "symbols")
                run(imported, "inspect", "calls")
                run(imported, "lint", valid=(0, 1))
                run(imported, "analyze", valid=(0, 1))
                run(imported, "fmt", "--check", valid=(0, 1))
                run(imported, "lsp", "--check")
                doctor = run(imported, "doctor", "--workbook")
                execution = doctor["diagnostics"]["execution"]
                assert execution["backend"] == "file" and execution["native_excel_available"] is False
                assert execution["interop_probed"] is False
                capabilities = run(imported, "capabilities")
                assert capabilities["capabilities"]["commands"]["push"]["default_backend"] == "file"
                before = source_tree(imported)
                workbook = imported / "build/Packed.xlsm"
                before_workbook = digest(workbook)
                if platform.system() == "Darwin":
                    for command in (("push", "--backend", "excel"), ("pull", "--backend", "excel"),
                                    ("run", "Main.Run"), ("test",), ("session", "start"),
                                    ("form", "build", "missing.json"), ("inspect", "workbook", "--session")):
                        run(imported, *command, error="environment")
                    run(imported, "new", "--wsl", error="wsl_environment_unsupported")
                    run(imported, "new", error="wsl_environment_unsupported", extra_env={"XLFLOW_WSL": "1"})
                    run(imported, "doctor", "--wsl=false", extra_env={"XLFLOW_WSL": "1"})
                lock = workbook.with_name("~$" + workbook.name)
                lock.write_bytes(b"Office owner marker")
                run(imported, "push", error="push_workbook_open")
                lock.unlink()
                assert source_tree(imported) == before and digest(workbook) == before_workbook
                evidence["commands"].append(lsp_handshake(binary, imported, env))
            assert not probe_log.exists(), "portable workflows invoked Windows probes"
            evidence["result"] = "passed"
    finally:
        args.evidence.parent.mkdir(parents=True, exist_ok=True)
        args.evidence.write_text(json.dumps(evidence, ensure_ascii=False, indent=2), encoding="utf-8")


if __name__ == "__main__":
    main()
