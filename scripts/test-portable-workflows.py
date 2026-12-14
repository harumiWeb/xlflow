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
import shutil
import subprocess
import tempfile


def digest(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def source_tree(root):
    return {str(p.relative_to(root)): digest(p) for p in sorted((root / "src").rglob("*")) if p.is_file()}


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
                run(project, "pack", "--template", "build/Book.xlsm", "--out", "build/Packed.xlsm")
                assert before == source_tree(project), "pack changed authored sources"
                packed = project / "build/Packed.xlsm"
                saved_hash = digest(packed)
                imported = root / f"imported-{cp}"
                imported.mkdir()
                run(imported, "init", str(packed), "--no-update-check")
                assert digest(packed) == saved_hash, "init modified input workbook"
                assert text in (imported / "src/modules/Main.bas").read_text(encoding="utf-8")
                assert (imported / "src/forms/NativeForm.frm").is_file(), "missing UserForm"
                assert list((imported / "src/forms").glob("*.frx")), "missing UserForm resource"
                run(imported, "pull")
                run(imported, "push")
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
                messages = [
                    {"jsonrpc": "2.0", "id": 1, "method": "initialize", "params": {"processId": None, "rootUri": imported.as_uri(), "capabilities": {}}},
                    {"jsonrpc": "2.0", "method": "initialized", "params": {}},
                    {"jsonrpc": "2.0", "id": 2, "method": "shutdown", "params": None},
                    {"jsonrpc": "2.0", "method": "exit", "params": None},
                ]
                request = b""
                for message in messages:
                    body = json.dumps(message).encode()
                    request += f"Content-Length: {len(body)}\r\n\r\n".encode() + body
                lsp = subprocess.run([str(binary), "lsp", "--stdio"], cwd=imported, env=env,
                                     input=request, capture_output=True, timeout=30)
                assert lsp.returncode == 0 and b'"capabilities"' in lsp.stdout, (lsp.stdout, lsp.stderr)
                evidence["commands"].append({"args": ["lsp", "--stdio"], "exit": lsp.returncode,
                                             "stdout": lsp.stdout.decode(), "stderr": lsp.stderr.decode()})
            assert not probe_log.exists(), "portable workflows invoked Windows probes"
            evidence["result"] = "passed"
    finally:
        args.evidence.parent.mkdir(parents=True, exist_ok=True)
        args.evidence.write_text(json.dumps(evidence, ensure_ascii=False, indent=2), encoding="utf-8")


if __name__ == "__main__":
    main()
