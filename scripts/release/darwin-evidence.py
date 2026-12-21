"""Record and verify native Darwin candidate acceptance, without rebuilding it."""
import argparse
import hashlib
import json
import os
from pathlib import Path
import platform
import re
import struct
import subprocess
import sys
import tarfile
import tempfile


ARCHES = {"arm64": 0x100000C, "x86_64": 0x1000007}
MACHINES = {"arm64": "arm64", "x86_64": "x86_64"}


def require(condition, message):
    if not condition:
        raise ValueError(message)


def digest(data):
    return hashlib.sha256(data).hexdigest()


def file_hash(path):
    return digest(path.read_bytes())


def output(*args):
    return subprocess.check_output(args, text=True).strip()


def source_metadata(source, *, repository=None):
    # Revision traversal treats a shallow boundary as a root. Read the object
    # itself instead; its hash binds the original ordered parents and tree even
    # when parent objects are not available locally. Do not honor replace refs.
    require(isinstance(source, str) and re.fullmatch(r"[0-9a-f]{40}|[0-9a-f]{64}", source),
            "expected source must be a full commit object ID")
    raw = subprocess.check_output(["git", "--no-replace-objects", "cat-file", "commit", source],
                                  cwd=repository)
    algorithm = "sha1" if len(source) == 40 else "sha256"
    actual = hashlib.new(algorithm, b"commit " + str(len(raw)).encode() + b"\0" + raw).hexdigest()
    require(actual == source, "raw commit object does not match expected source")
    header = raw.split(b"\n\n", 1)[0].splitlines()
    trees = [line[5:].decode("ascii") for line in header if line.startswith(b"tree ")]
    parents = [line[7:].decode("ascii") for line in header if line.startswith(b"parent ")]
    require(len(trees) == 1 and all(re.fullmatch(r"[0-9a-f]{" + str(len(source)) + r"}", value)
                                  for value in trees + parents), "invalid commit tree/parent metadata")
    return {"source_commit": source, "source_tree": trees[0], "source_parents": parents}


def inspect_macho(data, arch):
    require(len(data) >= 32, "truncated Mach-O header")
    magic, cpu, _, kind, count, size, _, _ = struct.unpack_from("<8I", data)
    require(magic == 0xFEEDFACF and cpu == ARCHES[arch] and kind == 2,
            f"not a thin {arch} Mach-O executable")
    require(32 + size <= len(data), "truncated load commands")
    position, minimum, signature = 32, None, False
    dependencies = []
    for _ in range(count):
        require(position + 8 <= 32 + size, "truncated load command")
        command, length = struct.unpack_from("<2I", data, position)
        require(length >= 8 and position + length <= 32 + size, "invalid load command size")
        if command == 0x32:  # LC_BUILD_VERSION
            require(length >= 24, "truncated build version")
            target, minimum, _, tools = struct.unpack_from("<4I", data, position + 8)
            require(target == 1 and length >= 24 + tools * 8, "not a macOS build")
        elif command in (0xC, 0x80000018, 0x8000001F, 0x80000023):
            require(length >= 24, "truncated dylib command")
            offset = struct.unpack_from("<I", data, position + 8)[0]
            require(24 <= offset < length, "invalid dylib name offset")
            raw = data[position + offset:position + length]
            require(b"\0" in raw, "unterminated dylib name")
            name = raw.split(b"\0", 1)[0].decode("utf-8")
            require(name.startswith(("/usr/lib/", "/System/Library/")),
                    f"non-system dynamic dependency: {name}")
            dependencies.append(name)
        elif command == 0x1D:  # LC_CODE_SIGNATURE
            require(length == 16, "invalid signature command")
            offset, length_data = struct.unpack_from("<2I", data, position + 8)
            require(length_data > 0 and offset + length_data <= len(data), "missing code signature")
            signature = True
        position += length
    require(position == 32 + size, "load command count/size mismatch")
    require(minimum == 15 << 16, "deployment target must be macOS 15.0.0")
    require(signature and dependencies, "missing signature or system dependencies")
    return {"arch": arch, "minimum_os": "15.0.0", "dependencies": dependencies}


def archive_binary(path):
    with tarfile.open(path, "r:gz") as archive:
        members = [member for member in archive.getmembers() if member.name == "xlflow"]
        require(len(members) == 1 and members[0].isfile(), "archive must contain one regular xlflow")
        return archive.extractfile(members[0]).read()


def write_json(path, value):
    path.write_text(json.dumps(value, indent=2) + "\n", encoding="utf-8")


def record(directory, binary, arch, mode, version):
    require(platform.system() == "Darwin", "Apple SDK build host required")
    if mode == "native":
        require(platform.machine() == MACHINES[arch], "native host architecture mismatch")
    else:
        require(arch == "arm64" and platform.machine() == "x86_64",
                "cross-build requires Intel host and arm64 target")
    inspected = inspect_macho(binary.read_bytes(), arch)
    subprocess.run(["codesign", "--verify", "--strict", str(binary)], check=True)
    signature = subprocess.run(["codesign", "-d", "--verbose=4", str(binary)],
                               capture_output=True, text=True, check=True).stderr
    require("Signature=adhoc" in signature, "ad-hoc integrity signature required")
    archive = directory / f"xlflow_darwin_{arch}.tar.gz"
    require(archive_binary(archive) == binary.read_bytes(), "archive binary changed")
    evidence = {
        "format_version": 1, "mode": mode, "version": version,
        **source_metadata(output("git", "rev-parse", "HEAD")),
        "run_id": os.environ.get("GITHUB_RUN_ID", "local"),
        "run_attempt": os.environ.get("GITHUB_RUN_ATTEMPT", "local"),
        "host": {"system": platform.system(), "machine": platform.machine(),
                 "uname": list(platform.uname()), "image": os.environ.get("ImageVersion", "local")},
        "toolchain": {"go": output("go", "version"), "clang": output("clang", "--version"),
                      "sdk": output("xcrun", "--sdk", "macosx", "--show-sdk-version"),
                      "sdk_path": output("xcrun", "--sdk", "macosx", "--show-sdk-path"),
                      "cgo_enabled": "1"},
        "binary_sha256": file_hash(binary), "archive_sha256": file_hash(archive),
        "macho": inspected, "signature": signature,
    }
    write_json(directory / f"evidence-darwin-{arch}.json", evidence)


def run_logged(command, path):
    with path.open("w", encoding="utf-8") as log:
        process = subprocess.Popen(command, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                                   text=True, encoding="utf-8", errors="replace")
        for line in process.stdout:
            log.write(line)
            print(line, end="", flush=True)
        require(process.wait() == 0, f"command failed: {command}; see {path}")


def verify_reference_boundary(path):
    events = [json.loads(line) for line in path.read_text(encoding="utf-8").splitlines() if line.strip()]
    require(not any(event.get("Action") in ("fail", "skip") for event in events),
            "saved-reference Darwin boundary failed or skipped")
    passed = {event.get("Test") for event in events if event.get("Action") == "pass"}
    test = "TestSavedReferencesDarwinRefusesWritesAndRetainsStdout"
    require({test, test + "/ordinary", test + "/restrictive-ACL"} <= passed,
            "saved-reference Darwin normal/ACL/stdout controls incomplete")


def run_tests(directory, arch):
    require(platform.system() == "Darwin" and platform.machine() == MACHINES[arch],
            "native Darwin test host required")
    evidence_path = directory / f"evidence-darwin-{arch}.json"
    evidence = json.loads(evidence_path.read_text(encoding="utf-8"))
    require(evidence["mode"] == "native", "cross-build cannot satisfy native tests")
    acceptance_path = directory / f"acceptance-darwin-{arch}.json"
    acceptance = {"result": "incomplete", "files": {}}
    write_json(acceptance_path, acceptance)
    run_logged(["go", "test", "-json", "./internal/cli", "-run", "^TestSavedReferencesDarwin",
                "-count=1", "-timeout", "3m"],
               directory / f"saved-reference-boundary-darwin-{arch}.jsonl")
    verify_reference_boundary(directory / f"saved-reference-boundary-darwin-{arch}.jsonl")
    run_logged(["go", "test", "-json", "./...", "-timeout", "20m"],
               directory / f"tests-darwin-{arch}.jsonl")
    run_logged(["go", "vet", "./..."], directory / f"vet-darwin-{arch}.log")
    run_logged([sys.executable, "scripts/test-linux-installer.py", "-v"],
               directory / f"installer-darwin-{arch}.log")
    with tempfile.TemporaryDirectory(prefix="xlflow-native-") as temporary:
        binary = Path(temporary) / "xlflow"
        binary.write_bytes(archive_binary(directory / f"xlflow_darwin_{arch}.tar.gz"))
        binary.chmod(0o755)
        subprocess.run(["codesign", "--verify", "--strict", str(binary)], check=True)
        require(file_hash(binary) == evidence["binary_sha256"], "tested binary hash mismatch")
        run_logged([sys.executable, "scripts/test-portable-workflows.py", str(binary),
                    "--evidence", str(directory / f"workflows-darwin-{arch}.json")],
                   directory / f"workflows-darwin-{arch}.log")
    acceptance["files"] = {name: file_hash(directory / name) for name in required_files(arch)}
    acceptance["result"] = "passed"
    write_json(acceptance_path, acceptance)


def required_files(arch):
    return [f"evidence-darwin-{arch}.json", f"tests-darwin-{arch}.jsonl",
            f"saved-reference-boundary-darwin-{arch}.jsonl",
            f"vet-darwin-{arch}.log", f"installer-darwin-{arch}.log",
            f"workflows-darwin-{arch}.json", f"workflows-darwin-{arch}.log",
            f"dependencies-darwin-{arch}.txt"]


def verify(directory, source, version, run_id, attempt):
    expected_source = source_metadata(source)
    for arch in ARCHES:
        evidence = json.loads((directory / f"evidence-darwin-{arch}.json").read_text(encoding="utf-8"))
        acceptance = json.loads((directory / f"acceptance-darwin-{arch}.json").read_text(encoding="utf-8"))
        require(evidence["format_version"] == 1 and evidence["mode"] == "native", "native evidence required")
        require(evidence["version"] == version, "source/version mismatch")
        require(all(evidence[key] == value for key, value in expected_source.items()),
                "source commit/tree/parents differ from expected commit object")
        require(evidence["run_id"] == run_id and evidence["run_attempt"] == attempt, "run/attempt mismatch")
        require(evidence["host"]["system"] == "Darwin" and
                evidence["host"]["machine"] == MACHINES[arch], "native host mismatch")
        require(evidence["toolchain"]["cgo_enabled"] == "1" and
                evidence["toolchain"]["sdk"] and evidence["toolchain"]["clang"], "Apple CGO toolchain required")
        require("Signature=adhoc" in evidence["signature"], "ad-hoc signature required")
        archive = directory / f"xlflow_darwin_{arch}.tar.gz"
        data = archive_binary(archive)
        require(file_hash(archive) == evidence["archive_sha256"] and
                digest(data) == evidence["binary_sha256"], "archive/binary hash mismatch")
        require(inspect_macho(data, arch) == evidence["macho"], "Mach-O evidence mismatch")
        checksum = (directory / f"checksums-darwin-{arch}.txt").read_text(encoding="utf-8").split()
        require(checksum == [file_hash(archive), archive.name], "checksum manifest mismatch")
        require(acceptance["result"] == "passed" and
                set(acceptance["files"]) == set(required_files(arch)), "acceptance incomplete")
        for name, expected in acceptance["files"].items():
            require(file_hash(directory / name) == expected, f"acceptance file hash mismatch: {name}")
        verify_reference_boundary(directory / f"saved-reference-boundary-darwin-{arch}.jsonl")
        workflows = json.loads((directory / f"workflows-darwin-{arch}.json").read_text(encoding="utf-8"))
        require(workflows["result"] == "passed" and workflows["commands"] and
                workflows["binary_sha256"] == digest(data), "E2E result/hash mismatch")
        require(workflows["uname"][0] == "Darwin" and workflows["uname"][4] == MACHINES[arch], "E2E host mismatch")
        packages = {}
        for line in (directory / f"tests-darwin-{arch}.jsonl").read_text(encoding="utf-8").splitlines():
            try:
                event = json.loads(line)
            except ValueError:
                continue  # Compiler/runtime output can precede go test JSON.
            require(event.get("Action") != "fail", "Go test failure")
            if event.get("Package") and not event.get("Test"):
                packages[event["Package"]] = event.get("Action")
        require(packages and all(value in ("pass", "skip") for value in packages.values()) and
                "pass" in packages.values(), "Go package results incomplete")
    combined = "".join((directory / f"checksums-darwin-{arch}.txt").read_text(encoding="utf-8")
                       for arch in ARCHES)
    (directory / "checksums-darwin.txt").write_text(combined, encoding="utf-8")
    print("Both native Darwin candidates passed; source, host and tested bytes match.")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest="command", required=True)
    record_parser = sub.add_parser("record")
    record_parser.add_argument("directory", type=Path)
    record_parser.add_argument("binary", type=Path)
    record_parser.add_argument("arch", choices=ARCHES)
    record_parser.add_argument("mode", choices=("native", "cross-build"))
    record_parser.add_argument("version")
    tests = sub.add_parser("test")
    tests.add_argument("directory", type=Path)
    tests.add_argument("arch", choices=ARCHES)
    check = sub.add_parser("verify")
    check.add_argument("directory", type=Path)
    check.add_argument("source")
    check.add_argument("version")
    check.add_argument("run_id")
    check.add_argument("attempt")
    args = parser.parse_args()
    if args.command == "record":
        record(args.directory, args.binary, args.arch, args.mode, args.version)
    elif args.command == "test":
        run_tests(args.directory, args.arch)
    else:
        verify(args.directory, args.source, args.version, args.run_id, args.attempt)


if __name__ == "__main__":
    main()
