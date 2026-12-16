"""Offline acceptance controls; synthetic Mach-O bytes never count as Mac execution."""
import importlib.util
import io
import json
from pathlib import Path
import struct
import tarfile
import tempfile
import unittest
from unittest import mock


def load(name):
    spec = importlib.util.spec_from_file_location(name, Path(__file__).with_name(name + ".py"))
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


evidence = load("darwin-evidence")
gate = load("check-gate")


def macho(arch, minimum=15 << 16, dependency="/usr/lib/libSystem.B.dylib"):
    name = dependency.encode() + b"\0"
    length = (24 + len(name) + 7) // 8 * 8
    build = struct.pack("<6I", 0x32, 24, 1, minimum, 0, 0)
    dylib = struct.pack("<6I", 0xC, length, 24, 0, 0, 0) + name
    dylib += b"\0" * (length - len(dylib))
    size = len(build) + len(dylib) + 16
    signature = struct.pack("<4I", 0x1D, 16, 32 + size, 4)
    return struct.pack("<8I", 0xFEEDFACF, evidence.ARCHES[arch], 0, 2, 3, size, 0, 0) + build + dylib + signature + b"sign"


def fixture(directory):
    for arch in evidence.ARCHES:
        data = macho(arch)
        archive = directory / f"xlflow_darwin_{arch}.tar.gz"
        with tarfile.open(archive, "w:gz") as target:
            member = tarfile.TarInfo("xlflow")
            member.size = len(data)
            target.addfile(member, io.BytesIO(data))
        value = {
            "format_version": 1, "mode": "native", "source_commit": "a" * 40,
            "source_tree": "b" * 40, "source_parents": ["c" * 40], "version": "v0.0.1",
            "run_id": "123", "run_attempt": "1", "host": {"system": "Darwin", "machine": arch},
            "toolchain": {"cgo_enabled": "1", "sdk": "15", "clang": "Apple clang"},
            "signature": "Signature=adhoc", "archive_sha256": evidence.file_hash(archive),
            "binary_sha256": evidence.digest(data), "macho": evidence.inspect_macho(data, arch),
        }
        evidence.write_json(directory / f"evidence-darwin-{arch}.json", value)
        (directory / f"checksums-darwin-{arch}.txt").write_text(
            f"{evidence.file_hash(archive)}  {archive.name}\n", encoding="utf-8")
        (directory / f"tests-darwin-{arch}.jsonl").write_text(
            json.dumps({"Action": "pass", "Package": "xlflow/example"}) + "\n", encoding="utf-8")
        for name in ("vet", "installer", "workflows"):
            (directory / f"{name}-darwin-{arch}.log").write_text("success\n", encoding="utf-8")
        (directory / f"dependencies-darwin-{arch}.txt").write_text("system dylibs\n", encoding="utf-8")
        evidence.write_json(directory / f"workflows-darwin-{arch}.json", {
            "result": "passed", "commands": [{"args": ["new"], "exit": 0}],
            "binary_sha256": evidence.digest(data), "uname": ["Darwin", "host", "", "", arch, ""],
        })
        seal(directory, arch)


def seal(directory, arch):
    evidence.write_json(directory / f"acceptance-darwin-{arch}.json", {
        "result": "passed", "files": {name: evidence.file_hash(directory / name)
                                      for name in evidence.required_files(arch)},
    })


class GateTests(unittest.TestCase):
    def test_only_all_success_is_accepted(self):
        gate.check({"intel": {"result": "success"}, "arm": {"result": "success"}}, ["intel", "arm"])
        for result in ("failure", "cancelled", "skipped", "neutral", "", None, "unknown"):
            with self.subTest(result=result), self.assertRaises(ValueError):
                gate.check({"intel": {"result": "success"}, "arm": {"result": result}}, ["intel", "arm"])

    def test_missing_unexpected_or_missing_result(self):
        for needs in ({}, {"intel": {}}, {"intel": {"result": "success"}, "extra": {"result": "success"}}):
            with self.subTest(needs=needs), self.assertRaises(ValueError):
                gate.check(needs, ["intel"])


class EvidenceTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.directory = Path(self.temp.name)
        fixture(self.directory)

    def verify(self):
        evidence.verify(self.directory, "a" * 40, "v0.0.1", "123", "1")

    def change_json(self, name, change):
        path = self.directory / name
        value = json.loads(path.read_text(encoding="utf-8"))
        change(value)
        evidence.write_json(path, value)

    def test_complete_pair_and_combined_checksums(self):
        self.verify()
        self.assertEqual(len((self.directory / "checksums-darwin.txt").read_text().splitlines()), 2)

    def test_reject_source_arch_mode_run_signature_or_toolchain_mismatch(self):
        path = "evidence-darwin-arm64.json"
        original = (self.directory / path).read_bytes()
        changes = [
            lambda v: v.update(source_commit="old-head"),
            lambda v: v.update(source_tree="different-tree"),
            lambda v: v.update(source_parents=[]),
            lambda v: v.update(mode="cross-build"),
            lambda v: v.update(version="old-version"),
            lambda v: v.update(run_id="other-run"),
            lambda v: v.update(run_attempt="0"),
            lambda v: v["host"].update(machine="x86_64"),
            lambda v: v["host"].update(system="Linux"),
            lambda v: v.update(signature="unsigned"),
            lambda v: v["toolchain"].update(cgo_enabled="0"),
        ]
        for change in changes:
            with self.subTest(change=change):
                (self.directory / path).write_bytes(original)
                self.change_json(path, change)
                seal(self.directory, "arm64")
                with self.assertRaises(ValueError):
                    self.verify()

    def test_missing_arch_or_log_never_accepts(self):
        for name in ("xlflow_darwin_arm64.tar.gz", "acceptance-darwin-arm64.json", "installer-darwin-arm64.log"):
            with self.subTest(name=name):
                path = self.directory / name
                original = path.read_bytes()
                path.unlink()
                with self.assertRaises((ValueError, FileNotFoundError)):
                    self.verify()
                path.write_bytes(original)

    def test_archive_or_evidence_tamper(self):
        for name in ("xlflow_darwin_arm64.tar.gz", "workflows-darwin-arm64.json", "tests-darwin-arm64.jsonl"):
            with self.subTest(name=name):
                path = self.directory / name
                original = path.read_bytes()
                path.write_bytes(original + b"tampered")
                with self.assertRaises(ValueError):
                    self.verify()
                path.write_bytes(original)

    def test_failed_incomplete_or_wrong_binary_e2e(self):
        path = "workflows-darwin-arm64.json"
        original = (self.directory / path).read_bytes()
        for change in (lambda v: v.update(result="failed"), lambda v: v.update(commands=[]),
                       lambda v: v.update(binary_sha256="wrong"),
                       lambda v: v.update(uname=["Darwin", "host", "", "", "x86_64", ""])):
            with self.subTest(change=change):
                (self.directory / path).write_bytes(original)
                self.change_json(path, change)
                seal(self.directory, "arm64")
                with self.assertRaises(ValueError):
                    self.verify()

    def test_failed_or_nonterminal_go_package_result(self):
        path = self.directory / "tests-darwin-arm64.jsonl"
        for action in ("fail", "start", "output", "skip", ""):
            with self.subTest(action=action):
                path.write_text(json.dumps({"Action": action, "Package": "xlflow/example"}), encoding="utf-8")
                seal(self.directory, "arm64")
                with self.assertRaises(ValueError):
                    self.verify()

    def test_incomplete_acceptance(self):
        self.change_json("acceptance-darwin-arm64.json", lambda v: v.update(result="incomplete"))
        with self.assertRaises(ValueError):
            self.verify()

    def test_host_guard_and_command_failure(self):
        with mock.patch.object(evidence.platform, "system", return_value="Linux"):
            with self.assertRaises(ValueError):
                evidence.run_tests(self.directory, "arm64")
        with mock.patch.object(evidence.subprocess, "Popen") as popen:
            popen.return_value.stdout = ["test failure\n"]
            popen.return_value.wait.return_value = 1
            with self.assertRaises(ValueError):
                evidence.run_logged(["fake-test"], self.directory / "failure.log")


class MachOTests(unittest.TestCase):
    def test_arch_minimum_dependency_and_truncation(self):
        for arch in evidence.ARCHES:
            self.assertEqual(evidence.inspect_macho(macho(arch), arch)["minimum_os"], "15.0.0")
        for data in (macho("x86_64"), macho("arm64", minimum=14 << 16),
                     macho("arm64", dependency="/opt/homebrew/lib/test.dylib"), b"not Mach-O",
                     macho("arm64")[:-8]):
            with self.subTest(data=data[:20]), self.assertRaises(ValueError):
                evidence.inspect_macho(data, "arm64")


if __name__ == "__main__":
    unittest.main()
