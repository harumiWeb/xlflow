"""Offline safety controls; synthetic archives never count as Homebrew execution."""
import base64
import importlib.util
import io
import json
import os
from pathlib import Path
import struct
import tarfile
import tempfile
import unittest
from unittest import mock

spec = importlib.util.spec_from_file_location("homebrew", Path(__file__).with_name("homebrew.py"))
brew = importlib.util.module_from_spec(spec)
spec.loader.exec_module(brew)
spec = importlib.util.spec_from_file_location("acceptance", Path(__file__).with_name("test_acceptance.py"))
acceptance = importlib.util.module_from_spec(spec)
spec.loader.exec_module(acceptance)


class HomebrewTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.directory = Path(self.temp.name)
        self.source = "a" * 40
        self.context = {"GITHUB_REPOSITORY": brew.REPO, "GITHUB_EVENT_NAME": "push",
                        "GITHUB_REF": "refs/tags/v0.40.0", "GITHUB_SHA": self.source,
                        "GITHUB_RUN_ID": "123", "GITHUB_RUN_ATTEMPT": "2", "ACCEPTED_ATTEMPT": "1"}
        self.release = {"tag_name": "v0.40.0", "draft": False, "prerelease": False,
                        "published_at": "2026-12-16T00:00:00Z",
                        "html_url": f"https://github.com/{brew.REPO}/releases/tag/v0.40.0"}

    def archive(self, target, *, data=None, unsafe=False):
        if data is None:
            data = acceptance.macho(target.removeprefix("darwin_")) if target.startswith("darwin_") else (
                b"\x7fELF\x02\x01" + b"\0" * 12 + struct.pack("<H", 62) + b"\0" * 44 + b"GLIBC_2.39\0")
        path = self.directory / f"xlflow_{target}.tar.gz"
        with tarfile.open(path, "w:gz") as archive:
            for name, content in (("xlflow", data), ("README.md", b"readme"), ("LICENSE", b"MIT")):
                member = tarfile.TarInfo(name)
                member.size, member.mode = len(content), 0o755
                archive.addfile(member, io.BytesIO(content))
            if unsafe:
                member = tarfile.TarInfo("../escape")
                member.type = tarfile.SYMTYPE
                member.linkname = "/etc/passwd"
                archive.addfile(member)
        return path

    def fixture(self):
        manifests = {"darwin": [], "linux": []}
        for target in brew.PLATFORMS:
            path = self.archive(target)
            manifests[target.split("_")[0]].append(f"{brew.sha(path)}  {path.name}\n")
        for system, lines in manifests.items():
            (self.directory / f"checksums-{system}.txt").write_text("".join(lines), encoding="utf-8")

    def test_candidate_and_public_are_distinct_and_have_all_supported_arches(self):
        self.fixture()
        hashes = brew.verify_archives(self.directory)
        candidate = brew.formula("v0.40.0", hashes, directory=self.directory)
        public = brew.formula("v0.40.0", hashes)
        self.assertIn("file:///", candidate)
        self.assertNotIn("file:///", public)
        self.assertIn('  version "0.40.0"', candidate)
        self.assertNotIn('  version "', public)
        self.assertEqual(public.count("sha256 "), 3)
        self.assertNotIn("linux_arm64", public)
        self.assertIn("depends_on macos: :sequoia", public)
        self.assertIn("glibc 2.39", public)
        self.assertIn('Utils.safe_popen_read("/usr/bin/getconf", "GNU_LIBC_VERSION")', public)

    def test_missing_duplicate_malformed_or_tampered_checksums(self):
        self.fixture()
        manifest = self.directory / "checksums-darwin.txt"
        original = manifest.read_text()
        for text in ("", original + original, "xyz", original.replace(original[:64], "0" * 64)):
            manifest.write_text(text)
            with self.subTest(text=text[:50]), self.assertRaises(ValueError):
                brew.verify_archives(self.directory)
        manifest.write_text(original)
        archive = self.directory / "xlflow_linux_x86_64.tar.gz"
        archive.write_bytes(archive.read_bytes() + b"tampered")
        with self.assertRaises(ValueError):
            brew.verify_archives(self.directory)

    def test_architecture_glibc_and_archive_path_controls(self):
        for target, options in (("darwin_arm64", {"data": acceptance.macho("x86_64")}),
                                ("linux_x86_64", {"data": b"not ELF"}),
                                ("linux_x86_64", {"unsafe": True}),
                                ("darwin_arm64", {"unsafe": True})):
            with self.subTest(target=target, options=options), self.assertRaises(ValueError):
                brew.inspect_archive(self.archive(target, **options), target)
        elf = b"\x7fELF\x02\x01" + b"\0" * 12 + struct.pack("<H", 62) + b"\0" * 44
        for suffix in (b"GLIBC_2.40", b"musl"):
            with self.assertRaises(ValueError):
                brew.inspect_archive(self.archive("linux_x86_64", data=elf + suffix), "linux_x86_64")

    def test_stable_version_floor_prerelease_and_downgrade_controls(self):
        for tag in ("v0.39.1", "v0.40.0-rc1", "0.40.0", "v00.40.0", "v0.40.0\n"):
            with self.subTest(tag=tag), self.assertRaises(ValueError):
                brew.version(tag)
        old = brew.formula("v0.40.0", dict.fromkeys(brew.PLATFORMS, "a" * 64))
        self.assertFalse(brew.compare_version(old, "v0.40.0", old))
        self.assertTrue(brew.compare_version(old, "v0.41.0", "new"))
        for tag, desired in (("v0.40.0", "changed"), ("v0.40.0", old + "tampered")):
            with self.assertRaises(ValueError):
                brew.compare_version(old, tag, desired)
        with self.assertRaises(ValueError):
            brew.compare_version(brew.formula("v0.41.0", dict.fromkeys(brew.PLATFORMS, "a" * 64)), "v0.40.0", old)

    def test_public_formula_version_roundtrip_legacy_and_same_version_safety(self):
        hashes = dict.fromkeys(brew.PLATFORMS, "a" * 64)
        old = brew.formula("v0.40.1", hashes)
        self.assertEqual(brew.published_formula_version(old), (0, 40, 1))
        self.assertFalse(brew.compare_version(old, "v0.40.1", brew.formula("v0.40.1", hashes)))
        legacy = old.replace('  license "MIT"', '  version "0.40.1"\n  license "MIT"')
        self.assertEqual(brew.published_formula_version(legacy), (0, 40, 1))
        self.assertFalse(brew.compare_version(legacy, "v0.40.1", legacy))
        for modified in (old.replace("a" * 64, "b" * 64), legacy):
            with self.subTest(modified=modified[:100]), self.assertRaises(ValueError):
                brew.compare_version(old, "v0.40.1", modified)
        self.assertTrue(brew.compare_version(old, "v0.40.2", brew.formula("v0.40.2", hashes)))
        newer = brew.formula("v0.40.10", hashes)
        with self.assertRaisesRegex(ValueError, "downgrade"):
            brew.compare_version(newer, "v0.40.9", old)

    def test_existing_formula_version_rejects_unknown_incomplete_or_conflicting_urls(self):
        public = brew.formula("v0.40.1", dict.fromkeys(brew.PLATFORMS, "a" * 64))
        invalid = [
            '  version "0.40.1"\n',
            brew.formula("v0.40.1", dict.fromkeys(brew.PLATFORMS, "a" * 64), directory=self.directory),
            brew.formula("v0.40.1", {"darwin_arm64": "a" * 64}),
            public.replace("harumiWeb/xlflow/releases", "other/xlflow/releases"),
            public.replace("https://github.com/", "https://github.com.evil/"),
            public.replace("/v0.40.1/", "/v0.40.2/", 1),
            public.replace("xlflow_darwin_arm64.tar.gz", "xlflow_darwin_x86_64.tar.gz"),
            public.replace('/v0.40.1/', '/v0.40.1-rc1/'),
            public.replace('/v0.40.1/', '/v00.40.1/'),
            public.replace('/v0.40.1/', '/latest/'),
            public.replace('.tar.gz"', '.tar.gz?download=1"'),
            public.replace('  license "MIT"', '  version "0.40.2"\n  license "MIT"'),
            public.replace('  license "MIT"', '  version "0.40.1"\n  version "0.40.1"\n  license "MIT"'),
        ]
        for text in invalid:
            with self.subTest(text=text[:100]), self.assertRaises(ValueError):
                brew.compare_version(text, "v0.40.2", public)

    def test_context_and_release_controls(self):
        brew.validate_context("v0.40.0", self.source, self.context)
        for key, value in (("GITHUB_REPOSITORY", "fork/xlflow"), ("GITHUB_EVENT_NAME", "workflow_dispatch"),
                           ("GITHUB_REF", "refs/heads/main"), ("GITHUB_SHA", "b" * 40)):
            with self.subTest(key=key), self.assertRaises(ValueError):
                brew.validate_context("v0.40.0", self.source, self.context | {key: value})
        brew.validate_release(self.release, "v0.40.0")
        for key, value in (("draft", True), ("prerelease", True), ("tag_name", "v0.41.0"),
                           ("published_at", None), ("html_url", "https://github.com/fork/xlflow")):
            with self.subTest(key=key), self.assertRaises(ValueError):
                brew.validate_release(self.release | {key: value}, "v0.40.0")

    def test_public_mismatch_never_proposes(self):
        self.fixture()
        assets = [{"name": path.name, "state": "uploaded",
                   "browser_download_url": f"https://github.com/{brew.REPO}/releases/download/v0.40.0/{path.name}"}
                  for path in self.directory.iterdir()]
        for assets_value in ([], assets):
            with mock.patch.dict(os.environ, self.context, clear=True), \
                    mock.patch.object(brew, "tag_commit", return_value=self.source), \
                    mock.patch.object(brew, "gh", return_value=self.release | {"assets": assets_value}), \
                    mock.patch.object(brew.darwin, "verify"), \
                    mock.patch.object(brew, "propose") as propose, \
                    mock.patch.object(brew.subprocess, "run") as run:
                def download(command, **kwargs):
                    (Path(command[-1]) / command[-3]).write_bytes(b"wrong public bytes")
                run.side_effect = download
                with self.assertRaises(ValueError):
                    brew.publish(self.directory, "v0.40.0", self.source)
                propose.assert_not_called()

    def test_publish_workflow_dependency_and_narrow_token(self):
        workflow = Path(".github/workflows/release.yml").read_text()
        job = workflow.split("  publish-homebrew:\n", 1)[1]
        self.assertIn("needs: publish", job)
        self.assertIn("contents: read", job)
        self.assertIn("release-verified-${{ github.sha }}-${{ needs.publish.outputs.accepted_attempt }}", job)
        self.assertIn("secrets.HOMEBREW_TAP_GITHUB_TOKEN", job)
        self.assertNotIn("contents: write", job)

    def test_public_success_uses_original_accepted_attempt(self):
        self.fixture()
        assets = [{"name": path.name, "state": "uploaded",
                   "browser_download_url": f"https://github.com/{brew.REPO}/releases/download/v0.40.0/{path.name}"}
                  for path in self.directory.iterdir()]
        with mock.patch.dict(os.environ, self.context, clear=True), \
                mock.patch.object(brew, "tag_commit", return_value=self.source), \
                mock.patch.object(brew, "gh", return_value=self.release | {"assets": assets}), \
                mock.patch.object(brew.darwin, "verify") as verify, \
                mock.patch.object(brew, "propose") as propose, \
                mock.patch.object(brew.subprocess, "run") as run:
            def download(command, **kwargs):
                name = command[-3]
                (Path(command[-1]) / name).write_bytes((self.directory / name).read_bytes())
            run.side_effect = download
            brew.publish(self.directory, "v0.40.0", self.source)
            verify.assert_called_once_with(self.directory, self.source, "v0.40.0", "123", "1")
            proposed = propose.call_args.args[1]
            self.assertNotIn("file://", proposed)
            self.assertEqual(proposed.count("releases/download/v0.40.0/"), 3)

    def test_missing_auth_and_commit_mismatch_have_no_writes(self):
        with mock.patch.dict(os.environ, {}, clear=True), mock.patch.object(brew, "gh") as api:
            with self.assertRaisesRegex(ValueError, "configure HOMEBREW"):
                brew.propose("v0.40.0", "formula")
            api.assert_not_called()
        with mock.patch.dict(os.environ, self.context, clear=True), \
                mock.patch.object(brew, "tag_commit", return_value="b" * 40), \
                mock.patch.object(brew, "gh") as api, mock.patch.object(brew, "propose") as propose:
            with self.assertRaisesRegex(ValueError, "remote tag/source mismatch"):
                brew.publish(self.directory, "v0.40.0", self.source)
            api.assert_not_called()
            propose.assert_not_called()

    def test_existing_version_and_update_branch_are_idempotent(self):
        desired = brew.formula("v0.40.0", dict.fromkeys(brew.PLATFORMS, "a" * 64))
        content = {"content": base64.b64encode(desired.encode()).decode(), "sha": "blob"}
        for already_main in (True, False):
            with mock.patch.dict(os.environ, {"HOMEBREW_TAP_GITHUB_TOKEN": "fixture-only"}), \
                    mock.patch.object(brew, "gh") as api:
                tree = {"tree": [{"path": "Formula/xlflow.rb"}] if already_main else [], "sha": "tree"}
                api.side_effect = ([tree, tree, content] if already_main else [tree, tree,
                    [{"state": "open", "html_url": "https://github.com/harumiWeb/homebrew-xlflow/pull/1"}],
                    [{"ref": "refs/heads/xlflow-v0.40.0"}], content])
                brew.propose("v0.40.0", desired)
                self.assertTrue(all(call.kwargs.get("payload") is None for call in api.call_args_list))

    def test_annotated_tag_peeling(self):
        with mock.patch.object(brew, "gh") as api:
            api.side_effect = [{"object": {"type": "tag", "sha": "b" * 40}},
                               {"object": {"type": "commit", "sha": self.source}}]
            self.assertEqual(brew.tag_commit("v0.40.0"), self.source)
        with mock.patch.object(brew, "gh", return_value={"object": {"type": "tree", "sha": self.source}}):
            with self.assertRaises(ValueError):
                brew.tag_commit("v0.40.0")

    def test_candidate_trust_is_formula_only_and_failure_stops_install(self):
        self.fixture()
        tap_path = self.directory / "tap"
        (tap_path / "Formula").mkdir(parents=True)
        installed = self.directory / "prefix/bin/xlflow"
        installed.parent.mkdir(parents=True)
        installed.write_bytes(brew.inspect_archive(self.directory / "xlflow_linux_x86_64.tar.gz", "linux_x86_64"))
        for fail_trust in (False, True):
            with mock.patch.object(brew.subprocess, "check_output", side_effect=[str(tap_path), str(installed.parent.parent)]), \
                    mock.patch.object(brew.subprocess, "run") as run:
                def execute(command, **kwargs):
                    if fail_trust and command[:2] == ["brew", "trust"]:
                        raise brew.subprocess.CalledProcessError(1, command)
                run.side_effect = execute
                if fail_trust:
                    with self.assertRaises(brew.subprocess.CalledProcessError):
                        brew.smoke(self.directory, "linux_x86_64", "v0.40.0")
                else:
                    brew.smoke(self.directory, "linux_x86_64", "v0.40.0")
                commands = [call.args[0] for call in run.call_args_list]
                trust = ["brew", "trust", "--formula", "harumiweb/xlflow-candidate/xlflow"]
                self.assertIn(trust, commands)
                self.assertEqual([command for command in commands if command[:2] == ["brew", "trust"]], [trust])
                installs = [command for command in commands if command[:2] == ["brew", "install"]]
                if fail_trust:
                    self.assertFalse(installs)
                else:
                    self.assertLess(commands.index(trust), commands.index(installs[0]))


if __name__ == "__main__":
    unittest.main()
