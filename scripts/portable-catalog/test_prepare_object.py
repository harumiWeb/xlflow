"""Offline object-authoring regressions; no public checkout or network needed."""
import copy
import json
from pathlib import Path
import shutil
import subprocess
import tempfile
import unittest
from unittest.mock import patch

import prepare_object as author

catalog = author.catalog
NAMES = ["Name", "Left", "Top", "Width", "Height", "Rotation", "AlternativeText", "Title"]
GROUPS = ["Single:Left,Top,Width,Height,Rotation", "String:Name,AlternativeText,Title"]


class ObjectPreparation(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.bundle = self.root / "bundle"
        self.bundle.mkdir()
        shutil.copytree(catalog.ROOT / "inputs", self.bundle / "inputs")
        lock, _ = catalog.load_lock(catalog.ROOT)
        self.lock = copy.deepcopy(lock)
        self.lock["inputs"] = [i for i in lock["inputs"] if not i.get("source_path", "").startswith("api/Excel.Shape.")]
        self.sources = {"api/Excel.Shape." + n + ".md": (catalog.ROOT / "inputs" / ("Excel.Shape." + n + ".txt")).read_bytes() for n in NAMES}
        # Synthetic upstream fixtures use the already licensed selected bytes.
        for notice in self.lock["licenses"]:
            body = (self.bundle / notice["path"]).read_bytes()
            self.sources[notice["source_path"]] = body
            notice["source_sha256"] = catalog.sha(body)
        self.write_lock()
        (self.bundle / catalog.DATA_NAME).write_bytes(b"prior output")
        (self.bundle / catalog.PROVENANCE_NAME).write_bytes(b"prior provenance")
        self.stage = self.root / "stage"

    def write_lock(self):
        (self.bundle / "sources.lock.json").write_bytes(catalog.encode(self.lock))

    def snapshot(self):
        return {str(p.relative_to(self.bundle)): p.read_bytes() for p in self.bundle.rglob("*") if p.is_file()}

    def prepare(self):
        with patch.object(author, "source_bytes", side_effect=lambda root, revision, path: self.sources[path]):
            return author.prepare(self.bundle, self.root / "upstream", "Excel.Shape", GROUPS, self.stage)

    def apply(self):
        with patch.object(author, "source_bytes", side_effect=lambda root, revision, path: self.sources[path]):
            return author.apply(self.bundle, self.stage, self.root / "upstream")

    def test_batch_stage_repeat_apply_preserves_existing(self):
        before = self.snapshot()
        self.assertEqual(self.prepare(), 8)
        self.assertEqual(self.snapshot(), before)
        staged = (self.stage / "sources.lock.json").read_bytes()
        self.assertEqual(self.prepare(), 8)
        self.assertEqual((self.stage / "sources.lock.json").read_bytes(), staged)
        self.assertEqual(self.apply(), 8)
        self.assertEqual(self.apply(), 0)
        self.assertEqual((self.bundle / catalog.DATA_NAME).read_bytes(), b"prior output")
        self.assertEqual((self.bundle / catalog.PROVENANCE_NAME).read_bytes(), b"prior provenance")
        applied, _ = catalog.load_lock(self.bundle)
        self.assertEqual(applied["inputs"][:len(self.lock["inputs"])], self.lock["inputs"])
        types = json.loads(catalog.generate(self.bundle)[catalog.DATA_NAME])["types"]
        shape = next(t for t in types if t["name"] == "Excel.Shape")
        self.assertEqual(len(shape["properties"]), 8)
        self.assertTrue(all(not m.get("read_only") and not m.get("parameters") for m in shape["properties"]))

    def test_missing_type_and_conflicting_type_do_not_publish(self):
        for replacement in (b"**UnknownType**", b"**Variant**"):
            with self.subTest(replacement=replacement):
                original = self.sources["api/Excel.Shape.Left.md"]
                self.sources["api/Excel.Shape.Left.md"] = original.replace(b"**Single**", replacement)
                before = self.snapshot()
                with self.assertRaises(catalog.InvalidInput):
                    self.prepare()
                self.assertFalse(self.stage.exists())
                self.assertEqual(self.snapshot(), before)
                self.sources["api/Excel.Shape.Left.md"] = original

    def test_apply_checks_raw_digest_and_selected_bytes_before_writes(self):
        self.prepare()
        original, _ = catalog.load_lock(self.stage)
        path = "inputs/Excel.Shape.Left.txt"
        body = (self.stage / path).read_bytes()
        before = self.snapshot()
        for mode in ("digest", "selected"):
            with self.subTest(mode=mode):
                staged = copy.deepcopy(original)
                item = next(i for i in staged["inputs"] if i["path"] == path)
                (self.stage / path).write_bytes(body)
                if mode == "digest":
                    item["source_sha256"] = "0" * 64
                else:
                    (self.stage / path).write_bytes(body + b"\n")
                    item["sha256"] = catalog.sha(body + b"\n")
                (self.stage / "sources.lock.json").write_bytes(catalog.encode(staged))
                catalog.generate(self.stage)
                stage_before = {str(p.relative_to(self.stage)): p.read_bytes() for p in self.stage.rglob("*") if p.is_file()}
                with self.assertRaisesRegex(catalog.InvalidInput, "digest|selected source"):
                    self.apply()
                self.assertEqual(self.snapshot(), before)
                self.assertEqual({str(p.relative_to(self.stage)): p.read_bytes() for p in self.stage.rglob("*") if p.is_file()}, stage_before)

    def test_apply_cli_requires_upstream(self):
        before = self.snapshot()
        with patch("sys.argv", ["prepare_object.py", "--apply", "--stage", str(self.stage)]):
            with self.assertRaises(SystemExit) as error:
                author.main()
        self.assertEqual(error.exception.code, 2)
        self.assertEqual(self.snapshot(), before)

    def test_apply_real_local_source_and_missing_blob_preservation(self):
        repo = self.root / "pinned-source"
        repo.mkdir()
        def git(*args):
            return subprocess.check_output(["git", "-C", str(repo), *args], env=author.local_git_environment(), stderr=subprocess.PIPE).decode().strip()
        git("init")
        for path, raw in self.sources.items():
            target = repo / path
            target.parent.mkdir(parents=True, exist_ok=True)
            target.write_bytes(raw)
        git("add", ".")
        git("-c", "user.name=Fixture", "-c", "user.email=fixture@example.invalid", "commit", "-m", "public selected-source fixture")
        revision = git("rev-parse", "HEAD")
        self.lock["revision"] = revision
        self.write_lock()
        # Pin this synthetic local repository for the test; production keeps
        # its immutable public revision. No source_bytes mocking in this case.
        with patch.object(catalog, "REVISION", revision):
            self.assertEqual(author.prepare(self.bundle, repo, "Excel.Shape", GROUPS, self.stage), 8)
            before = self.snapshot()
            stage_before = {str(p.relative_to(self.stage)): p.read_bytes() for p in self.stage.rglob("*") if p.is_file()}
            with self.assertRaises(subprocess.CalledProcessError):
                author.apply(self.bundle, self.stage, self.root / "missing-upstream")
            (repo / "extra.txt").write_bytes(b"different revision")
            git("add", "extra.txt")
            git("-c", "user.name=Fixture", "-c", "user.email=fixture@example.invalid", "commit", "-m", "different revision")
            with self.assertRaisesRegex(catalog.InvalidInput, "revision"):
                author.apply(self.bundle, self.stage, repo)
            git("update-ref", "HEAD", revision)
            blob = git("rev-parse", revision + ":api/Excel.Shape.Left.md")
            object_path = repo / ".git/objects" / blob[:2] / blob[2:]
            compressed_blob = object_path.read_bytes()
            object_path.chmod(0o600)
            object_path.unlink()
            git("config", "remote.origin.url", "https://example.invalid/no-network")
            git("config", "remote.origin.promisor", "true")
            git("config", "remote.origin.partialclonefilter", "blob:none")
            with patch.dict("os.environ", {"GIT_TRACE": "1", "GIT_ALLOW_PROTOCOL": "https"}):
                with self.assertRaises(subprocess.CalledProcessError) as error:
                    author.apply(self.bundle, self.stage, repo)
            self.assertNotEqual(error.exception.returncode, 0)
            self.assertNotRegex(error.exception.stderr.decode(errors="replace"), r"git[ -]remote-")
            self.assertFalse(object_path.exists())
            self.assertEqual(self.snapshot(), before)
            self.assertEqual({str(p.relative_to(self.stage)): p.read_bytes() for p in self.stage.rglob("*") if p.is_file()}, stage_before)
            object_path.write_bytes(compressed_blob)
            self.assertEqual(author.apply(self.bundle, self.stage, repo), 8)
            self.assertEqual(author.apply(self.bundle, self.stage, repo), 0)

    def test_apply_rejects_existing_record_changes_and_input_collision(self):
        self.prepare()
        before = self.snapshot()
        staged, _ = catalog.load_lock(self.stage)
        staged["inputs"][0]["reason"] = "unrelated change"
        (self.stage / "sources.lock.json").write_bytes(catalog.encode(staged))
        with self.assertRaises(catalog.InvalidInput):
            self.apply()
        self.assertEqual(self.snapshot(), before)

    def test_revision_mismatch_never_reads_source(self):
        with patch.object(subprocess, "check_output", return_value=b"wrong-revision\n") as git:
            with self.assertRaisesRegex(catalog.InvalidInput, "revision"):
                author.source_bytes(self.root, catalog.REVISION, "api/Excel.Shape.Name.md")
            self.assertEqual(git.call_count, 1)
            self.assertEqual(git.call_args.kwargs["env"]["GIT_NO_LAZY_FETCH"], "1")

    def test_apply_rejects_input_collision_without_changes(self):
        self.prepare()
        (self.bundle / "inputs/Excel.Shape.Left.txt").write_bytes(b"different pre-existing file")
        before = self.snapshot()
        with self.assertRaisesRegex(catalog.InvalidInput, "different bytes"):
            self.apply()
        self.assertEqual(self.snapshot(), before)

    def test_indexed_property_is_not_silently_simplified(self):
        self.sources["api/Excel.Shape.Left.md"] = self.sources["api/Excel.Shape.Left.md"].replace(b"_expression_.**Left**", b"_expression_.**Left** (_Index_)")
        with self.assertRaisesRegex(catalog.InvalidInput, "syntax"):
            self.prepare()
        self.assertFalse(self.stage.exists())

    def test_all_explicit_type_statements_must_agree(self):
        self.sources["api/Excel.Shape.Left.md"] += b"\n## Return value\n\n**String**\n"
        before = self.snapshot()
        with self.assertRaises(catalog.InvalidInput):
            self.prepare()
        self.assertFalse(self.stage.exists())
        self.assertEqual(before, self.snapshot())

    def contradict(self, body, mode):
        variants = {"type-newline": b"Returns or sets\n**String** values.",
                    "rw-newline": b"Read/write\n**String**.",
                    "type-underscore": b"Returns or sets __String__ values."}
        if mode in variants:
            return body.replace(b"## Syntax", variants[mode] + b"\n\n## Syntax") + b"\n## Return value\n\n**Single**\n"
        if mode in ("no-article", "the-article"):
            article = b"" if mode == "no-article" else b"the "
            return body.replace(b"## Syntax", b"Returns or sets " + article + b"**String** values.\n\n## Syntax")
        if mode == "access":
            return body.replace(b"## Syntax", b"Write-only.\n\n## Syntax")
        return body.replace(b"_expression_.**Left**", b"_expression_.**Left**\n\n_expression_.**Left** (_Index_)")

    def test_contradictions_prepare_preserves_existing_stage_and_bundle(self):
        self.prepare()
        original = self.sources["api/Excel.Shape.Left.md"]
        stage_before = {str(p.relative_to(self.stage)): p.read_bytes() for p in self.stage.rglob("*") if p.is_file()}
        before = self.snapshot()
        for mode in ("access", "syntax", "no-article", "the-article", "type-newline", "rw-newline", "type-underscore"):
            with self.subTest(mode=mode):
                self.sources["api/Excel.Shape.Left.md"] = self.contradict(original, mode)
                with self.assertRaisesRegex(catalog.InvalidInput, "access|syntax"):
                    self.prepare()
                self.assertEqual(self.snapshot(), before)
                self.assertEqual({str(p.relative_to(self.stage)): p.read_bytes() for p in self.stage.rglob("*") if p.is_file()}, stage_before)

    def test_contradictions_prepare_never_creates_stage(self):
        original = self.sources["api/Excel.Shape.Left.md"]
        before = self.snapshot()
        for mode in ("access", "syntax", "no-article", "the-article", "type-newline", "rw-newline", "type-underscore"):
            with self.subTest(mode=mode):
                self.sources["api/Excel.Shape.Left.md"] = self.contradict(original, mode)
                with self.assertRaisesRegex(catalog.InvalidInput, "access|syntax"):
                    self.prepare()
                self.assertFalse(self.stage.exists())
                self.assertEqual(self.snapshot(), before)

    def test_contradictions_apply_preserves_stage_and_bundle(self):
        self.prepare()
        original, _ = catalog.load_lock(self.stage)
        path = "inputs/Excel.Shape.Left.txt"
        original_body = (self.stage / path).read_bytes()
        # This source is not in the destination lock: remove the copied orphan
        # so an unrelated file collision cannot mask the property-facts check.
        (self.bundle / path).unlink()
        before = self.snapshot()
        for mode in ("access", "syntax", "no-article", "the-article", "type-newline", "rw-newline", "type-underscore"):
            with self.subTest(mode=mode):
                shutil.rmtree(self.bundle)
                self.bundle.mkdir()
                for old_path, old_body in before.items():
                    target = self.bundle / old_path
                    target.parent.mkdir(parents=True, exist_ok=True)
                    target.write_bytes(old_body)
                staged = copy.deepcopy(original)
                item = next(i for i in staged["inputs"] if i["path"] == path)
                body = self.contradict(original_body, mode)
                (self.stage / path).write_bytes(body)
                item["sha256"] = catalog.sha(body)
                item["source_sha256"] = catalog.sha(body)
                (self.stage / "sources.lock.json").write_bytes(catalog.encode(staged))
                # The existing generator's byte/evidence checks pass; shared
                # property facts, rather than a stale hash, must reject this.
                catalog.generate(self.stage)
                stage_before = {str(p.relative_to(self.stage)): p.read_bytes() for p in self.stage.rglob("*") if p.is_file()}
                with self.assertRaisesRegex(catalog.InvalidInput, "access|syntax"):
                    self.apply()
                self.assertEqual(self.snapshot(), before)
                self.assertEqual({str(p.relative_to(self.stage)): p.read_bytes() for p in self.stage.rglob("*") if p.is_file()}, stage_before)

    def test_tampered_records_and_paths_leave_bundle_unchanged(self):
        self.prepare()
        original, _ = catalog.load_lock(self.stage)
        initial = self.snapshot()
        for mode in ("type", "source", "path", "parent"):
            with self.subTest(mode=mode):
                shutil.rmtree(self.bundle)
                self.bundle.mkdir()
                for path, body in initial.items():
                    target = self.bundle / path
                    target.parent.mkdir(parents=True, exist_ok=True)
                    target.write_bytes(body)
                staged = copy.deepcopy(original)
                item = next(i for i in staged["inputs"] if i.get("source_path") == "api/Excel.Shape.Left.md")
                if mode == "type":
                    item["signature"]["return_type"] = "String"
                elif mode == "source":
                    item["source_path"] = "api/Excel.Shape.Width.md"
                else:
                    target = "notes.txt" if mode == "path" else "README.md/Left.txt"
                    (self.stage / target).parent.mkdir(exist_ok=True)
                    (self.stage / target).write_bytes((self.stage / item["path"]).read_bytes())
                    item["path"] = target
                    if mode == "parent":
                        (self.bundle / "README.md").write_bytes(b"existing")
                (self.stage / "sources.lock.json").write_bytes(catalog.encode(staged))
                before = self.snapshot()
                with self.assertRaises(catalog.InvalidInput):
                    self.apply()
                self.assertEqual(before, self.snapshot())

    def test_destination_parent_collision_preflight(self):
        self.prepare()
        shutil.rmtree(self.bundle / "inputs")
        (self.bundle / "inputs").write_bytes(b"existing file")
        before = self.snapshot()
        with self.assertRaises((catalog.InvalidInput, OSError)):
            self.apply()
        self.assertEqual(before, self.snapshot())

    def assert_local_missing_blob(self, error, revision):
        self.assertNotEqual(error.returncode, 0)
        trace = error.stderr.decode(errors="replace")
        self.assertNotRegex(trace, r"(?:git[ -]remote-|remote helper|git-upload-pack)")
        self.assertTrue("transport 'https' not allowed" in trace
                        or "lazy fetching disabled" in trace
                        or ("fatal: bad object " + revision + ":missing.txt") in trace.splitlines(), trace)

    def test_missing_blob_rejection_forms_and_negative_controls(self):
        revision = "a" * 40
        for message in ("fatal: transport 'https' not allowed", "fatal: lazy fetching disabled",
                        "fatal: bad object " + revision + ":missing.txt"):
            self.assert_local_missing_blob(subprocess.CalledProcessError(128, "git", stderr=message.encode()), revision)
        for code, message in ((0, "fatal: bad object " + revision + ":missing.txt"),
                              (128, "fatal: permission denied"),
                              (128, "fatal: bad object " + "b" * 40 + ":missing.txt"),
                              (128, "run_command: git remote-https origin https://example.invalid\nfatal: transport 'https' not allowed")):
            with self.assertRaises(AssertionError):
                self.assert_local_missing_blob(subprocess.CalledProcessError(code, "git", stderr=message.encode()), revision)

    def missing_promisor_fixture(self, name="git"):
        repo = self.root / name
        repo.mkdir()
        def git(*args):
            return subprocess.check_output(["git", "-C", str(repo), *args], env=author.local_git_environment(), stderr=subprocess.PIPE).decode().strip()
        git("init")
        (repo / "missing.txt").write_bytes(b"missing public source")
        git("add", "missing.txt")
        git("-c", "user.name=Fixture", "-c", "user.email=fixture@example.invalid", "commit", "-m", "fixture")
        revision = git("rev-parse", "HEAD")
        blob = git("rev-parse", "HEAD:missing.txt")
        object_path = repo / ".git/objects" / blob[:2] / blob[2:]
        object_path.chmod(0o600)
        object_path.unlink()
        git("config", "remote.origin.url", "https://example.invalid/no-network")
        git("config", "remote.origin.promisor", "true")
        git("config", "remote.origin.partialclonefilter", "blob:none")
        before = self.snapshot()
        config = (repo / ".git/config").read_bytes()
        with patch.dict("os.environ", {"GIT_TRACE": "1", "GIT_ALLOW_PROTOCOL": "https"}):
            with self.assertRaises(subprocess.CalledProcessError) as error:
                author.source_bytes(repo, revision, "missing.txt")
        self.assert_local_missing_blob(error.exception, revision)
        self.assertEqual(self.snapshot(), before)
        self.assertFalse(object_path.exists())
        self.assertEqual((repo / ".git/config").read_bytes(), config)
        self.assertEqual(git("rev-parse", "HEAD"), revision)

    def test_missing_promisor_blob_cannot_start_transport(self):
        self.missing_promisor_fixture()

    def test_git_repository_environment_isolation(self):
        def git(repo, *args):
            return subprocess.check_output(["git", "-C", str(repo), *args], env=author.local_git_environment(), stderr=subprocess.PIPE).decode().strip()
        def repository(name):
            repo = self.root / name
            repo.mkdir()
            git(repo, "init")
            (repo / "source.txt").write_bytes(name.encode())
            git(repo, "add", "source.txt")
            git(repo, "-c", "user.name=Fixture", "-c", "user.email=fixture@example.invalid", "commit", "-m", "fixture")
            return repo, git(repo, "rev-parse", "HEAD")
        outer, outer_revision = repository("outer")
        source, revision = repository("pinned")
        outer_before = {str(p.relative_to(outer)): p.read_bytes() for p in outer.rglob("*") if p.is_file()}
        contexts = {
            "index": {"GIT_INDEX_FILE": str(outer / ".git/index")},
            "repository": {
                "GIT_DIR": str(outer / ".git"), "GIT_WORK_TREE": str(outer),
                "GIT_INDEX_FILE": str(outer / ".git/index"), "GIT_COMMON_DIR": str(outer / ".git"),
                "GIT_OBJECT_DIRECTORY": str(outer / ".git/objects"),
                "GIT_ALTERNATE_OBJECT_DIRECTORIES": str(outer / ".git/objects"),
                "GIT_IMPLICIT_WORK_TREE": "0", "GIT_PREFIX": "caller/", "GIT_NAMESPACE": "caller",
                "GIT_SHALLOW_FILE": str(outer / "shallow"), "GIT_GRAFT_FILE": str(outer / "grafts"),
                "GIT_REPLACE_REF_BASE": "refs/caller/", "GIT_NO_REPLACE_OBJECTS": "1",
            },
        }
        for label, variables in contexts.items():
            with self.subTest(label=label), patch.dict("os.environ", variables):
                env = author.local_git_environment()
                self.assertTrue(all(k not in env for k in variables))
                self.assertEqual(env["GIT_ALLOW_PROTOCOL"], "")
                self.assertEqual(env["GIT_NO_LAZY_FETCH"], "1")
                self.assertEqual(author.source_bytes(source, revision, "source.txt"), b"pinned")
                self.missing_promisor_fixture("git-" + label)
            self.assertEqual({str(p.relative_to(outer)): p.read_bytes() for p in outer.rglob("*") if p.is_file()}, outer_before)
            self.assertEqual(git(outer, "rev-parse", "HEAD"), outer_revision)

    def test_boolean_readonly_explicit_source_intent(self):
        def source(statement):
            return ("# Worksheet.FilterMode property (Excel)\n\n" + statement +
                    "\n\n## Syntax\n\n_expression_.**FilterMode**\n\n_expression_ A **[Worksheet](Excel.Worksheet.md)** object.\n").encode()
        for readonly, statement in ((True, "Read-only **Boolean**."), (False, "Read/write **Boolean**.")):
            record = author.property_record("Excel.Worksheet", "FilterMode", "Boolean", source(statement), "0" * 64, readonly)
            self.assertEqual(record["signature"].get("read_only", False), readonly)
            for bad in ("Read/write **Boolean**. Read-only **Boolean**.", "Write-only **Boolean**.",
                        statement + " Read/write __String__.", statement.replace("Boolean", "Variant")):
                with self.subTest(bad=bad, readonly=readonly), self.assertRaises(catalog.InvalidInput):
                    author.property_record("Excel.Worksheet", "FilterMode", "Boolean", source(bad), "0" * 64, readonly)
            with self.assertRaises(catalog.InvalidInput):
                author.property_record("Excel.Worksheet", "FilterMode", "Boolean", source(statement), "0" * 64, not readonly)
            with self.assertRaises(catalog.InvalidInput):
                author.property_record("Excel.Worksheet", "FilterMode", "Boolean", source(statement).replace(b"## Syntax", b"## Syntax\n_expression_.**FilterMode**(Index)"), "0" * 64, readonly)

    def test_boolean_readonly_batch_apply_and_tamper(self):
        self.lock["inputs"] = [i for i in self.lock["inputs"] if i.get("receiver") != "Excel.Worksheet"]
        self.write_lock()
        for name, typ, access in (("ScrollArea", "String", "Read/write"), ("AutoFilterMode", "Boolean", "Read/write"), ("FilterMode", "Boolean", "Read-only")):
            # This synthetic fixture replaces these copied catalog inputs only.
            (self.bundle / "inputs" / ("Excel.Worksheet." + name + ".txt")).unlink(missing_ok=True)
            self.sources["api/Excel.Worksheet." + name + ".md"] = ("# Worksheet." + name + " property (Excel)\n\n" + access + " **" + typ + "**.\n\n## Syntax\n\n_expression_.**" + name + "**\n\n_expression_ A **[Worksheet](Excel.Worksheet.md)** object.\n").encode()
        before = self.snapshot()
        with patch.object(author, "source_bytes", side_effect=lambda root, revision, path: self.sources[path]):
            args = (self.bundle, self.root / "upstream", "Excel.Worksheet", ["String:ScrollArea", "Boolean:AutoFilterMode"], self.stage, ["Boolean:FilterMode"])
            with self.assertRaises(catalog.InvalidInput):
                author.prepare(self.bundle, self.root / "upstream", "Excel.Worksheet", ["Boolean:FilterMode"], self.stage)
            self.assertFalse(self.stage.exists())
            self.assertEqual(self.snapshot(), before)
            self.assertEqual(author.prepare(*args), 3)
            staged = (self.stage / "sources.lock.json").read_bytes()
            self.assertEqual(author.prepare(*args), 3)
            self.assertEqual((self.stage / "sources.lock.json").read_bytes(), staged)
            path = "inputs/Excel.Worksheet.FilterMode.txt"
            original = (self.stage / path).read_bytes()
            bad = original.replace(b"Read-only **Boolean**.", b"Read-only **Boolean**. Read/write **Boolean**.")
            lock = json.loads(staged)
            item = next(i for i in lock["inputs"] if i["path"] == path)
            item["sha256"] = catalog.sha(bad)
            (self.stage / path).write_bytes(bad)
            (self.stage / "sources.lock.json").write_bytes(catalog.encode(lock))
            stage_before = {str(p.relative_to(self.stage)): p.read_bytes() for p in self.stage.rglob("*") if p.is_file()}
            with self.assertRaises(catalog.InvalidInput):
                author.apply(self.bundle, self.stage, self.root / "upstream")
            self.assertEqual(self.snapshot(), before)
            self.assertEqual(stage_before, {str(p.relative_to(self.stage)): p.read_bytes() for p in self.stage.rglob("*") if p.is_file()})
            (self.stage / path).write_bytes(original)
            for mutate in ("access", "type"):
                lock = json.loads(staged)
                item = next(i for i in lock["inputs"] if i.get("signature", {}).get("name") == "FilterMode")
                if mutate == "access": item["signature"].pop("read_only")
                else: item["signature"]["return_type"] = "String"
                (self.stage / "sources.lock.json").write_bytes(catalog.encode(lock))
                stage_before = {str(p.relative_to(self.stage)): p.read_bytes() for p in self.stage.rglob("*") if p.is_file()}
                with self.assertRaises(catalog.InvalidInput): author.apply(self.bundle, self.stage, self.root / "upstream")
                self.assertEqual(self.snapshot(), before)
                self.assertEqual(stage_before, {str(p.relative_to(self.stage)): p.read_bytes() for p in self.stage.rglob("*") if p.is_file()})
            (self.stage / "sources.lock.json").write_bytes(staged)
            self.assertEqual(author.apply(self.bundle, self.stage, self.root / "upstream"), 3)
            self.assertEqual(author.apply(self.bundle, self.stage, self.root / "upstream"), 0)

    def test_getter_and_return_section_conflicts_preserve_bundles(self):
        cases = [(True, "Returns " + article + emphasis + "String" + emphasis + ". Read-only **Boolean**.", "")
                 for article in ("", "a ", "an ", "the ") for emphasis in ("**", "__")]
        cases += [(True, "Read-only **Boolean**.", "__String__."),
                  (True, "Read-only **Boolean**.", "Read/write **Boolean**."),
                  (False, "Read/write **Boolean**.", "Read-only **Boolean**."),
                  (True, "Read-only **Boolean**.", "Write-only **Boolean**."),
                  (True, "Read-only **Boolean**. read-only **String**.", ""),
                  (True, "Read-only **Boolean**. READ-ONLY __String__.", ""),
                  (False, "Read/write **Boolean**. read/write **Single**.", "")]
        for readonly, intro, returns in cases:
            with self.subTest(readonly=readonly, intro=intro, returns=returns):
                body = ("# Worksheet.FilterMode property (Excel)\n\n" + intro +
                        "\n\n## Syntax\n\n_expression_.**FilterMode**\n\n_expression_ A **[Worksheet](Excel.Worksheet.md)** object.\n" +
                        ("\n## Return value\n\n" + returns if returns else "")).encode()
                self.sources["api/Excel.Worksheet.FilterMode.md"] = body
                self.lock["inputs"] = [i for i in self.lock["inputs"] if i.get("source_path") != "api/Excel.Worksheet.FilterMode.md"]
                self.write_lock()
                (self.bundle / "inputs/Excel.Worksheet.FilterMode.txt").unlink(missing_ok=True)
                before = self.snapshot()
                with patch.object(author, "source_bytes", side_effect=lambda root, revision, path: self.sources[path]):
                    with self.assertRaisesRegex(catalog.InvalidInput, "ambiguous property type/access"):
                        author.prepare(self.bundle, self.root, "Excel.Worksheet", [] if readonly else ["Boolean:FilterMode"], self.stage, ["Boolean:FilterMode"] if readonly else [])
                    self.assertFalse(self.stage.exists())
                    self.assertEqual(self.snapshot(), before)
                    # Forge a structurally valid old-style stage without calling
                    # the corrected canonical builder, to exercise direct apply.
                    shutil.copytree(self.bundle, self.stage)
                    lock = copy.deepcopy(self.lock)
                    signature = {"name": "FilterMode", "return_type": "Boolean", "evidence": ["# Worksheet.FilterMode property (Excel)", "_expression_.**FilterMode**", "Read-only **Boolean**" if readonly else "Read/write **Boolean**"]}
                    if readonly:
                        signature["read_only"] = True
                    selected = catalog.select_source(body, "signature-v1")
                    item = {"path": "inputs/Excel.Worksheet.FilterMode.txt", "source_path": "api/Excel.Worksheet.FilterMode.md", "source_sha256": catalog.sha(body), "sha256": catalog.sha(selected), "selection": "signature-v1", "library": "Excel", "kind": "signature", "receiver": "Excel.Worksheet", "member_kind": "properties", "signature": signature}
                    lock["inputs"].append(item)
                    (self.stage / item["path"]).write_bytes(selected)
                    (self.stage / "sources.lock.json").write_bytes(catalog.encode(lock))
                    stage_before = {str(p.relative_to(self.stage)): p.read_bytes() for p in self.stage.rglob("*") if p.is_file()}
                    with self.assertRaisesRegex(catalog.InvalidInput, "ambiguous property type/access"):
                        author.apply(self.bundle, self.stage, self.root)
                    self.assertEqual(self.snapshot(), before)
                    self.assertEqual(stage_before, {str(p.relative_to(self.stage)): p.read_bytes() for p in self.stage.rglob("*") if p.is_file()})
                    shutil.rmtree(self.stage)

    def test_real_boolean_return_literals_require_type_and_access(self):
        original = (catalog.ROOT / "inputs/Excel.Workbook.ReadOnly.txt").read_bytes()
        self.assertIn(b"Returns **True**", original)
        path = "inputs/Excel.Workbook.ReadOnly.txt"
        self.lock["inputs"] = [i for i in self.lock["inputs"] if i["source_path"] != "api/Excel.Workbook.ReadOnly.md"]
        for value in (b"True", b"False", b"Boolean"):
            with self.subTest(value=value):
                self.write_lock()
                (self.bundle / path).unlink(missing_ok=True)
                body = original.replace(b"Returns **True**", b"Returns **" + value + b"**")
                self.sources["api/Excel.Workbook.ReadOnly.md"] = body
                before = self.snapshot()
                with patch.object(author, "source_bytes", side_effect=lambda root, revision, path: self.sources[path]):
                    self.assertEqual(author.prepare(self.bundle, self.root, "Excel.Workbook", [], self.stage, ["Boolean:ReadOnly"]), 1)
                    self.assertEqual(self.snapshot(), before)
                    staged, _ = catalog.load_lock(self.stage)
                    item = staged["inputs"][-1]
                    self.assertTrue(item["signature"]["read_only"])
                    self.assertEqual(item["signature"]["return_type"], "Boolean")
                    self.assertEqual(author.apply(self.bundle, self.stage, self.root), 1)
                    self.assertEqual(author.apply(self.bundle, self.stage, self.root), 0)
                shutil.rmtree(self.stage)
        bads = [original.replace(b"Read-only **Boolean**.", replacement) for replacement in (
            b"Read-only.", b"Read-only **String**.", b"Read-only **Single**.",
            b"Read-only **UnknownType**.", b"Read-only **True**. Read-only **Boolean**.",
            b"Read-only **Boolean**. Read/write **Boolean**.")]
        bads += [original.replace(b"Returns **True**", b"Returns a **True**"),
                 original + b"\n## Return value\n\n__String__.\n"]
        for body in bads:
            with self.subTest(body=body):
                with self.assertRaises(catalog.InvalidInput):
                    author.property_record("Excel.Workbook", "ReadOnly", "Boolean", body, catalog.sha(body), True)
        for marker in ("**", "__"):
            body = original + ("\n## Return value\n\n" + marker + "False" + marker + ".\n").encode()
            self.assertEqual(author.property_record("Excel.Workbook", "ReadOnly", "Boolean", body, catalog.sha(body), True)["signature"]["return_type"], "Boolean")

    def test_readonly_requires_explicit_declaration_not_state_prose(self):
        original = (catalog.ROOT / "inputs/Excel.Workbook.ReadOnly.txt").read_bytes()
        marker = b"Read-only **Boolean**."
        no_access = original.replace(marker, b"") + b"\n## Return value\n\n**Boolean**\n"
        positives = [original, original.replace(marker, b"Read-only.") + b"\n## Return value\n\n**Boolean**\n",
                     original.replace(marker, b"") + b"\n## Return value\n\n**Boolean**.\n\nRead-only.\n"]
        negatives = [no_access, no_access.replace(b" as read-only", b""),
                     no_access.replace(b"as read-only", b"as\nread-only")]
        self.lock["inputs"] = [i for i in self.lock["inputs"] if i["path"] != "inputs/Excel.Workbook.ReadOnly.txt"]
        for body in positives + negatives:
            with self.subTest(body=body):
                self.write_lock()
                (self.bundle / "inputs/Excel.Workbook.ReadOnly.txt").unlink(missing_ok=True)
                self.sources["api/Excel.Workbook.ReadOnly.md"] = body
                before = self.snapshot()
                with patch.object(author, "source_bytes", side_effect=lambda root, revision, path: self.sources[path]):
                    args = (self.bundle, self.root, "Excel.Workbook", [], self.stage, ["Boolean:ReadOnly"])
                    if body in positives:
                        self.assertEqual(author.prepare(*args), 1)
                        self.assertEqual(self.snapshot(), before)
                        self.assertEqual(author.apply(self.bundle, self.stage, self.root), 1)
                        self.assertEqual(author.apply(self.bundle, self.stage, self.root), 0)
                    else:
                        with self.assertRaisesRegex(catalog.InvalidInput, "ambiguous property type/access"):
                            author.prepare(*args)
                        self.assertFalse(self.stage.exists())
                        self.assertEqual(self.snapshot(), before)
                        # Match the previously accepted record, with genuine raw
                        # versus selected bytes and no destination collision.
                        shutil.copytree(self.bundle, self.stage)
                        selected = catalog.select_source(body, "signature-v1")
                        record = author.property_record("Excel.Workbook", "ReadOnly", "Boolean", original, catalog.sha(body), True)
                        record["sha256"] = catalog.sha(selected)
                        record["signature"]["evidence"][-1] = "## Return value\n\n**Boolean**"
                        lock = copy.deepcopy(self.lock)
                        lock["inputs"].append(record)
                        (self.stage / record["path"]).write_bytes(selected)
                        (self.stage / "sources.lock.json").write_bytes(catalog.encode(lock))
                        staged = {str(p.relative_to(self.stage)): p.read_bytes() for p in self.stage.rglob("*") if p.is_file()}
                        with self.assertRaisesRegex(catalog.InvalidInput, "ambiguous property type/access"):
                            author.apply(self.bundle, self.stage, self.root)
                        self.assertEqual(self.snapshot(), before)
                        self.assertEqual(staged, {str(p.relative_to(self.stage)): p.read_bytes() for p in self.stage.rglob("*") if p.is_file()})
                shutil.rmtree(self.stage)

    def test_rw_rejects_conservative_readonly_conflicts(self):
        original = (catalog.ROOT / "inputs/Excel.Worksheet.EnableCalculation.txt").read_bytes()
        path = "inputs/Excel.Worksheet.EnableCalculation.txt"
        source = "api/Excel.Worksheet.EnableCalculation.md"
        self.lock["inputs"] = [i for i in self.lock["inputs"] if i["path"] != path]
        for declaration in (b"Read/write **Boolean**.", b"Read/write **Boolean**; Read-only **Boolean**.",
                            b"Read/write **Boolean**. This property is read-only.",
                            b"Read/write **Boolean**. Read only **Boolean**."):
            with self.subTest(declaration=declaration):
                self.write_lock()
                (self.bundle / path).unlink(missing_ok=True)
                body = original.replace(b"Read/write **Boolean**.", declaration)
                self.sources[source] = body
                before = self.snapshot()
                with patch.object(author, "source_bytes", side_effect=lambda root, revision, path: self.sources[path]):
                    args = (self.bundle, self.root, "Excel.Worksheet", ["Boolean:EnableCalculation"], self.stage)
                    if body == original:
                        self.assertEqual(author.prepare(*args), 1)
                        self.assertEqual(self.snapshot(), before)
                        self.assertEqual(author.apply(self.bundle, self.stage, self.root), 1)
                        self.assertEqual(author.apply(self.bundle, self.stage, self.root), 0)
                    else:
                        with self.assertRaisesRegex(catalog.InvalidInput, "ambiguous property type/access"):
                            author.prepare(*args)
                        self.assertFalse(self.stage.exists())
                        self.assertEqual(self.snapshot(), before)
                        shutil.copytree(self.bundle, self.stage)
                        selected = catalog.select_source(body, "signature-v1")
                        record = author.property_record("Excel.Worksheet", "EnableCalculation", "Boolean", original, catalog.sha(body))
                        record["sha256"] = catalog.sha(selected)
                        lock = copy.deepcopy(self.lock)
                        lock["inputs"].append(record)
                        (self.stage / path).write_bytes(selected)
                        (self.stage / "sources.lock.json").write_bytes(catalog.encode(lock))
                        staged = {str(p.relative_to(self.stage)): p.read_bytes() for p in self.stage.rglob("*") if p.is_file()}
                        with self.assertRaisesRegex(catalog.InvalidInput, "ambiguous property type/access"):
                            author.apply(self.bundle, self.stage, self.root)
                        self.assertEqual(self.snapshot(), before)
                        self.assertEqual(staged, {str(p.relative_to(self.stage)): p.read_bytes() for p in self.stage.rglob("*") if p.is_file()})
                shutil.rmtree(self.stage)

    def double_source(self, intro, returns=""):
        return ("# PageSetup.DoubleProbe property (Excel)\n\n" + intro +
                "\n\n## Syntax\n\n_expression_.**DoubleProbe**\n\n" +
                "_expression_ A **[PageSetup](Excel.PageSetup.md)** object.\n" +
                ("\n## Return value\n\n" + returns if returns else "")).encode()

    def double_rejection(self, intro, returns="", readonly=False, intent="Double", reason="ambiguous property type/access"):
        path = "inputs/Excel.PageSetup.DoubleProbe.txt"
        source = "api/Excel.PageSetup.DoubleProbe.md"
        access = "Read-only" if readonly else "Read/write"
        good = self.double_source(access + " **" + intent + "**.")
        bad = self.double_source(intro, returns)
        self.write_lock()
        (self.bundle / path).unlink(missing_ok=True)
        before = self.snapshot()
        args = (self.bundle, self.root, "Excel.PageSetup", [] if readonly else [intent + ":DoubleProbe"], self.stage,
                [intent + ":DoubleProbe"] if readonly else [])
        with patch.object(author, "source_bytes", side_effect=lambda root, revision, name: self.sources[name]):
            self.sources[source] = bad
            with self.assertRaisesRegex(catalog.InvalidInput, reason):
                author.prepare(*args)
            self.assertFalse(self.stage.exists())
            self.assertEqual(self.snapshot(), before)
            # A valid preparation must succeed before testing an existing stage.
            self.sources[source] = good
            self.assertEqual(author.prepare(*args), 1)
            staged_before = {str(p.relative_to(self.stage)): p.read_bytes() for p in self.stage.rglob("*") if p.is_file()}
            self.sources[source] = bad
            with self.assertRaisesRegex(catalog.InvalidInput, reason):
                author.prepare(*args)
            self.assertEqual(self.snapshot(), before)
            self.assertEqual(staged_before, {str(p.relative_to(self.stage)): p.read_bytes() for p in self.stage.rglob("*") if p.is_file()})
            # Forge a structurally valid stage from genuine bad raw/selected
            # bytes. Its evidence and hashes pass generate; no path collision
            # or stale digest may mask canonical source-fact rejection.
            selected = catalog.select_source(bad, "signature-v1")
            lock = copy.deepcopy(self.lock)
            signature = {"name": "DoubleProbe", "return_type": intent,
                         "evidence": ["# PageSetup.DoubleProbe property (Excel)", "_expression_.**DoubleProbe**", intro]}
            if readonly:
                signature["read_only"] = True
            lock["inputs"].append({"path": path, "source_path": source, "source_sha256": catalog.sha(bad),
                                   "sha256": catalog.sha(selected), "selection": "signature-v1", "library": "Excel",
                                   "kind": "signature", "receiver": "Excel.PageSetup", "member_kind": "properties", "signature": signature})
            (self.stage / path).write_bytes(selected)
            (self.stage / "sources.lock.json").write_bytes(catalog.encode(lock))
            catalog.generate(self.stage)
            stage_before = {str(p.relative_to(self.stage)): p.read_bytes() for p in self.stage.rglob("*") if p.is_file()}
            with self.assertRaisesRegex(catalog.InvalidInput, reason):
                author.apply(self.bundle, self.stage, self.root)
            self.assertEqual(self.snapshot(), before)
            self.assertEqual(stage_before, {str(p.relative_to(self.stage)): p.read_bytes() for p in self.stage.rglob("*") if p.is_file()})
            # Restoring source/stage must permit apply, guarding against a
            # harness that rejects every case for an unrelated reason.
            shutil.rmtree(self.stage)
            self.sources[source] = good
            self.assertEqual(author.prepare(*args), 1)
            self.assertEqual(author.apply(self.bundle, self.stage, self.root), 1)
            self.assertEqual(author.apply(self.bundle, self.stage, self.root), 0)
            self.assertEqual((self.bundle / catalog.DATA_NAME).read_bytes(), before[catalog.DATA_NAME])
            self.assertEqual((self.bundle / catalog.PROVENANCE_NAME).read_bytes(), before[catalog.PROVENANCE_NAME])
        shutil.rmtree(self.stage)
        self.write_lock()
        (self.bundle / path).unlink()
        self.assertEqual(self.snapshot(), before)

    def test_double_groups_are_explicit_and_do_not_coerce(self):
        self.assertEqual(author.properties(["Double:LeftMargin"]), [("LeftMargin", "Double")])
        self.assertEqual(author.properties(GROUPS), [(name, "Single" if name in NAMES[1:6] else "String") for name in sorted(NAMES, key=str.casefold)])
        for groups in (["Variant:LeftMargin"], ["Long:LeftMargin"], ["Date:LeftMargin"], ["double:LeftMargin"],
                       ["Double:LeftMargin", "Single:leftmargin"], ["Double:"]):
            with self.subTest(groups=groups), self.assertRaises(catalog.InvalidInput):
                author.properties(groups)

    def test_real_double_margin_batch_repeat_apply(self):
        names = ["LeftMargin", "RightMargin", "TopMargin", "BottomMargin", "HeaderMargin", "FooterMargin"]
        paths = {"inputs/Excel.PageSetup." + n + ".txt" for n in names}
        self.lock["inputs"] = [i for i in self.lock["inputs"] if i["path"] not in paths]
        self.write_lock()
        for name in names:
            path = "inputs/Excel.PageSetup." + name + ".txt"
            body = (catalog.ROOT / path).read_bytes()
            self.assertIn(b"Read/write **Double**", body)
            self.sources["api/Excel.PageSetup." + name + ".md"] = body
            (self.bundle / path).unlink(missing_ok=True)
        before = self.snapshot()
        with patch.object(author, "source_bytes", side_effect=lambda root, revision, path: self.sources[path]):
            args = (self.bundle, self.root, "Excel.PageSetup", ["Double:" + ",".join(names)], self.stage)
            self.assertEqual(author.prepare(*args), 6)
            self.assertEqual(self.snapshot(), before)
            stage_before = {str(p.relative_to(self.stage)): p.read_bytes() for p in self.stage.rglob("*") if p.is_file()}
            self.assertEqual(author.prepare(*args), 6)
            self.assertEqual(stage_before, {str(p.relative_to(self.stage)): p.read_bytes() for p in self.stage.rglob("*") if p.is_file()})
            data = json.loads(catalog.generate(self.stage)[catalog.DATA_NAME])
            typ = next(t for t in data["types"] if t["name"] == "Excel.PageSetup")
            members = [m for m in typ["properties"] if m["name"] in names]
            self.assertEqual(len(members), 6)
            self.assertTrue(all(m["return_type"] == "Double" and not m.get("read_only") and not m.get("parameters") for m in members))
            self.assertEqual(author.apply(self.bundle, self.stage, self.root), 6)
            self.assertEqual(author.apply(self.bundle, self.stage, self.root), 0)
            applied, _ = catalog.load_lock(self.bundle)
            self.assertEqual(applied["inputs"][:len(self.lock["inputs"])], self.lock["inputs"])
            self.assertEqual((self.bundle / catalog.DATA_NAME).read_bytes(), before[catalog.DATA_NAME])
            self.assertEqual((self.bundle / catalog.PROVENANCE_NAME).read_bytes(), before[catalog.PROVENANCE_NAME])

    def test_double_type_and_return_value_ro_rw_intent(self):
        cases = [(False, "Read/write **Double**.", ""), (False, "Returns or sets a **Double**.", ""),
                 (False, "Returns a **Double**. Read/write **Double**.", ""), (False, "Read/write.", "**Double**."),
                 (True, "Read-only **Double**.", ""), (True, "Returns the **Double** value. Read-only **Double**.", ""),
                 (True, "Read-only.", "**Double**.")]
        source = "api/Excel.PageSetup.DoubleProbe.md"
        for readonly, intro, returns in cases:
            with self.subTest(readonly=readonly, intro=intro, returns=returns):
                self.write_lock()
                (self.bundle / "inputs/Excel.PageSetup.DoubleProbe.txt").unlink(missing_ok=True)
                body = self.double_source(intro, returns)
                self.sources[source] = body
                before = self.snapshot()
                with patch.object(author, "source_bytes", side_effect=lambda root, revision, name: self.sources[name]):
                    self.assertEqual(author.prepare(self.bundle, self.root, "Excel.PageSetup", [] if readonly else ["Double:DoubleProbe"], self.stage, ["Double:DoubleProbe"] if readonly else []), 1)
                    self.assertEqual(self.snapshot(), before)
                    lock, _ = catalog.load_lock(self.stage)
                    self.assertEqual(lock["inputs"][-1]["signature"].get("read_only", False), readonly)
                    self.assertEqual(lock["inputs"][-1]["signature"]["return_type"], "Double")
                    self.assertEqual(author.apply(self.bundle, self.stage, self.root), 1)
                    self.assertEqual(author.apply(self.bundle, self.stage, self.root), 0)
                shutil.rmtree(self.stage)

    def test_double_type_conflicts_prepare_and_direct_apply_preserve(self):
        for other in ("Single", "Variant", "String", "Boolean"):
            with self.subTest(other=other, form="getter"):
                self.double_rejection("Read/write **Double**. Returns the **" + other + "** value.")
            with self.subTest(other=other, form="return-value"):
                self.double_rejection("Read/write **Double**.", "__" + other + "__.")
            with self.subTest(other=other, form="no-coercion"):
                self.double_rejection("Read/write **" + other + "**.", reason="explicit property type missing")
        self.double_rejection("Read/write **Double**.", intent="Single", reason="explicit property type missing")
        self.double_rejection("Read/write **Double**. read/write __Single__.")
        self.double_rejection("Read/write **True**.", reason="explicit property type missing")

    def test_double_access_conflicts_prepare_and_direct_apply_preserve(self):
        for intro in ("Read/write **Double**; Read-only **Double**.", "Read/write **Double**. This property is read-only.",
                      "Read/write **Double**. Read only **Double**.", "Read/write **Double**. Write-only."):
            with self.subTest(intro=intro):
                self.double_rejection(intro)
        for intro, returns in (("Read-only **Double**. Read/write **Double**.", ""),
                               ("Read-only **Double**. Returns or sets **Double**.", ""),
                               ("Returns a **Double** when opened as read-only.", "**Double**."),
                               ("Returns **Double**.", "**Double**.")):
            with self.subTest(intro=intro):
                self.double_rejection(intro, returns, readonly=True)


    def range_sources(self):
        records = [i for i in self.lock["inputs"] if
                   (i.get("receiver") == "Excel.Range" and i.get("signature", {}).get("name") in author.METHODS["Excel.Range"])
                   or i["path"] == "inputs/Excel.Range.CurrentRegion.txt"
                   or i.get("enum_group") in author.ENUMS]
        self.assertEqual(len(records), 24)
        for item in records:
            self.lock["inputs"].remove(item)
            data = (self.bundle / item["path"]).read_bytes()
            if item["kind"] == "constants":
                # The selection omits the original heading and description column.
                header = f"# {item['enum_group']} enumeration (Excel)\n"
                data = header.encode() + data.replace(b"|Name|Value|", b"|Name|Value|Description|")
            self.sources[item["source_path"]] = data
        self.write_lock()

    def range_prepare(self, *methods):
        with patch.object(author, "source_bytes", side_effect=lambda root, revision, path: self.sources[path]):
            return author.prepare(self.bundle, self.root, "Excel.Range", [], self.stage, methods=methods)

    def test_multi_method_reprepare_apply_and_enum_reuse(self):
        self.range_sources()
        before = self.snapshot()
        noargs = "AutoFit,ClearContents,ClearFormats,ClearNotes,ClearOutline"
        self.assertEqual(15, self.range_prepare("Copy,Cut,Delete,Insert", "FindNext,PasteSpecial,AutoFill", noargs))
        self.assertEqual(15, self.range_prepare(noargs, "PasteSpecial,Copy,Insert,Delete,AutoFill,FindNext,Cut"))
        self.assertEqual(before, self.snapshot())
        self.assertEqual(15, self.apply())
        after = self.snapshot()
        self.assertEqual(0, self.range_prepare("AutoFill,PasteSpecial"))
        self.assertEqual(0, self.apply())
        self.assertEqual(after, self.snapshot())

    def test_range_data_batch_and_read_only_chain(self):
        self.range_sources()
        before = self.snapshot()
        methods = ["TextToColumns,AdvancedFilter", "SpecialCells,CopyFromRecordset"]
        with patch.object(author, "source_bytes", side_effect=lambda root, revision, path: self.sources[path]):
            for groups in (methods, list(reversed(methods))):
                self.assertEqual(9, author.prepare(self.bundle, self.root, "Excel.Range", [], self.stage,
                                                   ["Excel.Range:CurrentRegion"], groups))
        self.assertEqual(before, self.snapshot())
        staged, _ = catalog.load_lock(self.stage)
        current = next(i for i in staged["inputs"] if i["path"].endswith(".CurrentRegion.txt"))
        current["signature"].pop("read_only")
        (self.stage / "sources.lock.json").write_bytes(catalog.encode(staged))
        with self.assertRaises(catalog.InvalidInput):
            self.apply()
        self.assertEqual(before, self.snapshot())
        current["signature"]["read_only"] = True
        (self.stage / "sources.lock.json").write_bytes(catalog.encode(staged))
        self.assertEqual(9, self.apply())
        self.assertEqual(0, self.apply())

    def test_range_data_rejects_changed_access_and_legacy_value(self):
        self.range_sources()
        source = self.sources["api/Excel.Range.CurrentRegion.md"]
        for body in (source.replace(b"Read-only.", b"Read/write."), source.replace(b"**Range**", b"**Variant**"),
                     source.replace(b"excel.range(object)", b"excel.areas(object)"), source + b"## Parameters"):
            with self.assertRaises(catalog.InvalidInput):
                author.property_record("Excel.Range", "CurrentRegion", "Excel.Range", body, catalog.sha(body), True)
        for receiver, name in (("Excel.Areas", "CurrentRegion"), ("Excel.Range", "Other")):
            with self.assertRaises(catalog.InvalidInput):
                author.property_record(receiver, name, "Excel.Range", source, catalog.sha(source), True)
        path = "api/Excel.XlCellType.md"
        self.sources[path] = self.sources[path].replace(b"|12|", b"|13|")
        with self.assertRaisesRegex(catalog.InvalidInput, "xlCellTypeVisible"):
            self.range_prepare("SpecialCells")
        self.assertFalse(self.stage.exists())

    def test_method_evidence_and_identity_rejections(self):
        self.range_sources()
        before = self.snapshot()
        for names in ("FindPrevious", "Copy,Copy", "Cut,", "../Copy", "PasteSpecial,cut"):
            with self.subTest(names=names), self.assertRaises(catalog.InvalidInput):
                self.range_prepare(names)
        path = "api/Excel.Range.AutoFill.md"
        original = self.sources[path]
        for old, new in [(b"Range.AutoFill method", b"Range.AutoFill property"),
                         (b"(_Destination_, _Type_)", b"(_Type_, _Destination_)"),
                         (b"excel.range(object)", b"excel.chart(object)"),
                         (b"|Optional|", b"|Unknown|"), (b"_Type_", b"_Destination_"),
                         (b"**Range**", b"**Range()**"),
                         (b"Excel.XlAutoFillType.md", b"Excel.XlPasteType.md"),
                         (b"## Return value", b"## Syntax"), (b"\nVariant\n", b"\nVariant\nRange\n")]:
            self.assertIn(old, original)
            self.sources[path] = original.replace(old, new)
            with self.subTest(old=old), self.assertRaises(catalog.InvalidInput):
                self.range_prepare("AutoFill")
            self.assertFalse(self.stage.exists())
        self.assertEqual(before, self.snapshot())

    def test_method_cannot_drop_table_or_change_legacy_value(self):
        self.range_sources()
        path = "api/Excel.Range.Cut.md"
        body = self.sources[path].replace(b" (_Destination_)", b"")
        self.sources[path] = body.split(b"## Parameters")[0] + b"## Return value\n\nVariant\n"
        with self.assertRaises(catalog.InvalidInput):
            self.range_prepare("Cut")
        enum_path = "api/Excel.XlPasteType.md"
        self.sources[enum_path] = self.sources[enum_path].replace(b"-4163", b"-4164")
        with self.assertRaisesRegex(catalog.InvalidInput, "xlPasteValues"):
            self.range_prepare("PasteSpecial")
        self.assertFalse(self.stage.exists())

    def test_direct_apply_rechecks_method_and_enums_before_writes(self):
        self.range_sources()
        self.range_prepare("Cut,PasteSpecial")
        original, _ = catalog.load_lock(self.stage)
        before = self.snapshot()
        with patch.dict(self.sources, {self.lock["licenses"][0]["source_path"]: b"changed"}):
            with self.assertRaisesRegex(catalog.InvalidInput, "license"):
                self.apply()
        self.assertEqual(before, self.snapshot())
        for mode in ("return", "mapping", "paramarray", "enum", "missing", "source"):
            staged = copy.deepcopy(original)
            method = staged["inputs"][-3]
            sig = method["signature"]
            if mode == "return":
                sig["return_type"] = "Boolean"
            elif mode == "mapping":
                sig["type_map"]["XlPasteType"] = "Variant"
            elif mode == "paramarray":
                sig["parameters"] = [{"name": "args", "param_array": True}]
            elif mode == "enum":
                staged["inputs"][-1].pop("retain_legacy")
            elif mode == "missing":
                staged["inputs"].pop()
            else:
                path = self.stage / method["path"]
                data = path.read_bytes().replace(b"|Optional|", b"|Required|")
                path.write_bytes(data)
                method["sha256"] = catalog.sha(data)
            (self.stage / "sources.lock.json").write_bytes(catalog.encode(staged))
            with self.subTest(mode=mode), self.assertRaises(catalog.InvalidInput):
                self.apply()
            self.assertEqual(before, self.snapshot())

    def test_explicit_groups_only(self):
        for groups in (["Variant:Name"], ["String:Name", "Single:name"], ["String:"], []):
            with self.assertRaises(catalog.InvalidInput):
                author.properties(groups)


if __name__ == "__main__":
    unittest.main()
