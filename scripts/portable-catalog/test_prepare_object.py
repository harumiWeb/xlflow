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

    def test_batch_stage_repeat_apply_preserves_existing(self):
        before = self.snapshot()
        self.assertEqual(self.prepare(), 8)
        self.assertEqual(self.snapshot(), before)
        staged = (self.stage / "sources.lock.json").read_bytes()
        self.assertEqual(self.prepare(), 8)
        self.assertEqual((self.stage / "sources.lock.json").read_bytes(), staged)
        self.assertEqual(author.apply(self.bundle, self.stage), 8)
        self.assertEqual(author.apply(self.bundle, self.stage), 0)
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

    def test_apply_rejects_existing_record_changes_and_input_collision(self):
        self.prepare()
        before = self.snapshot()
        staged, _ = catalog.load_lock(self.stage)
        staged["inputs"][0]["reason"] = "unrelated change"
        (self.stage / "sources.lock.json").write_bytes(catalog.encode(staged))
        with self.assertRaises(catalog.InvalidInput):
            author.apply(self.bundle, self.stage)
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
            author.apply(self.bundle, self.stage)
        self.assertEqual(self.snapshot(), before)

    def test_indexed_property_is_not_silently_simplified(self):
        self.sources["api/Excel.Shape.Left.md"] = self.sources["api/Excel.Shape.Left.md"].replace(b"_expression_.**Left**", b"_expression_.**Left** (_Index_)")
        with self.assertRaisesRegex(catalog.InvalidInput, "syntax"):
            self.prepare()
        self.assertFalse(self.stage.exists())

    def test_explicit_groups_only(self):
        for groups in (["Variant:Name"], ["String:Name", "Single:name"], ["String:"], []):
            with self.assertRaises(catalog.InvalidInput):
                author.properties(groups)


if __name__ == "__main__":
    unittest.main()
