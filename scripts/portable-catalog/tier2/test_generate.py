"""Tier 2 offline source and fail-closed projection controls."""

import copy
import importlib.util
import json
from pathlib import Path
import shutil
import tempfile
import unittest
from unittest.mock import patch

ROOT = Path(__file__).resolve().parent
SPEC = importlib.util.spec_from_file_location("tier2", ROOT / "generate.py")
g = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(g)


class Tier2Contract(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name) / "bundle"
        shutil.copytree(ROOT / "inputs", self.root / "inputs")
        shutil.copyfile(ROOT / "sources.lock.json", self.root / "sources.lock.json")
        self.lock = json.loads((self.root / "sources.lock.json").read_bytes())

    def write_lock(self):
        (self.root / "sources.lock.json").write_bytes(g.base.encode(self.lock))

    def signature(self):
        return next(x for x in self.lock["inputs"] if x.get("receiver") == "Office.FileDialogFilters" and x["signature"]["name"] == "Add")

    def change_text(self, item, transform):
        path = self.root / item["path"]
        body = transform(path.read_text(encoding="utf-8")).encode()
        path.write_bytes(body)
        item["sha256"] = g.base.sha(body)
        self.write_lock()

    def test_offline_repeated_outputs_equal_committed_bytes(self):
        with patch.object(g.base.urllib.request, "urlopen", side_effect=AssertionError("network")):
            first = g.generate(self.root)
            self.assertEqual(first, g.generate(self.root))
        for name, body in first.items():
            self.assertEqual(body, (ROOT.parents[2] / "internal/vbadb/builtin" / name).read_bytes())

    def test_provenance_binds_partial_curated_output(self):
        outputs = g.generate(self.root)
        data = json.loads(outputs[g.DATA_NAME])
        provenance = json.loads(outputs[g.PROVENANCE_NAME])
        self.assertEqual(provenance["output"]["sha256"], g.base.sha(outputs[g.DATA_NAME]))
        self.assertEqual(provenance["source_lock_sha256"], g.base.sha((self.root / "sources.lock.json").read_bytes()))
        self.assertEqual(provenance["coverage"], "partial-positive-only")
        self.assertGreater(len(data["constants"]), 390)
        self.assertGreaterEqual(provenance["output"]["members"], 47)
        for typ in data["types"]:
            self.assertEqual((typ["source"], typ["confidence"]), ("xlflow", "curated"))
            self.assertNotIn("default_member", typ)
            self.assertNotIn("aliases", typ)
        self.assertEqual(provenance["selection_profiles"][1]["status"], "unavailable-for-scoped-resolution")

    def test_missing_and_tampered_input_rejected(self):
        item = self.lock["inputs"][0]
        path = self.root / item["path"]
        path.write_bytes(path.read_bytes() + b"tampered")
        with self.assertRaisesRegex(g.InvalidInput, "digest mismatch"):
            g.generate(self.root)
        path.unlink()
        with self.assertRaises(FileNotFoundError):
            g.generate(self.root)

    def test_missing_or_tampered_license_rejected(self):
        self.lock["licenses"].pop()
        self.write_lock()
        with self.assertRaisesRegex(g.InvalidInput, "license"):
            g.generate(self.root)

    def test_license_bytes_missing_rejected(self):
        (self.root / self.lock["licenses"][0]["path"]).unlink()
        with self.assertRaises(FileNotFoundError):
            g.generate(self.root)

    def test_unknown_source_or_version_rejected(self):
        for key, value in (("revision", "main"), ("repository", "https://example.com"), ("generator_version", 2)):
            original = self.lock[key]
            self.lock[key] = value
            self.write_lock()
            with self.assertRaises(g.InvalidInput):
                g.generate(self.root)
            self.lock[key] = original

    def test_unsupported_ownership_and_completeness_rejected(self):
        item = self.lock["inputs"][0]
        for key, value in (("library", "ADODB"), ("aliases", ["Helper"]), ("namespace_coverage", {"values": True}), ("default_member", "Item")):
            original = copy.deepcopy(item)
            item[key] = value
            self.write_lock()
            with self.assertRaises(g.InvalidInput):
                g.generate(self.root)
            item.clear()
            item.update(original)

    def test_non_numeric_constant_rejected_with_updated_digest(self):
        self.change_text(self.lock["inputs"][0], lambda t: t.replace("|1|", "|1 << 3|", 1))
        with self.assertRaisesRegex(g.InvalidInput, "constant syntax"):
            g.generate(self.root)

    def test_conflicting_constant_rejected(self):
        item = copy.deepcopy(self.lock["inputs"][0])
        original = self.root / item["path"]
        item["path"] = "inputs/conflict.txt"
        (self.root / item["path"]).write_bytes(original.read_bytes())
        self.lock["inputs"].append(item)
        self.change_text(item, lambda t: t.replace("|1|", "|999|", 1))
        with self.assertRaisesRegex(g.InvalidInput, "conflicting constant"):
            g.generate(self.root)

    def test_casefold_receiver_and_cross_category_fail_closed(self):
        original = self.signature()
        item = copy.deepcopy(original)
        item["receiver"] = item["receiver"].lower()
        item["path"] = "inputs/member-conflict.txt"
        (self.root / item["path"]).write_bytes((self.root / original["path"]).read_bytes())
        self.lock["inputs"].append(item)
        for category, ret in (("methods", "String"), ("properties", original["signature"]["return_type"])):
            item["member_kind"] = category
            item["signature"]["return_type"] = ret
            self.write_lock()
            with self.assertRaisesRegex(g.InvalidInput, "conflicting member"):
                g.generate(self.root)

    def test_helper_cannot_replace_public_member_name(self):
        self.signature()["signature"]["name"] = "Dispose"
        self.write_lock()
        with self.assertRaisesRegex(g.InvalidInput, "source syntax"):
            g.generate(self.root)

    def test_unknown_optional_flag_and_changed_parts_fail(self):
        item = self.signature()
        item["signature"]["evidence"] = [e.replace("|Optional|", "|Maybe|") for e in item["signature"]["evidence"]]
        self.change_text(item, lambda t: t.replace("|Optional|", "|Maybe|", 1))
        with self.assertRaisesRegex(g.InvalidInput, "optionality"):
            g.generate(self.root)

    def test_scripting_parts_optional_mismatch_fails(self):
        item = next(x for x in self.lock["inputs"] if x.get("receiver") == "Scripting.FileSystemObject" and x["signature"]["name"] == "CopyFile")
        item["signature"]["parameters"][-1].pop("optional")
        self.write_lock()
        with self.assertRaisesRegex(g.InvalidInput, "source parts"):
            g.generate(self.root)

    def test_case_only_member_duplicate_keeps_first_spelling(self):
        expected = g.generate(self.root)[g.DATA_NAME]
        duplicate = copy.deepcopy(self.signature())
        duplicate["path"] = "inputs/case-only-member.txt"
        original = self.signature()
        (self.root / duplicate["path"]).write_bytes((self.root / original["path"]).read_bytes())
        duplicate["receiver"] = duplicate["receiver"].lower()
        duplicate["signature"]["name"] = "aDD"
        self.lock["inputs"].append(duplicate)
        self.write_lock()
        self.assertEqual(g.generate(self.root)[g.DATA_NAME], expected)

    def test_receiver_kind_conflict_and_unsupported_global_profile_rejected(self):
        saved = copy.deepcopy(self.lock)
        for field, value in (("type_kind", "interface"), ("global_namespace", True)):
            with self.subTest(field=field):
                self.lock = copy.deepcopy(saved)
                duplicate = copy.deepcopy(self.signature())
                duplicate["path"] = "inputs/profile-conflict.txt"
                (self.root / duplicate["path"]).write_bytes((self.root / self.signature()["path"]).read_bytes())
                duplicate[field] = value
                self.lock["inputs"].append(duplicate)
                self.write_lock()
                with self.assertRaises(g.InvalidInput):
                    g.generate(self.root)

    def test_manifest_binds_lock_snapshot_used_by_shared_loader(self):
        before = (self.root / "sources.lock.json").read_bytes()
        expected = g.generate(self.root)[g.DATA_NAME]
        verify = g.base.verify_bundle

        def replace_after_parse(root, lock):
            self.lock["limits"][0] += " Changed after parse."
            self.write_lock()
            return verify(root, lock)

        with patch.object(g.base, "verify_bundle", side_effect=replace_after_parse):
            outputs = g.generate(self.root)
        provenance = json.loads(outputs[g.PROVENANCE_NAME])
        self.assertEqual(outputs[g.DATA_NAME], expected)
        self.assertNotEqual((self.root / "sources.lock.json").read_bytes(), before)
        self.assertEqual(provenance["source_lock_sha256"], g.base.sha(before))

    def copied_tool(self, label):
        folder = Path(self.temp.name) / label / "tier2"
        folder.mkdir(parents=True)
        own = folder / "generate.py"
        shared = folder.parent / "generate.py"
        shutil.copyfile(ROOT / "generate.py", own)
        shutil.copyfile(ROOT.parent / "generate.py", shared)
        spec = importlib.util.spec_from_file_location("copied_tier2_" + label, own)
        tool = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(tool)
        return tool, own, shared

    def assert_drift_preserves_outputs(self, tool, label):
        output = Path(self.temp.name) / ("output-" + label)
        output.mkdir()
        previous = {g.DATA_NAME: b"previous data", g.PROVENANCE_NAME: b"previous provenance"}
        for name, body in previous.items():
            (output / name).write_bytes(body)
        with patch.object(tool.base.sys, "argv", ["generate.py", "generate", "--inputs", str(self.root), "--output", str(output)]):
            with self.assertRaises(SystemExit) as result:
                tool.main()
            self.assertEqual(result.exception.code, 1)
        self.assertEqual(previous, {name: (output / name).read_bytes() for name in previous})

    def test_own_and_shared_generator_drift_after_startup_rejected(self):
        for index in (1, 2):
            with self.subTest(file="own" if index == 1 else "shared"):
                label = "startup-drift-" + str(index)
                copied = self.copied_tool(label)
                target = copied[index]
                target.write_bytes(target.read_bytes() + b"\n# changed after startup observation\n")
                self.assert_drift_preserves_outputs(copied[0], label)

    def test_own_and_shared_generator_drift_during_projection_rejected(self):
        for index in (1, 2):
            with self.subTest(file="own" if index == 1 else "shared"):
                label = "projection-drift-" + str(index)
                copied = self.copied_tool(label)
                tool, target = copied[0], copied[index]
                verify = tool.base.verify_bundle

                def replace_after_parse(root, lock):
                    target.write_bytes(target.read_bytes() + b"\n# changed during projection\n")
                    return verify(root, lock)

                with patch.object(tool.base, "verify_bundle", side_effect=replace_after_parse):
                    self.assert_drift_preserves_outputs(tool, label)

    def test_stable_copied_generators_match_output_and_observed_hashes(self):
        tool, own, shared = self.copied_tool("stable")
        outputs = tool.generate(self.root)
        self.assertEqual(outputs, g.generate(self.root))
        provenance = json.loads(outputs[g.PROVENANCE_NAME])
        self.assertEqual(provenance["generator_sha256"], g.base.sha(own.read_bytes()))
        self.assertEqual(provenance["shared_generator_sha256"], g.base.sha(shared.read_bytes()))

    def test_known_conflicts_and_non_scripting_column_not_emitted(self):
        data = json.loads(g.generate(self.root)[g.DATA_NAME])
        self.assertFalse(any(c["name"] in ("SoftEdgeTypeMixed", "msoSoftEdgeTypeMixed", "msoIgxGraphic", "msoSmartArt", "xlThin") for c in data["constants"]))
        stream = next(t for t in data["types"] if t["name"] == "Scripting.TextStream")
        self.assertFalse(any(m["name"] == "Column" for m in stream["properties"]))

    def test_invalid_bundle_preserves_previous_output(self):
        out = Path(self.temp.name) / "output"
        out.mkdir()
        previous = {g.DATA_NAME: b"previous data", g.PROVENANCE_NAME: b"previous provenance"}
        for name, body in previous.items():
            (out / name).write_bytes(body)
        self.signature()["signature"]["name"] = "Dispose"
        self.write_lock()
        with patch.object(g.base.sys, "argv", ["generate.py", "generate", "--inputs", str(self.root), "--output", str(out)]):
            with self.assertRaises(SystemExit):
                g.main()
        self.assertEqual(previous, {name: (out / name).read_bytes() for name in previous})

    def test_fetch_tampering_does_not_replace_any_bundle_input(self):
        before = {p: p.read_bytes() for p in (self.root / "inputs").iterdir()}
        with patch.object(g.urllib.request, "urlopen") as request:
            request.return_value.__enter__.return_value.read.return_value = b"wrong upstream"
            with self.assertRaisesRegex(g.InvalidInput, "upstream digest"):
                g.fetch(self.root)
        self.assertEqual(before, {p: p.read_bytes() for p in before})


if __name__ == "__main__":
    unittest.main()
