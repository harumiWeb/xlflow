"""Pinned selection, bounded projection and fail-before-publication controls."""

import copy
import importlib.util
import json
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
import unittest
from unittest.mock import patch

ROOT = Path(__file__).resolve().parent
SPEC = importlib.util.spec_from_file_location("components", ROOT / "generate.py")
g = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(g)


class ComponentsContract(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name) / "bundle"
        shutil.copytree(ROOT / "inputs", self.root / "inputs")
        self.lock = json.loads((ROOT / "sources.lock.json").read_bytes())
        self.out = Path(self.temp.name) / "output"
        self.out.mkdir()

    def test_offline_determinism_and_exact_getter_delta(self):
        (self.root / "sources.lock.json").write_bytes(g.base.encode(self.lock))
        with patch.object(g.urllib.request, "urlopen", side_effect=AssertionError("network")):
            outputs = g.generate(self.root)
            self.assertEqual(outputs, g.generate(self.root))
        for name, body in outputs.items():
            self.assertEqual(body, (ROOT.parents[2] / "internal/vbadb/builtin" / name).read_bytes())
        data = json.loads(outputs[g.DATA_NAME])
        types = {t["name"]: t for t in data["types"]}
        self.assertEqual(set(types), {"VBIDE.VBComponents", "VBIDE.VBComponent", "VBIDE.VBProject"})
        self.assertEqual(types["VBIDE.VBComponents"]["kind"], "collection")
        for typ in types.values():
            self.assertFalse({"default_member", "element_type", "default_member_type", "aliases"} & set(typ))
        provenance = json.loads(outputs[g.PROVENANCE_NAME])
        before = provenance["legacy_getter_delta"]["before"]
        after = copy.deepcopy(provenance["legacy_getter_delta"]["after"])
        self.assertEqual(after.pop("return_type"), "VBIDE.VBComponents")
        self.assertEqual({k: v for k, v in before.items() if k != "return_type"}, after)
        self.assertEqual(before["return_type"], "Object")

    def test_invalid_inputs_preserve_both_sentinels(self):
        original = copy.deepcopy(self.lock)
        modes = (
            "missing source", "tamper", "rehashed syntax", "missing license", "license tamper rehashed",
            "revision", "owner", "selector", "duplicate source", "unknown source", "path escape",
            "unknown lock field", "schema bool", "profile", "attribution", "limits",
            "missing member", "duplicate member", "receiver", "category", "type", "return",
            "parameter name", "optional false", "optional true", "optional integer", "readonly", "readonly integer",
            "evidence empty", "evidence string", "evidence blank", "evidence missing", "unknown member field",
            "unknown parameter field", "unknown wrapper syntax", "duplicate owner", "duplicate syntax",
            "unknown primary structure", "missing Count", "unknown return syntax",
        )
        for mode in modes:
            with self.subTest(mode=mode):
                shutil.rmtree(self.root / "inputs")
                shutil.copytree(ROOT / "inputs", self.root / "inputs")
                self.lock = copy.deepcopy(original)
                member = self.lock["members"][0]
                source = next(s for s in self.lock["sources"] if s["id"] == "Import")
                if mode == "missing source": (self.root / source["path"]).unlink()
                elif mode == "tamper": (self.root / source["path"]).write_bytes(b"tampered")
                elif mode == "missing license": self.lock["sources"].pop(0)
                elif mode == "revision": source["revision"] = "0" * 40
                elif mode == "owner": source["source_path"] = "unknown.md"
                elif mode == "selector": source["selection"] = "unknown"
                elif mode == "duplicate source": self.lock["sources"][-1] = copy.deepcopy(source)
                elif mode == "unknown source": source["id"] = "unreviewed"
                elif mode == "path escape": source["path"] = "../outside"
                elif mode == "unknown lock field": self.lock["default_member"] = "Item"
                elif mode == "schema bool": self.lock["schema_version"] = True
                elif mode == "profile": self.lock["applicability"] = "VBIDE 5.3 LCID 0"
                elif mode == "attribution": self.lock["attribution"].popitem()
                elif mode == "limits": self.lock["limits"] = []
                elif mode == "missing member": self.lock["members"].pop()
                elif mode == "duplicate member": self.lock["members"][-1] = copy.deepcopy(member)
                elif mode == "receiver": member["receiver"] = "VBIDE.VBE"
                elif mode == "category": member["category"] = "events"
                elif mode == "type": member["parameters"][0]["type"] = "Variant"
                elif mode == "return": member["return_type"] = "Object"
                elif mode == "parameter name": member["parameters"][0]["name"] = "Options"
                elif mode.startswith("optional "): member["parameters"][0]["optional"] = {"optional false": False, "optional true": True, "optional integer": 1}[mode]
                elif mode == "readonly": member["read_only"] = True
                elif mode == "readonly integer": member["read_only"] = 0
                elif mode == "evidence empty": member["evidence"] = []
                elif mode == "evidence string": member["evidence"] = "text"
                elif mode == "evidence blank": member["evidence"] = [" "]
                elif mode == "evidence missing": member["evidence"] = ["not literal evidence"]
                elif mode == "unknown member field": member["default"] = True
                elif mode == "unknown parameter field": member["parameters"][0]["passing_mode"] = "ByVal"
                else:
                    if mode == "license tamper rehashed": source = self.lock["sources"][0]
                    elif mode in {"unknown wrapper syntax", "duplicate owner"}: source = next(s for s in self.lock["sources"] if s["id"] == "old-components")
                    elif mode == "missing Count": source = next(s for s in self.lock["sources"] if s["id"] == "Count")
                    path = self.root / source["path"]
                    data = path.read_bytes()
                    if mode == "unknown return syntax": data = data.replace(b"As VBComponent", b"As Unknown")
                    elif mode == "duplicate syntax": data += b"\n_object_.**Import** (_filename_) **As VBComponent**\n"
                    elif mode == "unknown primary structure": data += b"\n<?unknown?><table><![CDATA[unknown]]></table>\n"
                    elif mode == "duplicate owner": data += (source["declaration"] + "\n").encode()
                    elif mode == "missing Count": data = data.replace(b"Read-only.", b"Unknown.")
                    else: data += b"\nunreviewed syntax\n"
                    path.write_bytes(data)
                    source["sha256"] = g.base.sha(data)
                (self.root / "sources.lock.json").write_bytes(g.base.encode(self.lock))
                for name in (g.DATA_NAME, g.PROVENANCE_NAME): (self.out / name).write_bytes(b"sentinel " + name.encode())
                result = subprocess.run([sys.executable, str(ROOT / "generate.py"), "generate", "--inputs", str(self.root), "--output", str(self.out)], capture_output=True)
                self.assertNotEqual(result.returncode, 0, mode)
                self.assertIn(b"portable VBIDE components catalog:", result.stderr)
                for name in (g.DATA_NAME, g.PROVENANCE_NAME): self.assertEqual((self.out / name).read_bytes(), b"sentinel " + name.encode())

    def test_selectors_reject_missing_duplicate_and_unknown_structures(self):
        section = g.SOURCE_SPECS["Count"]
        for raw in (b"# Count\nmissing", b"## Count\none\n## Count\ntwo", b"## Count\n```unknown```\n"):
            with self.assertRaises(g.InvalidInput): g.select(raw, section)
        wrapper = g.SOURCE_SPECS["old-component"]
        declaration = wrapper["declaration"]
        good = (declaration + '\n{\npublic void Export(string fileName)\n{\nFactory.ExecuteMethod(this, "Export", fileName);\n}\n}\n').encode()
        self.assertIn(b"public void Export", g.select(good, wrapper))
        for raw in (good + good, good.replace(b"Export(", b"Other("), good.replace(b"Factory.", b"//Factory."), good[:-4]):
            with self.assertRaises(g.InvalidInput): g.select(raw, wrapper)

    def test_duplicate_json_and_generator_snapshot(self):
        raw = g.base.encode(self.lock)
        (self.root / "sources.lock.json").write_bytes(raw.replace(b'"schema_version": 1', b'"schema_version": 1, "schema_version": 1'))
        with self.assertRaisesRegex(g.InvalidInput, "duplicate JSON key"): g.generate(self.root)
        (self.root / "sources.lock.json").write_bytes(raw)
        with patch.object(g, "GENERATOR_SHA256", "0" * 64):
            with self.assertRaisesRegex(g.InvalidInput, "startup snapshot"): g.generate(self.root)

    def test_parsed_lock_identity_and_late_drift(self):
        raw = g.base.encode(self.lock)
        (self.root / "sources.lock.json").write_bytes(raw)
        original = g.validate_sources
        def replace_after_parse(texts):
            (self.root / "sources.lock.json").write_bytes(b"later replacement")
            original(texts)
        with patch.object(g, "validate_sources", side_effect=replace_after_parse):
            self.assertEqual(json.loads(g.generate(self.root)[g.PROVENANCE_NAME])["source_lock_sha256"], g.base.sha(raw))
        (self.root / "sources.lock.json").write_bytes(raw)
        def drift(texts):
            original(texts)
            g.GENERATOR_SHA256 = "0" * 64
        try:
            with patch.object(g, "validate_sources", side_effect=drift):
                with self.assertRaisesRegex(g.InvalidInput, "startup snapshot"): g.generate(self.root)
        finally:
            g.GENERATOR_SHA256 = g.base.sha((ROOT / "generate.py").read_bytes())


if __name__ == "__main__":
    unittest.main()
