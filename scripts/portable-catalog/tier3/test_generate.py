"""Bounded source contracts and publication sentinels for VBIDE metadata."""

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
SPEC = importlib.util.spec_from_file_location("tier3", ROOT / "generate.py")
g = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(g)


class Tier3Contract(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name) / "bundle"
        shutil.copytree(ROOT / "inputs", self.root / "inputs")
        shutil.copyfile(ROOT / "sources.lock.json", self.root / "sources.lock.json")
        self.lock = json.loads((self.root / "sources.lock.json").read_bytes())

    def write_lock(self):
        (self.root / "sources.lock.json").write_bytes(g.base.encode(self.lock))

    def test_offline_determinism_and_committed_outputs(self):
        with patch.object(g.base.urllib.request, "urlopen", side_effect=AssertionError("network")):
            outputs = g.generate(self.root)
            self.assertEqual(outputs, g.generate(self.root))
        for name, body in outputs.items():
            self.assertEqual(body, (ROOT.parents[2] / "internal/vbadb/builtin" / name).read_bytes())
        data = json.loads(outputs[g.DATA_NAME])
        typ = data["types"][0]
        self.assertEqual(len(typ["methods"]) + len(typ["properties"]), 8)
        self.assertEqual((typ["source"], typ["confidence"]), ("xlflow", "curated"))
        self.assertNotIn("default_member", typ)
        delete = next(m for m in typ["methods"] if m["name"] == "DeleteLines")
        self.assertTrue(delete["parameters"][1]["optional"])
        self.assertNotIn("default", delete["parameters"][1])

    def test_invalid_bundle_preserves_both_existing_outputs(self):
        original = copy.deepcopy(self.lock)
        for mode in ("tampered", "missing", "missing allowlist entry", "license", "syntax", "empty evidence", "string evidence", "blank evidence", "category", "receiver", "profile", "type", "counter type", "optional", "validation disabled", "return", "default", "duplicate conflict"):
            with self.subTest(mode=mode):
                self.lock = copy.deepcopy(original)
                item = next(i for i in self.lock["inputs"] if i["signature"]["name"] == "CountOfLines") if mode == "counter type" else self.lock["inputs"][0]
                path = self.root / item["path"]
                saved = (ROOT / item["path"]).read_bytes()
                path.write_bytes(saved)
                if mode == "tampered": path.write_bytes(saved + b"tamper")
                elif mode == "missing": path.unlink()
                elif mode == "missing allowlist entry": self.lock["inputs"].pop()
                elif mode == "license": self.lock["licenses"].pop()
                elif mode == "syntax":
                    changed = saved.replace(b"**AddFromFile**", b"**Wrong**")
                    path.write_bytes(changed)
                    item["sha256"] = g.base.sha(changed)
                elif mode == "empty evidence": item["signature"]["evidence"] = []
                elif mode == "string evidence": item["signature"]["evidence"] = "x"
                elif mode == "blank evidence": item["signature"]["evidence"] = [" "]
                elif mode == "category": item["member_kind"] = "events"
                elif mode == "receiver": item["receiver"] = "VBIDE.References"
                elif mode == "profile": self.lock["applicability"] = "VBIDE 5.3 LCID 0"
                elif mode == "type": item["signature"]["parameters"][0]["type"] = "Long"
                elif mode == "counter type":
                    changed = saved.replace(b"Long", b"Double")
                    path.write_bytes(changed)
                    item["sha256"] = g.base.sha(changed)
                    item["signature"]["evidence"] = [e.replace("Long", "Double") for e in item["signature"]["evidence"]]
                elif mode == "optional": item["signature"]["parameters"][0]["optional"] = True
                elif mode == "validation disabled": item["signature"]["parameters_from_parts"] = False
                elif mode == "return": item["signature"]["return_type"] = "Long"
                elif mode == "default": item["signature"]["default"] = True
                else:
                    duplicate = copy.deepcopy(item)
                    duplicate["path"] = "inputs/duplicate.txt"
                    (self.root / duplicate["path"]).write_bytes(saved)
                    duplicate["signature"]["return_type"] = "String"
                    self.lock["inputs"].append(duplicate)
                self.write_lock()
                out = Path(self.temp.name) / "output"
                out.mkdir(exist_ok=True)
                for name in (g.DATA_NAME, g.PROVENANCE_NAME): (out / name).write_bytes(b"sentinel")
                result = subprocess.run([sys.executable, str(ROOT / "generate.py"), "generate", "--inputs", str(self.root), "--output", str(out)], capture_output=True)
                self.assertNotEqual(result.returncode, 0, mode)
                for name in (g.DATA_NAME, g.PROVENANCE_NAME): self.assertEqual((out / name).read_bytes(), b"sentinel")
                path.write_bytes(saved)

    def test_equal_duplicate_is_deduplicated(self):
        duplicate = copy.deepcopy(self.lock["inputs"][0])
        duplicate["path"] = "inputs/equal.txt"
        shutil.copyfile(self.root / self.lock["inputs"][0]["path"], self.root / duplicate["path"])
        self.lock["inputs"].append(duplicate)
        self.write_lock()
        data = json.loads(g.generate(self.root)[g.DATA_NAME])
        self.assertEqual(len(data["types"][0]["methods"]), 5)

    def test_property_section_is_bounded_and_unique(self):
        item = next(i for i in self.lock["inputs"] if i.get("section") == "CountOfLines")
        body = b"## Unrelated\n```vb\nexample\n```\n## CountOfLines\nRead-only.\n## Next\nignored\n"
        selected = g.select(item, body)
        self.assertNotIn(b"ignored", selected)
        self.assertNotIn(b"example", selected)
        with self.assertRaises(g.InvalidInput): g.select(item, body + b"## CountOfLines\nagain\n")

    def test_generator_drift_fails_before_publication(self):
        with patch.object(g, "GENERATOR_SHA256", "0" * 64):
            with self.assertRaises(g.InvalidInput): g.generate(self.root)


if __name__ == "__main__":
    unittest.main()
