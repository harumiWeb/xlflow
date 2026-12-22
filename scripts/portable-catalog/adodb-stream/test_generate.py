"""Bounded ADODB source projections and fail-before-publication controls."""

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
SPEC = importlib.util.spec_from_file_location("stream", ROOT / "generate.py")
g = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(g)


class StreamContract(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name) / "bundle"
        shutil.copytree(ROOT / "inputs", self.root / "inputs")
        self.lock = json.loads((ROOT / "sources.lock.json").read_bytes())
        self.out = Path(self.temp.name) / "outputs"
        self.out.mkdir()
        self.write_lock()

    def write_lock(self):
        (self.root / "sources.lock.json").write_bytes(g.base.encode(self.lock))

    def change_source(self, identifier, change):
        item = next(i for i in self.lock["sources"] if i["id"] == identifier)
        path = self.root / item["path"]
        original = path.read_bytes()
        changed = change(original)
        self.assertNotEqual(original, changed)
        path.write_bytes(changed)
        item["sha256"] = g.base.sha(changed)

    def test_offline_determinism_and_committed_outputs(self):
        with patch.object(g.urllib.request, "urlopen", side_effect=AssertionError("network")):
            outputs = g.generate(self.root)
            self.assertEqual(outputs, g.generate(self.root))
        for name, body in outputs.items():
            self.assertEqual(body, (ROOT.parents[2] / "internal/vbadb/builtin" / name).read_bytes())
        data = json.loads(outputs[g.DATA_NAME])
        typ = data["types"][0]
        self.assertEqual((len(typ["methods"]), len(typ["properties"]), len(data["constants"])), (6, 6, 8))
        self.assertEqual((typ["source"], typ["confidence"]), ("xlflow", "curated"))
        self.assertFalse({"default_member", "collection", "aliases"} & set(typ))
        self.assertEqual(data["progids"], {"ADODB.Stream": "ADODB.Stream"})
        read = next(m for m in typ["methods"] if m["name"] == "Read")
        self.assertEqual(read["parameters"], [{"name": "NumBytes", "type": "Long", "optional": True}])
        self.assertNotIn("default", read["parameters"][0])

    def test_invalid_bundle_preserves_both_sentinels(self):
        original = copy.deepcopy(self.lock)
        modes = ("tamper", "missing", "license missing", "license tamper rehashed", "revision",
                 "ownership", "path escape", "source duplicate", "source omitted", "attribution",
                 "profile", "unknown field", "member duplicate", "member kind", "type", "return",
                 "optional", "optional integer", "readonly", "evidence empty", "evidence string",
                 "evidence blank", "evidence missing", "cpp syntax", "parameter table",
                 "html unknown tag", "html unknown attribute", "html unbalanced", "html duplicate row",
                 "html extra cell", "html numeric expression", "html value conflict", "html duplicate table",
                 "enum crosscheck", "enum crosscheck syntax", "progid", "wrong Size",
                 "html processing instruction", "html cdata")
        for mode in modes:
            with self.subTest(mode=mode):
                shutil.rmtree(self.root / "inputs")
                shutil.copytree(ROOT / "inputs", self.root / "inputs")
                self.lock = copy.deepcopy(original)
                method = next(m for m in self.lock["members"] if m["name"] == "WriteText")
                item = self.lock["sources"][0]
                if mode == "tamper": (self.root / item["path"]).write_bytes(b"tampered")
                elif mode == "missing": (self.root / item["path"]).unlink()
                elif mode == "license missing": self.lock["sources"].pop(0)
                elif mode == "license tamper rehashed": self.change_source("license-0", lambda b: b + b"changed")
                elif mode == "revision": item["revision"] = "0" * 40
                elif mode == "ownership": self.lock["sources"][-1]["source_path"] = "wrong.md"
                elif mode == "path escape": item["path"] = "../outside"
                elif mode == "source duplicate": self.lock["sources"].append(copy.deepcopy(item))
                elif mode == "source omitted": self.lock["sources"].pop()
                elif mode == "attribution": self.lock["attribution"].popitem()
                elif mode == "profile": self.lock["applicability"] = "ADODB 2.5 LCID 0"
                elif mode == "unknown field": self.lock["default_member"] = "Item"
                elif mode == "member duplicate": self.lock["members"][0] = copy.deepcopy(method)
                elif mode == "member kind": method["category"] = "events"
                elif mode == "type": method["parameters"][0]["type"] = "Variant"
                elif mode == "return": method["return_type"] = "String"
                elif mode == "optional": method["parameters"][1]["optional"] = False
                elif mode == "optional integer": method["parameters"][1]["optional"] = 1
                elif mode == "readonly": method["read_only"] = True
                elif mode == "evidence empty": method["evidence"] = []
                elif mode == "evidence string": method["evidence"] = "x"
                elif mode == "evidence blank": method["evidence"] = [" "]
                elif mode == "evidence missing": method["evidence"] = ["not in any selected source"]
                elif mode == "cpp syntax": self.change_source("declarations", lambda b: b.replace(b"BSTR _Data_", b"BSTR *Data"))
                elif mode == "parameter table": self.change_source("WriteText", lambda b: b.replace(b"Optional.", b"Required."))
                elif mode == "html unknown tag": self.change_source("StreamReadEnum", lambda b: b.replace(b"<strong>", b"<script>").replace(b"</strong>", b"</script>"))
                elif mode == "html unknown attribute": self.change_source("StreamReadEnum", lambda b: b.replace(b"<table>", b'<table class="unknown">'))
                elif mode == "html unbalanced": self.change_source("StreamReadEnum", lambda b: b.replace(b"</tbody>", b""))
                elif mode == "html duplicate row": self.change_source("StreamReadEnum", lambda b: b.replace(b"adReadLine", b"adReadAll"))
                elif mode == "html extra cell": self.change_source("StreamReadEnum", lambda b: b.replace(b"<td><p>-1</p></td>", b"<td><p>-1</p></td><td><p>extra</p></td>"))
                elif mode == "html numeric expression": self.change_source("StreamReadEnum", lambda b: b.replace(b"<p>-1</p>", b"<p>0-1</p>"))
                elif mode == "html value conflict": self.change_source("StreamReadEnum", lambda b: b.replace(b"<p>-1</p>", b"<p>-3</p>"))
                elif mode == "html duplicate table": self.change_source("StreamReadEnum", lambda b: b + b[b.index(b"<table>"):b.index(b"</table>") + 8])
                elif mode == "enum crosscheck": self.change_source("net-StreamReadEnum", lambda b: b.replace(b"-1", b"-3"))
                elif mode == "enum crosscheck syntax": self.change_source("net-StreamReadEnum", lambda b: b + b"unparsed expression\n")
                elif mode == "progid": self.change_source("constructor", lambda b: b.replace(b"ADODB.Stream", b"ADODB.Connection"))
                elif mode == "wrong Size": self.change_source("size", lambda b: b.replace(b"Size property (ADO stream)", b"Size property (ADO parameter)"))
                elif mode == "html processing instruction": self.change_source("StreamReadEnum", lambda b: b.replace(b"<table>", b"<table><?unexpected ignored?>"))
                elif mode == "html cdata": self.change_source("StreamReadEnum", lambda b: b.replace(b"<table>", b"<table><![CDATA[unexpected ignored]]>"))
                self.write_lock()
                for name in (g.DATA_NAME, g.PROVENANCE_NAME): (self.out / name).write_bytes(b"existing sentinel " + name.encode())
                result = subprocess.run([sys.executable, str(ROOT / "generate.py"), "generate", "--inputs", str(self.root), "--output", str(self.out)], capture_output=True)
                self.assertNotEqual(result.returncode, 0, mode)
                self.assertIn(b"portable ADODB.Stream catalog:", result.stderr)
                for name in (g.DATA_NAME, g.PROVENANCE_NAME):
                    self.assertEqual((self.out / name).read_bytes(), b"existing sentinel " + name.encode())

    def test_duplicate_json_keys_rejected(self):
        path = self.root / "sources.lock.json"
        path.write_bytes(path.read_bytes().replace(b'"schema_version": 1', b'"schema_version": 1, "schema_version": 1'))
        with self.assertRaisesRegex(g.InvalidInput, "duplicate JSON key"):
            g.generate(self.root)

    def test_startup_and_late_generator_drift_rejected(self):
        with patch.object(g, "GENERATOR_SHA256", "0" * 64):
            with self.assertRaisesRegex(g.InvalidInput, "startup snapshot"):
                g.generate(self.root)
        original = g.validate_member
        def late_drift(*args):
            result = original(*args)
            g.GENERATOR_SHA256 = "0" * 64
            return result
        try:
            with patch.object(g, "validate_member", side_effect=late_drift):
                with self.assertRaisesRegex(g.InvalidInput, "startup snapshot"):
                    g.generate(self.root)
        finally:
            g.GENERATOR_SHA256 = g.base.sha((ROOT / "generate.py").read_bytes())

    def test_lock_identity_uses_exact_parsed_bytes(self):
        raw = (self.root / "sources.lock.json").read_bytes()
        original = g.validate_member
        def replace_later(*args):
            (self.root / "sources.lock.json").write_bytes(b"replaced after parse")
            return original(*args)
        with patch.object(g, "validate_member", side_effect=replace_later):
            provenance = json.loads(g.generate(self.root)[g.PROVENANCE_NAME])
        self.assertEqual(provenance["source_lock_sha256"], g.base.sha(raw))


if __name__ == "__main__":
    unittest.main()
