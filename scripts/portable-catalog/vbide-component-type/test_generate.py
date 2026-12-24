#!/usr/bin/env python3
"""Bounded source-contract negatives; every CLI rejection preserves both outputs."""

import importlib.util
import json
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
import unittest

sys.dont_write_bytecode = True
ROOT = Path(__file__).resolve().parent
spec = importlib.util.spec_from_file_location("b2", ROOT / "generate.py")
g = importlib.util.module_from_spec(spec)
spec.loader.exec_module(g)


class Contract(unittest.TestCase):
    def command(self, source, inputs, output):
        return subprocess.run([sys.executable, "-B", str(source), "generate", "--inputs", str(inputs),
                               "--output", str(output)], capture_output=True, check=False)

    def reject(self, mutate, rehash=False):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            bundle = root / "bundle"
            shutil.copytree(ROOT, bundle, ignore=shutil.ignore_patterns("__pycache__"))
            # The copied generator resolves the unchanged shared producer here.
            shutil.copyfile(ROOT.parent / "generate.py", root / "generate.py")
            output = root / "outputs"
            output.mkdir()
            sentinels = {g.DATA_NAME: b"DATA SENTINEL\n", g.PROVENANCE_NAME: b"PROVENANCE SENTINEL\n"}
            for name, body in sentinels.items():
                (output / name).write_bytes(body)
            lock = json.loads((bundle / "sources.lock.json").read_bytes())
            mutate(bundle, lock)
            if rehash:
                # Exercise structure validation independently of the immutable hash gate.
                # This deliberately modified private producer is never a shipping bundle.
                source = (bundle / "generate.py").read_text(encoding="utf-8")
                for item in lock["sources"]:
                    digest = g.base.sha((bundle / item["path"]).read_bytes())
                    source = source.replace(item["sha256"], digest)
                    item["sha256"] = digest
                (bundle / "generate.py").write_text(source, encoding="utf-8")
            (bundle / "sources.lock.json").write_bytes(g.base.encode(lock))
            result = self.command(bundle / "generate.py", bundle, output)
            self.assertNotEqual(result.returncode, 0, result.stdout)
            self.assertIn(b"portable VBComponent.Type catalog:", result.stderr)
            for name, body in sentinels.items():
                self.assertEqual((output / name).read_bytes(), body)

    def test_positive(self):
        outputs = g.generate(ROOT)
        builtin = ROOT.parents[2] / "internal/vbadb/builtin"
        for name, body in outputs.items():
            self.assertEqual((builtin / name).read_bytes(), body)
        data = json.loads(outputs[g.DATA_NAME])
        self.assertEqual(len(data["constants"]), 5)
        self.assertEqual(data["types"][0]["properties"], [{"name": "Type", "return_type": "VBIDE.vbext_ComponentType", "read_only": True}])
        self.assertEqual({c["name"]: c["value"] for c in data["constants"]}, g.VALUES)

    def test_immutable_sources_and_licenses(self):
        for identity in g.SOURCE_SPECS:
            with self.subTest(identity=identity):
                def mutate(bundle, lock):
                    item = next(x for x in lock["sources"] if x["id"] == identity)
                    path = bundle / item["path"]
                    path.write_bytes(path.read_bytes() + b"tampered\n")
                self.reject(mutate)

    def test_lock_assertions(self):
        mutations = {
            "unknown-key": lambda x: x.update(unknown=True),
            "wrong-schema": lambda x: x.update(schema_version=True),
            "scoped": lambda x: x.update(applicability="qualified ADODB"),
            "missing-license": lambda x: x["sources"].pop(0),
            "duplicate-source": lambda x: x["sources"].__setitem__(0, x["sources"][1]),
            "revision": lambda x: x["sources"][0].update(revision="0" * 40),
            "raw-hash": lambda x: x["sources"][0].update(source_sha256="0" * 64),
            "selection": lambda x: x["sources"][0].update(selection="guess"),
            "path": lambda x: x["sources"][0].update(path="../escape"),
            "owner": lambda x: x["member"].update(name="Remove"),
            "type": lambda x: x["member"].update(return_type="Long"),
            "optional": lambda x: x["member"].update(parameters=[{"name": "Mode", "optional": True}]),
            "read-only": lambda x: x["member"].update(read_only=False),
            "integer-bool": lambda x: x["member"].update(read_only=1),
            "evidence": lambda x: x["member"].update(evidence=[]),
            "attribution": lambda x: x.update(attribution={}),
            "false-attribution": lambda x: x["attribution"].update({"NetOfficeFw/NetOffice": "public domain"}),
            "limits": lambda x: x.update(limits=[]),
        }
        for name, mutate in mutations.items():
            with self.subTest(case=name):
                self.reject(lambda bundle, lock: mutate(lock))

    def test_four_role_tables_and_directives(self):
        changes = {
            "pi": lambda s: s + "<?probe x?>",
            "cdata": lambda s: s + "<![CDATA[x]]>",
            "comment": lambda s: s + "<!-- x -->",
            "declaration": lambda s: s + "<!DOCTYPE table>",
            "attribute": lambda s: s.replace("**vbext_ct_MSForm**", '<p unknown="x">vbext_ct_MSForm</p>'),
            "unknown-section": lambda s: s + "## Unknown\n",
            "duplicate-section": lambda s: s + "# Type\n",
            "extra-table": lambda s: s + "|Constant|Value|Description|\n|:-----|:-----|:-----|\n|**Other**|1|x|\n",
            "indented-extra-table": lambda s: s + " |Constant|Value|Description|\n",
            "unknown-text": lambda s: s + "Unknown object semantics.\n",
            "missing-component-role": lambda s: s.replace("[VBComponent]", "[Other]", 1),
            "duplicate-component-role": lambda s: s.replace("[Reference]", "[VBComponent]", 1),
            "window-value": lambda s: s.replace("vbext_wt_MainWindow**|12", "vbext_wt_MainWindow**|13"),
            "reference-value": lambda s: s.replace("vbext_rk_Project**|1", "vbext_rk_Project**|2"),
            "project-value": lambda s: s.replace("vbext_pt_HostProject**|100", "vbext_pt_HostProject**|101"),
            "duplicate-row": lambda s: s.replace("vbext_ct_Document", "vbext_ct_MSForm"),
            "unknown-row": lambda s: s.replace("vbext_ct_Document", "vbext_ct_Unknown"),
            "expression": lambda s: s.replace("vbext_ct_MSForm**|3", "vbext_ct_MSForm**|1+2"),
            "unicode": lambda s: s.replace("vbext_ct_MSForm**|3", "vbext_ct_MSForm**|３"),
            "leading-plus": lambda s: s.replace("vbext_ct_MSForm**|3", "vbext_ct_MSForm**|+3"),
            "leading-zero": lambda s: s.replace("vbext_ct_MSForm**|3", "vbext_ct_MSForm**|03"),
            "overflow": lambda s: s.replace("vbext_ct_MSForm**|3", "vbext_ct_MSForm**|2147483648"),
            "wrong-value": lambda s: s.replace("vbext_ct_MSForm**|3", "vbext_ct_MSForm**|4"),
            "writable": lambda s: s.replace("Read-only.", "Read/write.", 1),
        }
        for name, change in changes.items():
            with self.subTest(case=name):
                def mutate(bundle, lock):
                    path = bundle / "inputs/type.txt"
                    original = path.read_text(encoding="utf-8")
                    changed = change(original)
                    self.assertNotEqual(original, changed)
                    path.write_text(changed, encoding="utf-8")
                self.reject(mutate, rehash=True)

    def test_getter_owner_and_enum(self):
        for identity, old, new in [
            ("getter", "_VBComponent_Old", "_VBProject_Old"),
            ("getter", "Enums.vbext_ComponentType Type", "Enums.Other Type"),
            ("getter", "get", "set"),
            ("getter", 'this, "Type"', 'this, "Other"'),
            ("enum", "vbext_ct_MSForm = 3", "vbext_ct_MSForm = 1 + 2"),
            ("enum", "public enum vbext_ComponentType", "public enum Other"),
        ]:
            with self.subTest(identity=identity, old=old):
                def mutate(bundle, lock):
                    path = bundle / ("inputs/" + identity + ".txt")
                    text = path.read_text(encoding="utf-8")
                    self.assertIn(old, text)
                    path.write_text(text.replace(old, new), encoding="utf-8")
                self.reject(mutate, rehash=True)

    def test_generator_drift(self):
        for assignment in ('GENERATOR_SHA256 = "' + "0" * 64 + '"',
                           'base.GENERATOR_SHA256 = "' + "0" * 64 + '"'):
            with self.subTest(assignment=assignment):
                def mutate(bundle, lock):
                    path = bundle / "generate.py"
                    text = path.read_text(encoding="utf-8")
                    path.write_text(text.replace('if __name__ == "__main__":',
                                                 assignment + '\nif __name__ == "__main__":'), encoding="utf-8")
                self.reject(mutate)
        original = g.GENERATOR_SHA256
        try:
            g.GENERATOR_SHA256 = "0" * 64
            with self.assertRaises(g.InvalidInput):
                g.generate(ROOT)
        finally:
            g.GENERATOR_SHA256 = original
        original = g.base.GENERATOR_SHA256
        try:
            g.base.GENERATOR_SHA256 = "0" * 64
            with self.assertRaises(g.InvalidInput):
                g.generate(ROOT)
        finally:
            g.base.GENERATOR_SHA256 = original


if __name__ == "__main__":
    unittest.main()
