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
spec = importlib.util.spec_from_file_location("a2", ROOT / "generate.py")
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
            self.assertIn(b"portable ADODB.Stream.Mode catalog:", result.stderr)
            for name, body in sentinels.items():
                self.assertEqual((output / name).read_bytes(), body)

    def test_positive(self):
        outputs = g.generate(ROOT)
        builtin = ROOT.parents[2] / "internal/vbadb/builtin"
        for name, body in outputs.items():
            self.assertEqual((builtin / name).read_bytes(), body)
        data = json.loads(outputs[g.DATA_NAME])
        self.assertEqual(len(data["constants"]), 9)
        self.assertEqual(data["types"][0]["properties"], [{"name": "Mode", "return_type": "ADODB.ConnectModeEnum"}])
        self.assertEqual(next(c["value"] for c in data["constants"] if c["name"] == "adModeRecursive"), "4194304")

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
            "owner": lambda x: x["member"].update(name="Open"),
            "type": lambda x: x["member"].update(return_type="Long"),
            "optional": lambda x: x["member"].update(parameters=[{"name": "Mode", "optional": True}]),
            "read-only": lambda x: x["member"].update(read_only=True),
            "integer-bool": lambda x: x["member"].update(read_only=0),
            "evidence": lambda x: x["member"].update(evidence=[]),
            "attribution": lambda x: x.update(attribution={}),
            "false-attribution": lambda x: x["attribution"].update({"NetOfficeFw/NetOffice": "public domain"}),
            "limits": lambda x: x.update(limits=[]),
        }
        for name, mutate in mutations.items():
            with self.subTest(case=name):
                self.reject(lambda bundle, lock: mutate(lock))

    def test_enum_structure_and_numbers(self):
        changes = {
            "pi-primary": lambda s: s.replace("<tbody>", "<tbody><?probe x?>", 1),
            "pi-wfc": lambda s: s.replace("Package: **com.ms.wfc.data**", "Package: **com.ms.wfc.data**\n<?probe x?>"),
            "pi-wfc-table": lambda s: s.rsplit("<tbody>", 1)[0] + "<tbody><?probe x?>" + s.rsplit("<tbody>", 1)[1],
            "cdata-wfc-table": lambda s: s.rsplit("<tbody>", 1)[0] + "<tbody><![CDATA[x]]>" + s.rsplit("<tbody>", 1)[1],
            "attribute-wfc": lambda s: s.replace("<td><p>AdoEnums", '<td unknown="x"><p>AdoEnums', 1),
            "cdata": lambda s: s.replace("<tbody>", "<tbody><![CDATA[x]]>", 1),
            "comment": lambda s: s.replace("<tbody>", "<tbody><!-- x -->", 1),
            "declaration": lambda s: s.replace("<tbody>", "<tbody><!DOCTYPE table>", 1),
            "attribute": lambda s: s.replace("<td>", '<td data-unknown="x">', 1),
            "duplicate-attribute": lambda s: s.replace('class="odd"', 'class="odd" class="odd"', 1),
            "unknown-tag": lambda s: s.replace("<strong>", "<unknown>", 1),
            "third-table": lambda s: s + "<table></table>",
            "duplicate-table": lambda s: s.replace("### ADO/WFC equivalent", "<table></table>\n### ADO/WFC equivalent"),
            "unknown-section": lambda s: s + "\n### Unknown\n",
            "duplicate-section": lambda s: s + "\n### ADO/WFC equivalent\n",
            "wrong-wfc": lambda s: s.replace("com.ms.wfc.data", "com.other"),
            "wfc-value": lambda s: s.replace("AdoEnums.ConnectMode.WRITE", "2"),
            "missing-row": lambda s: s.replace("adModeWrite", "adModeRead", 1),
            "expression": lambda s: s.replace("0x400000", "1 &lt;&lt; 22"),
            "unicode": lambda s: s.replace("0x400000", "４１９４３０４"),
            "leading-plus": lambda s: s.replace("0x400000", "+4194304"),
            "leading-zero": lambda s: s.replace("0x400000", "04194304"),
            "overflow": lambda s: s.replace("0x400000", "2147483648"),
            "decimal-instead": lambda s: s.replace("0x400000", "4194304"),
            "vba-hex": lambda s: s.replace("0x400000", "&amp;H400000"),
            "wrong-number": lambda s: s.replace("0x400000", "0x400001"),
        }
        for name, change in changes.items():
            with self.subTest(case=name):
                def mutate(bundle, lock):
                    path = bundle / "inputs/enum.txt"
                    path.write_text(change(path.read_text(encoding="utf-8")), encoding="utf-8")
                self.reject(mutate, rehash=True)

    def test_evidence_cross_checks(self):
        for identity, old, new in [
            ("declarations", "ConnectModeEnum _*pMode_", "Long _*pMode_"),
            ("mode", "Sets or returns", "Does not return"),
            ("wrapper", "ExecuteEnumPropertySet", "OtherPropertySet"),
            ("net-enum", "adModeRecursive = 4194304", "adModeRecursive = 1 << 22"),
            ("net-enum", "public enum ConnectModeEnum", "public enum Other"),
        ]:
            with self.subTest(identity=identity):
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
