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
spec = importlib.util.spec_from_file_location("c1", ROOT / "generate.py")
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
            self.assertIn(b"portable Scripting.GetFileName catalog:", result.stderr)
            for name, body in sentinels.items():
                self.assertEqual((output / name).read_bytes(), body)

    def test_positive(self):
        outputs = g.generate(ROOT)
        for name, body in outputs.items():
            self.assertEqual((ROOT.parents[2] / "internal/vbadb/builtin" / name).read_bytes(), body)
        data = json.loads(outputs[g.DATA_NAME])
        self.assertEqual(data["constants"], [])
        self.assertEqual(data["types"], [{"name": "Scripting.FileSystemObject", "library": "Scripting", "source": "xlflow",
                                       "confidence": "curated", "methods": [{"name": "GetFileName", "return_type": "String", "parameters": [{"name": "pathspec", "type": "Variant"}]}]}])
        self.assertIn("provided path string", g.PRIMARY_METHOD)
        self.assertIn("returns a zero-length string", g.PRIMARY_METHOD)

    def test_closed_method_and_owner(self):
        changes = [
            ("method", lambda s: s + "<?probe x?>"),
            ("method", lambda s: s + "<![CDATA[x]]>"),
            ("method", lambda s: s + "<!-- comment -->"),
            ("method", lambda s: s + "<!DOCTYPE table>"),
            ("method", lambda s: s.replace("| _pathspec_|", '<p unknown="x">path</p>')),
            ("method", lambda s: s + "## Unknown\n"),
            ("method", lambda s: s + s),
            ("method", lambda s: s.replace("_pathspec_)", "_pathspec_, _extra_)")),
            ("method", lambda s: s.replace("| _pathspec_|Required.", "| _pathspec_|Optional.")),
            ("method", lambda s: s.replace("zero-length string", "Long integer")),
            ("method", lambda s: s.split("> [!NOTE]")[0]),
            ("method", lambda s: s.replace("provided path string", "provided path number")),
            ("method", lambda s: s.replace("[FileSystemObject]", "[Folder]")),
            ("method", lambda s: s.replace("**GetFileName**", "**GetFileVersion**")),
            ("method", lambda s: "Unknown syntax.\n" + s),
            ("method", lambda s: ""),
            ("method", lambda s: s.replace("| _pathspec_|Required.", "| _pathspec_|Required String.")),
            ("owner", lambda s: s.replace("**Scripting.FileSystemObject**", "**Other.FileSystemObject**")),
            ("owner", lambda s: s + s),
            ("owner", lambda s: s + "<!-- unknown owner -->"),
        ]
        for identity, change in changes:
            with self.subTest(identity=identity, change=change):
                def mutate(bundle, lock):
                    path = bundle / ("inputs/" + identity + ".txt")
                    before = path.read_text(encoding="utf-8")
                    after = change(before)
                    self.assertNotEqual(before, after)
                    path.write_text(after, encoding="utf-8")
                self.reject(mutate, rehash=True)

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
            "optional": lambda x: x["member"].update(parameters=[{"name": "FileName", "optional": True}]),
            "read-only": lambda x: x["member"].update(read_only=False),
            "integer-bool": lambda x: x["member"].update(read_only=1),
            "evidence": lambda x: x["member"].update(evidence=[]),
            "attribution": lambda x: x.update(attribution={}),
            "false-attribution": lambda x: x["attribution"].update({"MicrosoftDocs/VBA-Docs": "public domain"}),
            "limits": lambda x: x.update(limits=[]),
            "narrow-input": lambda x: x["member"]["parameters"][0].update(type="String"),
            "optional-input": lambda x: x["member"]["parameters"][0].update(optional=True),
            "param-array": lambda x: x["member"]["parameters"][0].update(param_array=True),
            "no-input": lambda x: x["member"].update(parameters=[]),
        }
        for name, mutate in mutations.items():
            with self.subTest(case=name):
                self.reject(lambda bundle, lock: mutate(lock))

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
