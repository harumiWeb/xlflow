#!/usr/bin/env python3
"""Offline historical-unscoped VBProject.FileName curated positive metadata."""
import argparse
import importlib.util
import json
from pathlib import Path
import re

ROOT = Path(__file__).resolve().parent
SPEC = importlib.util.spec_from_file_location("portable_base", ROOT.parent / "generate.py")
base = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(base)
InvalidInput = base.InvalidInput
GENERATOR_SHA256 = base.sha(Path(__file__).read_bytes())
DATA_NAME = "zz-portable-vbide-project-filename.json"
PROVENANCE_NAME = "portable-vbide-project-filename-provenance.json"
APPLICABILITY = "legacy-unscoped-only; no portable reference profile"
SOURCE_SPECS = {
  "props": {
    "id": "props",
    "repository": "MicrosoftDocs/VBA-Docs",
    "revision": "98410e36dbec545ad507cbca370a13c1b948b881",
    "source_path": "Language/Reference/Visual-Basic-Add-in-Model/properties-visual-basic-add-in-model.md",
    "source_sha256": "0be05d147ce2e5d928945d9a8c9daa8f13e043402ffe39d65cca0861d5c1e611",
    "selection": "b3-filename-section-v1",
    "path": "inputs/props.txt",
    "sha256": "7341051089d535c4427579652c6f88e5ca1a22e2ba73d1dd13a74f15522065cc"
  },
  "objects": {
    "id": "objects",
    "repository": "MicrosoftDocs/VBA-Docs",
    "revision": "98410e36dbec545ad507cbca370a13c1b948b881",
    "source_path": "Language/Reference/Visual-Basic-Add-in-Model/objects-visual-basic-add-in-model.md",
    "source_sha256": "097063f42b434f61ea9a3e550eee673a647f1804c688a07d065a8c49120df1ba",
    "selection": "b3-vbproject-section-v1",
    "path": "inputs/objects.txt",
    "sha256": "571888ea09de0f6a9dc3de4840e92a9cbb0cd1a662df82aeca9f3bcd3cbdcabf"
  },
  "project": {
    "id": "project",
    "repository": "NetOfficeFw/NetOffice",
    "revision": "193ef43d3185c93a82a197e9f773b1f130e3d53c",
    "source_path": "Source/VBIDE/DispatchInterfaces/_VBProject.cs",
    "source_sha256": "f2990370b7f99203ab4eb09f7a3b2f5a4fed91194ec2d2c51fd6c6d7d67f25f1",
    "selection": "b3-project-getter-v1",
    "path": "inputs/project.txt",
    "sha256": "fb31a40551b8ca51cabff9ce2ea47d46e1e8d33c9c86a351bded31a1621d4baa"
  },
  "project-old": {
    "id": "project-old",
    "repository": "NetOfficeFw/NetOffice",
    "revision": "193ef43d3185c93a82a197e9f773b1f130e3d53c",
    "source_path": "Source/VBIDE/DispatchInterfaces/_VBProject_Old.cs",
    "source_sha256": "00b4e622eaab06eeda4aecdc7f751db4b28212c990c175ba25a3d4884eb29a53",
    "selection": "b3-owner-chain-v1",
    "path": "inputs/project-old.txt",
    "sha256": "707ba6baf48a23c1465d2387edeab9b0c9d7f0bc710df452d285ce3ae137d43c"
  },
  "project-class": {
    "id": "project-class",
    "repository": "NetOfficeFw/NetOffice",
    "revision": "193ef43d3185c93a82a197e9f773b1f130e3d53c",
    "source_path": "Source/VBIDE/Classes/VBProject.cs",
    "source_sha256": "f61cffd1b6d8f0f7b7152cdf7b9fe058a30dae1ae3e07460aae642076c5424a8",
    "selection": "b3-owner-chain-v1",
    "path": "inputs/project-class.txt",
    "sha256": "4c77f9c10b120c6ccf0cc968b3283d7c20e110f715af5f366260333a6906c5e9"
  },
  "license-0": {
    "id": "license-0",
    "repository": "MicrosoftDocs/VBA-Docs",
    "revision": "98410e36dbec545ad507cbca370a13c1b948b881",
    "source_path": "LICENSE",
    "source_sha256": "8b4b326e154373693cfa6db9b3a77b26c45e1b269c140d20f945e7460cc6c6ea",
    "selection": "license-v1",
    "path": "inputs/license-0.txt",
    "sha256": "3f01bc9e1fb76a8b9a3302648ffe5aa69b979852b43a418bf9a242e412236991"
  },
  "license-1": {
    "id": "license-1",
    "repository": "MicrosoftDocs/VBA-Docs",
    "revision": "98410e36dbec545ad507cbca370a13c1b948b881",
    "source_path": "LICENSE-CODE",
    "source_sha256": "91f7258203fd43ba6d6f7f72b644eaedee9e3430f035c053beb6f34052f045e2",
    "selection": "license-v1",
    "path": "inputs/license-1.txt",
    "sha256": "72f3485b222651683a05737bf04c2382f6cb5326c1564d7eda54e31ef7e7a5a0"
  },
  "license-2": {
    "id": "license-2",
    "repository": "MicrosoftDocs/VBA-Docs",
    "revision": "98410e36dbec545ad507cbca370a13c1b948b881",
    "source_path": "ThirdPartyNotices",
    "source_sha256": "6a5ea4e4109b59cad5db1436cb1a1e5e4b001cc8c83909d81167caf7c556d683",
    "selection": "license-v1",
    "path": "inputs/license-2.txt",
    "sha256": "6a5ea4e4109b59cad5db1436cb1a1e5e4b001cc8c83909d81167caf7c556d683"
  },
  "license-3": {
    "id": "license-3",
    "repository": "NetOfficeFw/NetOffice",
    "revision": "193ef43d3185c93a82a197e9f773b1f130e3d53c",
    "source_path": "LICENSE.txt",
    "source_sha256": "129ba7f813549405e2b8d2691cbe88ce3a71b607b25342e867c9d50f3259289b",
    "selection": "license-v1",
    "path": "inputs/license-3.txt",
    "sha256": "129ba7f813549405e2b8d2691cbe88ce3a71b607b25342e867c9d50f3259289b"
  }
}
ATTRIBUTION = {
  "MicrosoftDocs/VBA-Docs": "Microsoft Corporation and contributors. Documentation CC BY 4.0, code MIT; original licenses and notices retained. Selections and metadata projections are modifications; no endorsement implied.",
  "NetOfficeFw/NetOffice": "Sebastian Lange and Jozef Izso. MIT; original copyright and permission notice retained. Reviewed public owner/getter/inheritance snippets only; selection and projection are modifications; no endorsement implied."
}
MEMBER = {'name': 'FileName', 'return_type': 'String', 'parameters': [], 'read_only': True}
PRIMARY_FILENAME = '## FileName\n\nReturns the full path name of the project file or host document.\n\n### Syntax\n\n_object_.**Filename**\n\nThe _object_ placeholder represents an [object expression](../../Glossary/vbe-glossary.md#object-expression) that evaluates to an object in the **Applies To** list.\n\n### Remarks\n\nProjects have no name other than the file name. The path name returned is always provided as an absolute path (for example, "c:\\projects\\myproject.vba"), even if it is shown as a relative path (such as "..\\projects\\myproject.vba").\n'
PRIMARY_PROJECT = '## VBProject\n\nRepresents a [project](../../Glossary/vbe-glossary.md#project).\n\n### Remarks\n\nUse the **VBProject** object to set [properties](../../Glossary/vbe-glossary.md#property) for the project, and to access the **[VBComponents](collections-visual-basic-add-in-model.md#vbcomponents)** and **[References](collections-visual-basic-add-in-model.md#references)** collections.\n'

def require(condition, message):
    if not condition:
        raise InvalidInput(message)


def unique_object(pairs):
    result = {}
    for key, value in pairs:
        require(key not in result, "duplicate JSON key")
        result[key] = value
    return result


def verify_generators():
    require(base.sha(Path(__file__).read_bytes()) == GENERATOR_SHA256, "generator changed after startup")
    base.verify_generator_snapshot()



def validate_facts(sources):
    # The selected primary prose is a closed snapshot, not a generic Markdown parser.
    require(sources["props"] == PRIMARY_FILENAME, "primary FileName syntax/text differs")
    require(sources["objects"] == PRIMARY_PROJECT, "primary VBProject context differs")
    require(re.fullmatch(r'namespace NetOffice\.VBIDEApi\npublic class _VBProject : _VBProject_Old\n'
                        r'public string FileName\s*\{\s*get\s*\{\s*'
                        r'return Factory\.ExecuteStringPropertyGet\(this, "FileName"\);\s*\}\s*\}\n',
                        sources["project"]), "VBProject owner/String/get-only declaration differs")
    require(sources["project-class"] == "namespace NetOffice.VBIDEApi\npublic class VBProject : _VBProject\n",
            "public project class ownership differs")
    require(sources["project-old"] == "namespace NetOffice.VBIDEApi\npublic class _VBProject_Old : _ProjectTemplate\n",
            "inherited project declaration differs")

def load_bundle(root):
    raw = (root / "sources.lock.json").read_bytes()
    lock = json.loads(raw, object_pairs_hook=unique_object)
    require(set(lock) == {"schema_version", "applicability", "attribution", "sources", "member", "limits"} and
            type(lock["schema_version"]) is int and lock["schema_version"] == 1 and
            lock["applicability"] == APPLICABILITY, "unknown schema/applicability")
    require(lock["attribution"] == ATTRIBUTION and lock["member"] == MEMBER and
            type(lock["member"]["read_only"]) is bool, "unreviewed attribution/member assertion")
    require(isinstance(lock["limits"], list) and lock["limits"] and
            all(isinstance(v, str) and v.strip() for v in lock["limits"]), "missing limits")
    require(isinstance(lock["sources"], list) and len(lock["sources"]) == 9, "source allowlist differs")
    sources = {}
    for item in lock["sources"]:
        require(isinstance(item, dict) and item.get("id") in SOURCE_SPECS and
                item == SOURCE_SPECS[item["id"]] and item["id"] not in sources, "unreviewed source/license/identity/selection")
        data = base.confined(root, item["path"]).read_bytes()
        require(base.sha(data) == item["sha256"], "input digest mismatch")
        sources[item["id"]] = data.decode("utf-8-sig")
    require(set(sources) == set(SOURCE_SPECS), "missing source/license")
    return lock, base.sha(raw), sources


def generate(root):
    verify_generators()
    lock, lock_hash, sources = load_bundle(root)
    validate_facts(sources)
    body = base.encode({"types": [{"name": "VBIDE.VBProject", "library": "VBIDE", "source": "xlflow",
                        "confidence": "curated", "properties": [{"name": "FileName", "return_type": "String", "read_only": True}]}],
                        "constants": []})
    provenance = {"catalog_revision": "portable-vbide-b3", "coverage": "partial-positive-only",
                  "generator": "scripts/portable-catalog/vbide-project-filename/generate.py",
                  "generator_sha256": GENERATOR_SHA256, "shared_generator_sha256": base.GENERATOR_SHA256,
                  "source_lock_sha256": lock_hash, "source_lock": lock,
                  "facts": {"member": MEMBER,
                            "primary": "Project/host-document path meaning and no-argument syntax; Applies To not enumerated.",
                            "public_declarations": "VBProject ownership/inheritance, String and get-only from pinned NetOffice; no native qualification."},
                  "output": {"path": DATA_NAME, "sha256": base.sha(body), "members": 1, "constants": 0},
                  "changes": "Selected public prose and owner/getter/inheritance; normalized whitespace; projected curated metadata. No endorsement implied.",
                  "limits": lock["limits"]}
    verify_generators()
    return {DATA_NAME: body, PROVENANCE_NAME: base.encode(provenance)}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("command", choices=("generate", "check"))
    parser.add_argument("--inputs", type=Path, default=ROOT)
    parser.add_argument("--output", type=Path, default=ROOT.parents[2] / "internal/vbadb/builtin")
    args = parser.parse_args()
    try:
        outputs = generate(args.inputs)
        for name, body in outputs.items():
            if args.command == "check":
                require((args.output / name).read_bytes() == body, "stale output: " + name)
            else:
                base.atomic_write(args.output / name, body)
            print(base.sha(body), name)
    except (InvalidInput, OSError, ValueError, KeyError, TypeError) as error:
        parser.exit(1, "portable VBProject.FileName catalog: " + str(error) + "\n")


if __name__ == "__main__":
    main()
