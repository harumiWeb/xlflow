#!/usr/bin/env python3
"""Offline historical-unscoped Scripting.GetFileName curated positive."""
import argparse
import importlib.util
import json
from pathlib import Path

ROOT = Path(__file__).resolve().parent
SPEC = importlib.util.spec_from_file_location("portable_base", ROOT.parent / "generate.py")
base = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(base)
InvalidInput = base.InvalidInput
GENERATOR_SHA256 = base.sha(Path(__file__).read_bytes())
DATA_NAME = "zz-portable-scripting-getfilename.json"
PROVENANCE_NAME = "portable-scripting-getfilename-provenance.json"
APPLICABILITY = "legacy-unscoped-only; no portable reference profile"
SOURCE_SPECS = {
  "method": {
    "id": "method",
    "repository": "MicrosoftDocs/VBA-Docs",
    "revision": "98410e36dbec545ad507cbca370a13c1b948b881",
    "source_path": "Language/Reference/User-Interface-Help/getfilename-method-visual-basic-for-applications.md",
    "source_sha256": "5cc34ac33bfcbb71298500093ffbfd136a96cb09ed997d735a77b9e1151bb184",
    "selection": "reference-v1",
    "path": "inputs/method.txt",
    "sha256": "c5299d289f4ed1d1b9dde12ddfa43237c361de24d08d9707b8b8dc7160c60a54"
  },
  "owner": {
    "id": "owner",
    "repository": "MicrosoftDocs/VBA-Docs",
    "revision": "98410e36dbec545ad507cbca370a13c1b948b881",
    "source_path": "Language/Reference/User-Interface-Help/filesystemobject-object.md",
    "source_sha256": "0b5b43baf0d39ef211f6fc28b00c92676a6bc6212517ddbcc7aee2656a2e970b",
    "selection": "signature-v1",
    "path": "inputs/owner.txt",
    "sha256": "b5806eb5323b1907326e94a652bf2dcd05d2ed834619935abef3a81265f07ffa"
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
  }
}
ATTRIBUTION = {
  "MicrosoftDocs/VBA-Docs": "Microsoft Corporation and contributors. Documentation CC BY 4.0, code MIT; original licenses and notices retained. Selections and metadata projections are modifications; no endorsement implied."
}
MEMBER = {'name': 'GetFileName', 'return_type': 'String', 'parameters': [{'name': 'pathspec', 'type': 'Variant'}]}
PRIMARY_METHOD = '---\ntitle: GetFileName method (Visual Basic for Applications)\nkeywords: vblr6.chm2182053\nf1_keywords:\n- vblr6.chm2182053\nms.assetid: af5ca68f-ec3e-409c-dcb4-75202169ccb8\nms.date: 12/14/2018\nms.localizationpriority: medium\n---\n\n\n# GetFileName method\n\nReturns the last component of a specified path that is not part of the drive specification.\n\n## Syntax\n\n_object_.**GetFileName** (_pathspec_)\n\nThe **GetFileName** method syntax has these parts:\n\n|Part|Description|\n|:-----|:-----|\n| _object_|Required. Always the name of a **[FileSystemObject](filesystemobject-object.md)**.|\n| _pathspec_|Required. The path (absolute or relative) to a specific file.|\n\n## Remarks\n\nThe **GetFileName** method returns a zero-length string ("") if _pathspec_ contains a drive specification only (Example: "C:\\"), otherwise it returns the last component in the path, even if that component is the name of a folder and not a file.\n\n> [!NOTE]\n> The **GetFileName** method works only on the provided path string. It does not attempt to resolve the path, nor does it check for the existence of the specified path.\n'
PRIMARY_OWNER = "---\ntitle: FileSystemObject object\nkeywords: vblr6.chm2181927\nf1_keywords:\n- vblr6.chm2181927\napi_name:\n- Office.FileSystemObject\nms.assetid: 7ad2dad3-c6d8-90a6-77a5-c712da8316f3\nms.date: 11/12/2018\nms.localizationpriority: high\n---\n\n# FileSystemObject object\n\nProvides access to a computer's file system.\n\n## Syntax\n\n**Scripting.FileSystemObject**\n"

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
    # Closed reviewed snapshots include the Remarks and NOTE, not signature-only prose.
    require(sources["method"] == PRIMARY_METHOD, "GetFileName owner/required/return/NOTE source differs")
    require(sources["owner"] == PRIMARY_OWNER, "Scripting FileSystemObject owner syntax differs")


def load_bundle(root):
    raw = (root / "sources.lock.json").read_bytes()
    lock = json.loads(raw, object_pairs_hook=unique_object)
    require(set(lock) == {"schema_version", "applicability", "attribution", "sources", "member", "limits"} and
            type(lock["schema_version"]) is int and lock["schema_version"] == 1 and
            lock["applicability"] == APPLICABILITY, "unknown schema/applicability")
    require(lock["attribution"] == ATTRIBUTION and lock["member"] == MEMBER, "unreviewed attribution/member assertion")
    require(isinstance(lock["limits"], list) and lock["limits"] and
            all(isinstance(v, str) and v.strip() for v in lock["limits"]), "missing limits")
    require(isinstance(lock["sources"], list) and len(lock["sources"]) == 5, "source allowlist differs")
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
    body = base.encode({"types": [{"name": "Scripting.FileSystemObject", "library": "Scripting", "source": "xlflow",
                        "confidence": "curated", "methods": [MEMBER]}], "constants": []})
    provenance = {"catalog_revision": "portable-scripting-c1", "coverage": "partial-positive-only",
                  "generator": "scripts/portable-catalog/scripting-getfilename/generate.py",
                  "generator_sha256": GENERATOR_SHA256, "shared_generator_sha256": base.GENERATOR_SHA256,
                  "source_lock_sha256": lock_hash, "source_lock": lock,
                  "facts": {"member": MEMBER,
                            "argument": "Required pathspec; NOTE says provided path string, but exact COM input type is undeclared. Variant is the existing conservative Tier2 unspecified-type representation, not VT_VARIANT proof.",
                            "return": "String from retained Remarks: returns a zero-length string for a drive-only input.",
                            "omissions": "No readonly/property, optional/default, passing-mode, precise input-type or native/profile qualification assertion."},
                  "output": {"path": DATA_NAME, "sha256": base.sha(body), "members": 1, "constants": 0},
                  "changes": "Selected public owner/syntax/parts/Remarks/NOTE; normalized whitespace and projected conservative curated metadata. No endorsement implied.",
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
        parser.exit(1, "portable Scripting.GetFileName catalog: " + str(error) + "\n")


if __name__ == "__main__":
    main()
