#!/usr/bin/env python3
"""Offline curated VBIDE components; historical unscoped compatibility only."""

import argparse
import copy
import importlib.util
import json
from pathlib import Path
import re
import urllib.request

ROOT = Path(__file__).resolve().parent
SPEC = importlib.util.spec_from_file_location("portable_base", ROOT.parent / "generate.py")
base = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(base)
InvalidInput = base.InvalidInput
GENERATOR_SHA256 = base.sha(Path(__file__).read_bytes())
DATA_NAME = "zz-portable-vbide-components.json"
PROVENANCE_NAME = "portable-vbide-components-provenance.json"
APPLICABILITY = "legacy-unscoped-only; no portable reference profile"
LEGACY_SHA256 = "e3eec698b5373e55a6fd84bd7666c44f6e54e683e00fd899b2ab25bcb3679452"
# Fixed raw/selected identities form the narrow reviewed selector allowlist.
SOURCE_SPECS = {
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
    },
    "Import": {
        "id": "Import",
        "repository": "MicrosoftDocs/VBA-Docs",
        "revision": "98410e36dbec545ad507cbca370a13c1b948b881",
        "source_path": "Language/Reference/User-Interface-Help/import-method-vba-add-in-object-model.md",
        "source_sha256": "31bb888ce7169026db58cb6169ad299d72ca13c41cc31fbe5a4125feb7617ba1",
        "selection": "signature-v1",
        "path": "inputs/Import.txt",
        "sha256": "99e9a3a9eef0eec270d00bee7def4dc19dd41b7e863365f1522356ed1c33caed"
    },
    "Export": {
        "id": "Export",
        "repository": "MicrosoftDocs/VBA-Docs",
        "revision": "98410e36dbec545ad507cbca370a13c1b948b881",
        "source_path": "Language/Reference/User-Interface-Help/export-method-vba-add-in-object-model.md",
        "source_sha256": "7dcdf8c6c49935b03cc12574f1c79bf7519387773b953d02911b07a5819f2418",
        "selection": "signature-v1",
        "path": "inputs/Export.txt",
        "sha256": "43bed0f60ad490346de5fcfd88ef1fddd60057b02d259c9d6451e5b60a8d9590"
    },
    "Count": {
        "id": "Count",
        "repository": "MicrosoftDocs/VBA-Docs",
        "revision": "98410e36dbec545ad507cbca370a13c1b948b881",
        "source_path": "Language/Reference/Visual-Basic-Add-in-Model/properties-visual-basic-add-in-model.md",
        "source_sha256": "0be05d147ce2e5d928945d9a8c9daa8f13e043402ffe39d65cca0861d5c1e611",
        "selection": "section-v1",
        "path": "inputs/Count.txt",
        "section": "Count",
        "sha256": "89a701da322ed78b6d17b4fd30a0f8c8f2673dde37146db5c6aad39f25ffb184"
    },
    "getter": {
        "id": "getter",
        "repository": "MicrosoftDocs/VBA-Docs",
        "revision": "98410e36dbec545ad507cbca370a13c1b948b881",
        "source_path": "Language/Reference/Visual-Basic-Add-in-Model/properties-visual-basic-add-in-model.md",
        "source_sha256": "0be05d147ce2e5d928945d9a8c9daa8f13e043402ffe39d65cca0861d5c1e611",
        "selection": "section-v1",
        "path": "inputs/getter.txt",
        "section": "VBComponents",
        "sha256": "3b66e57d18e126db62c4541a87cf5b884e2c0ceebd23e9a22fec6f3e299c0d16"
    },
    "collection": {
        "id": "collection",
        "repository": "MicrosoftDocs/VBA-Docs",
        "revision": "98410e36dbec545ad507cbca370a13c1b948b881",
        "source_path": "Language/Reference/Visual-Basic-Add-in-Model/collections-visual-basic-add-in-model.md",
        "source_sha256": "edf0835a853b15f7f166f8e67019bb5d93c5f6bdead54773e177fe85b7bd614b",
        "selection": "section-v1",
        "path": "inputs/collection.txt",
        "section": "VBComponents",
        "sha256": "7863e70c042eca3c3ae1935ac51741acc301b429cfeca49ef86ae1c70c4c61c9"
    },
    "component": {
        "id": "component",
        "repository": "MicrosoftDocs/VBA-Docs",
        "revision": "98410e36dbec545ad507cbca370a13c1b948b881",
        "source_path": "Language/Reference/Visual-Basic-Add-in-Model/objects-visual-basic-add-in-model.md",
        "source_sha256": "097063f42b434f61ea9a3e550eee673a647f1804c688a07d065a8c49120df1ba",
        "selection": "section-v1",
        "path": "inputs/component.txt",
        "section": "VBComponent",
        "sha256": "85703e8c558a310a018d8ddd98c6d0c68be2785526520b47f0710e5250fd013d"
    },
    "class-component": {
        "id": "class-component",
        "repository": "NetOfficeFw/NetOffice",
        "revision": "193ef43d3185c93a82a197e9f773b1f130e3d53c",
        "source_path": "Source/VBIDE/Classes/VBComponent.cs",
        "source_sha256": "904fef77fa4b8d5f05379701e0b76229536773800af5a3d6ba324281f7c23f35",
        "selection": "wrapper-v1",
        "path": "inputs/class-component.txt",
        "owner": "VBComponent",
        "declaration": "public class VBComponent : _VBComponent",
        "members": "",
        "sha256": "e0b8e52828d6a2d1bc1036a51d36e7d3b40d316e178f6fb0119f75b2ca66cc05"
    },
    "interface-component": {
        "id": "interface-component",
        "repository": "NetOfficeFw/NetOffice",
        "revision": "193ef43d3185c93a82a197e9f773b1f130e3d53c",
        "source_path": "Source/VBIDE/DispatchInterfaces/_VBComponent.cs",
        "source_sha256": "446fa8b0c1b66563ef35458728147e8fc0f255317f9390abee47bc654f65c0cd",
        "selection": "wrapper-v1",
        "path": "inputs/interface-component.txt",
        "owner": "_VBComponent",
        "declaration": "public class _VBComponent : _VBComponent_Old",
        "members": "",
        "sha256": "b163a512c1f69c30b63f0d053bd6fbd46531898f33747e8ebd787359e9ee5e97"
    },
    "old-component": {
        "id": "old-component",
        "repository": "NetOfficeFw/NetOffice",
        "revision": "193ef43d3185c93a82a197e9f773b1f130e3d53c",
        "source_path": "Source/VBIDE/DispatchInterfaces/_VBComponent_Old.cs",
        "source_sha256": "75a34869918f94117b8d3351e6fa0249634ef56798736b32690350d9889ec769",
        "selection": "wrapper-v1",
        "path": "inputs/old-component.txt",
        "owner": "_VBComponent_Old",
        "declaration": "public class _VBComponent_Old : COMObject",
        "members": "Export",
        "sha256": "596698e9ed41f158edb898f02bbf761a72d53d68927800347ea14ae91cb5a9ff"
    },
    "class-components": {
        "id": "class-components",
        "repository": "NetOfficeFw/NetOffice",
        "revision": "193ef43d3185c93a82a197e9f773b1f130e3d53c",
        "source_path": "Source/VBIDE/Classes/VBComponents.cs",
        "source_sha256": "9e987ca7d0eca083a32d79831bb97dc6d96d5831f98e842f408192849f006abc",
        "selection": "wrapper-v1",
        "path": "inputs/class-components.txt",
        "owner": "VBComponents",
        "declaration": "public class VBComponents : _VBComponents",
        "members": "",
        "sha256": "b2572bb08304d75b29fcf9cba1d70f1361cc9d40a97c6a8bb74e67b268be312b"
    },
    "interface-components": {
        "id": "interface-components",
        "repository": "NetOfficeFw/NetOffice",
        "revision": "193ef43d3185c93a82a197e9f773b1f130e3d53c",
        "source_path": "Source/VBIDE/DispatchInterfaces/_VBComponents.cs",
        "source_sha256": "d6a4518319994f3b079a48c49d6a0c8d27c8f77544d93e778e7d512f8d8b2597",
        "selection": "wrapper-v1",
        "path": "inputs/interface-components.txt",
        "owner": "_VBComponents",
        "declaration": "public class _VBComponents : _VBComponents_Old",
        "members": "",
        "sha256": "0c88d5d1956e21c176978f8ed8b596371215513858db121250bf3d339714e99e"
    },
    "old-components": {
        "id": "old-components",
        "repository": "NetOfficeFw/NetOffice",
        "revision": "193ef43d3185c93a82a197e9f773b1f130e3d53c",
        "source_path": "Source/VBIDE/DispatchInterfaces/_VBComponents_Old.cs",
        "source_sha256": "6fb17872127d8684453d3f41d6025a5ac735c68888bef4884bd825c137f5b100",
        "selection": "wrapper-v1",
        "path": "inputs/old-components.txt",
        "owner": "_VBComponents_Old",
        "declaration": "public class _VBComponents_Old : COMObject, IEnumerableProvider<NetOffice.VBIDEApi.VBComponent>",
        "members": "Count,Import",
        "sha256": "b7f379810271c4706ade4cc4169976822e129ac0983df12777afdcb9471adc10"
    },
    "class-project": {
        "id": "class-project",
        "repository": "NetOfficeFw/NetOffice",
        "revision": "193ef43d3185c93a82a197e9f773b1f130e3d53c",
        "source_path": "Source/VBIDE/Classes/VBProject.cs",
        "source_sha256": "f61cffd1b6d8f0f7b7152cdf7b9fe058a30dae1ae3e07460aae642076c5424a8",
        "selection": "wrapper-v1",
        "path": "inputs/class-project.txt",
        "owner": "VBProject",
        "declaration": "public class VBProject : _VBProject",
        "members": "",
        "sha256": "561abdc5d714769d0cdfcde3692d980622ebe6a193b14481f51afde3fa7b708c"
    },
    "interface-project": {
        "id": "interface-project",
        "repository": "NetOfficeFw/NetOffice",
        "revision": "193ef43d3185c93a82a197e9f773b1f130e3d53c",
        "source_path": "Source/VBIDE/DispatchInterfaces/_VBProject.cs",
        "source_sha256": "f2990370b7f99203ab4eb09f7a3b2f5a4fed91194ec2d2c51fd6c6d7d67f25f1",
        "selection": "wrapper-v1",
        "path": "inputs/interface-project.txt",
        "owner": "_VBProject",
        "declaration": "public class _VBProject : _VBProject_Old",
        "members": "",
        "sha256": "f6a855c1bbd285b683d12bc016d086ee00454b35575919718851acf5739306f3"
    },
    "old-project": {
        "id": "old-project",
        "repository": "NetOfficeFw/NetOffice",
        "revision": "193ef43d3185c93a82a197e9f773b1f130e3d53c",
        "source_path": "Source/VBIDE/DispatchInterfaces/_VBProject_Old.cs",
        "source_sha256": "00b4e622eaab06eeda4aecdc7f751db4b28212c990c175ba25a3d4884eb29a53",
        "selection": "wrapper-v1",
        "path": "inputs/old-project.txt",
        "owner": "_VBProject_Old",
        "declaration": "public class _VBProject_Old : _ProjectTemplate",
        "members": "VBComponents",
        "sha256": "4f905cffa949577c6fe2c57f3125834028034efb12059345489158a60b158dca"
    }
}
MEMBERS = [
    {"receiver": "VBIDE.VBComponents", "category": "methods", "name": "Import", "return_type": "VBIDE.VBComponent", "parameters": [{"name": "filename", "type": "String"}], "read_only": False},
    {"receiver": "VBIDE.VBComponents", "category": "properties", "name": "Count", "return_type": "Long", "parameters": [], "read_only": True},
    {"receiver": "VBIDE.VBComponent", "category": "methods", "name": "Export", "return_type": "", "parameters": [{"name": "filename", "type": "String"}], "read_only": False},
    {"receiver": "VBIDE.VBProject", "category": "properties", "name": "VBComponents", "return_type": "VBIDE.VBComponents", "parameters": [], "read_only": False},
]


def require(ok, message):
    if not ok:
        raise InvalidInput(message)


def unique_object(pairs):
    result = {}
    for key, value in pairs:
        require(key not in result, "duplicate JSON key")
        result[key] = value
    return result


def verify_generators():
    require(base.sha(Path(__file__).read_bytes()) == GENERATOR_SHA256, "generator changed after startup snapshot")
    base.verify_generator_snapshot()


def select(body, item):
    """Select one exact section, inheritance declaration or reviewed member block."""
    profile = item["selection"]
    if profile == "license-v1":
        return base.select_source(body, profile)
    text = body.decode("utf-8-sig").replace("\r\n", "\n")
    text = "\n".join(line.rstrip() for line in text.splitlines()).rstrip() + "\n"
    if profile == "signature-v1":
        return base.select_source(body, profile)
    if profile == "section-v1":
        matches = re.findall(r"^## " + re.escape(item["section"]) + r"\n(.*?)(?=^## |\Z)", text, re.M | re.S)
        require(len(matches) == 1, "missing or duplicate primary section")
        return base.select_source(("\n# " + item["section"] + "\n" + matches[0]).encode(), "reference-v1")
    require(profile == "wrapper-v1", "unknown selector")
    owners = re.findall(r"^\s*(public class " + re.escape(item["owner"]) + r" : [^\n]+)$", text, re.M)
    require(len(owners) == 1 and owners[0] == item["declaration"], "missing/duplicate wrapper owner or inheritance")
    selected = [owners[0]]
    for name in (item["members"].split(",") if item["members"] else []):
        starts = list(re.finditer(r"^\s*public [^\n]*\b" + re.escape(name) + r"(?:\([^\n]*\))?\s*\n\s*\{", text, re.M))
        require(len(starts) == 1, "missing or duplicate wrapper member")
        start = starts[0].start()
        opening = text.index("{", starts[0].start())
        depth, end = 1, opening + 1
        while end < len(text) and depth:
            depth += (text[end] == "{") - (text[end] == "}")
            end += 1
        require(depth == 0, "unbalanced wrapper member")
        block = text[start:end].strip()
        require(not re.search(r"//|/\*|#|=>", block), "unreviewed wrapper syntax")
        selected.append("\n".join(line.strip() for line in block.splitlines()))
    return ("\n".join(selected) + "\n").encode()


def load_bundle(root):
    raw = (root / "sources.lock.json").read_bytes()
    lock = json.loads(raw, object_pairs_hook=unique_object)
    require(set(lock) == {"schema_version", "applicability", "attribution", "sources", "members", "limits"}, "unknown lock assertion")
    require(type(lock["schema_version"]) is int and lock["schema_version"] == 1 and lock["applicability"] == APPLICABILITY, "unsupported schema or applicability")
    repos = {s["repository"] for s in SOURCE_SPECS.values()}
    require(isinstance(lock["attribution"], dict) and set(lock["attribution"]) == repos and all(isinstance(v, str) and v.strip() for v in lock["attribution"].values()), "missing attribution")
    require(isinstance(lock["limits"], list) and lock["limits"] and all(isinstance(v, str) and v.strip() for v in lock["limits"]), "missing limitations")
    require(isinstance(lock["sources"], list) and len(lock["sources"]) == len(SOURCE_SPECS), "missing/duplicate source/license")
    texts, seen = {}, set()
    for item in lock["sources"]:
        require(isinstance(item, dict) and isinstance(item.get("id"), str) and item["id"] not in seen, "duplicate source identity")
        identity = item["id"]
        require(identity in SOURCE_SPECS and item == SOURCE_SPECS[identity], "source/license/owner/selector identity differs from pinned allowlist")
        data = base.confined(root, item["path"]).read_bytes()
        require(base.sha(data) == item["sha256"], "selected input digest mismatch")
        texts[identity] = data.decode("utf-8")
        seen.add(identity)
    require(seen == set(SOURCE_SPECS), "source allowlist differs")
    require(isinstance(lock["members"], list) and len(lock["members"]) == len(MEMBERS), "missing/duplicate member")
    for actual, expected in zip(lock["members"], MEMBERS):
        require(isinstance(actual, dict) and set(actual) == set(expected) | {"evidence"}, "unknown member assertion")
        require(type(actual["read_only"]) is bool and actual["read_only"] == expected["read_only"], "invalid access assertion")
        require(isinstance(actual["parameters"], list), "invalid parameters")
        for p in actual["parameters"]:
            require(isinstance(p, dict) and set(p) == {"name", "type"} and all(isinstance(v, str) for v in p.values()), "unsupported parameter/optional assertion")
        require({k: v for k, v in actual.items() if k != "evidence"} == expected, "member owner/type/signature differs from reviewed source")
        evidence = actual["evidence"]
        require(isinstance(evidence, list) and evidence and all(isinstance(v, str) and v.strip() for v in evidence), "evidence must be a nonempty list of nonempty strings")
        require(all(e in "\n".join(texts.values()) for e in evidence), "missing literal source evidence")
    return lock, base.sha(raw), texts


def validate_sources(texts):
    for name in ("Import", "Export"):
        text = texts[name]
        suffix = " **As VBComponent**" if name == "Import" else ""
        syntax = "_object_.**" + name + "** (_filename_)" + suffix
        require(text.count(syntax) == 1, "missing/duplicate method syntax")
        rows = [r for r in base.tables(text) if len(r) == 2 and base.clean(r[0]).lower() != "part"]
        require(len(rows) == 2 and [base.clean(r[0]).strip("_") for r in rows] == ["object", "filename"], "unknown/duplicate parameter table")
        require(base.clean(rows[1][1]).startswith("Required. A String"), "parameter type/optionality differs")
    require("Returns a Long containing the number of items in a collection. Read-only." in base.clean(texts["Count"]), "unsupported Count fact")
    require("standard collection" in base.clean(texts["collection"]) and "VBProject" in texts["collection"], "missing collection ownership")
    require("Returns a collection of the components contained in a project." in texts["getter"] and "In Visual Basic for Applications" in texts["getter"], "missing getter applicability")
    expected = {
        "old-component": 'public void Export(string fileName)',
        "old-components": 'public NetOffice.VBIDEApi.VBComponent Import(string fileName)',
        "old-project": 'public NetOffice.VBIDEApi.VBComponents VBComponents',
    }
    for key, declaration in expected.items():
        require(texts[key].count(declaration) == 1, "wrapper declaration differs")
    require('public Int32 Count\n{\nget\n{' in texts["old-components"] and 'ExecuteInt32PropertyGet(this, "Count")' in texts["old-components"], "Count owner/access differs")


def generate(root):
    verify_generators()
    lock, digest, texts = load_bundle(root)
    validate_sources(texts)
    legacy_path = ROOT.parents[2] / "internal/vbadb/builtin/common-com.json"
    legacy_raw = legacy_path.read_bytes()
    require(base.sha(legacy_raw) == LEGACY_SHA256, "legacy getter baseline changed; review precision delta")
    legacy = json.loads(legacy_raw)
    getter = next(m for t in legacy["types"] if t["name"] == "VBIDE.VBProject" for m in t["properties"] if m["name"] == "VBComponents")
    require(getter["return_type"] == "Object", "unexpected getter baseline")
    precise = copy.deepcopy(getter)
    precise["return_type"] = "VBIDE.VBComponents"
    types, facts = {}, []
    for profile in lock["members"]:
        receiver = profile["receiver"]
        typ = types.setdefault(receiver, {"name": receiver, "library": "VBIDE", "kind": "collection" if receiver == "VBIDE.VBComponents" else "class", "source": "xlflow", "confidence": "curated"})
        member = {"name": profile["name"]}
        if profile["return_type"]:
            member["return_type"] = profile["return_type"]
        if profile["parameters"]:
            member["parameters"] = profile["parameters"]
        if profile["read_only"]:
            member["read_only"] = True
        if receiver == "VBIDE.VBProject":
            member = precise
        typ.setdefault(profile["category"], []).append(member)
        facts.append({"receiver": receiver, "category": profile["category"], "member": member, "evidence": profile["evidence"]})
    body = base.encode({"types": sorted(types.values(), key=lambda t: t["name"].casefold()), "constants": []})
    provenance = {"catalog_revision": "portable-vbide-components-b1", "coverage": "partial-positive-only", "generator": "scripts/portable-catalog/vbide-components/generate.py", "generator_sha256": GENERATOR_SHA256, "shared_generator_sha256": base.GENERATOR_SHA256, "source_lock_sha256": digest, "source_lock": lock, "facts": facts, "legacy_getter_delta": {"source_sha256": LEGACY_SHA256, "before": getter, "after": precise}, "output": {"path": DATA_NAME, "sha256": base.sha(body), "new_types": 1, "new_members": 3, "refined_getters": 1}, "changes": "Selected public documentation sections and wrapper declarations normalized and projected; modifications, no endorsement. Existing catalogs and provenance unchanged. Historical unscoped curated corrections/fills remain; scoped matching local metadata stands alone."}
    require(legacy_path.read_bytes() == legacy_raw, "legacy baseline changed during projection")
    verify_generators()
    return {DATA_NAME: body, PROVENANCE_NAME: base.encode(provenance)}


def fetch(root):
    # Maintenance uses an already valid locked bundle; never silently repin inputs.
    lock, _, _ = load_bundle(root)
    staged = []
    for item in lock["sources"]:
        url = "https://raw.githubusercontent.com/" + item["repository"] + "/" + item["revision"] + "/" + item["source_path"]
        with urllib.request.urlopen(url, timeout=60) as response:
            body = response.read(2_000_001)
        require(len(body) <= 2_000_000 and base.sha(body) == item["source_sha256"], "upstream digest mismatch")
        selected = select(body, item)
        require(base.sha(selected) == item["sha256"], "selected source differs")
        staged.append((base.confined(root, item["path"]), selected))
    for path, body in staged:
        base.atomic_write(path, body)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("command", choices=("generate", "check", "fetch"))
    parser.add_argument("--inputs", type=Path, default=ROOT)
    parser.add_argument("--output", type=Path, default=ROOT.parents[2] / "internal/vbadb/builtin")
    args = parser.parse_args()
    try:
        if args.command == "fetch":
            fetch(args.inputs)
            return
        outputs = generate(args.inputs)
        for name, body in outputs.items():
            if args.command == "check":
                require((args.output / name).read_bytes() == body, "generated output is stale: " + name)
            else:
                base.atomic_write(args.output / name, body)
            print(base.sha(body), name)
    except (InvalidInput, OSError, KeyError, ValueError, TypeError, StopIteration) as error:
        parser.exit(1, "portable VBIDE components catalog: " + str(error) + "\n")


if __name__ == "__main__":
    main()
