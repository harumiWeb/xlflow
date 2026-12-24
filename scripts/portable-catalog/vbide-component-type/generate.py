#!/usr/bin/env python3
"""Offline, historical-unscoped VBComponent.Type positive metadata."""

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
DATA_NAME = "zz-portable-vbide-component-type.json"
PROVENANCE_NAME = "portable-vbide-component-type-provenance.json"
APPLICABILITY = "legacy-unscoped-only; no portable reference profile"
SOURCE_SPECS = {
  "type": {
    "id": "type",
    "repository": "MicrosoftDocs/VBA-Docs",
    "revision": "98410e36dbec545ad507cbca370a13c1b948b881",
    "source_path": "Language/Reference/Visual-Basic-Add-in-Model/properties-visual-basic-add-in-model.md",
    "source_sha256": "0be05d147ce2e5d928945d9a8c9daa8f13e043402ffe39d65cca0861d5c1e611",
    "selection": "b2-type-section-v1",
    "path": "inputs/type.txt",
    "sha256": "c95fc7fae3ab3314eb27cb31d3e1d0941057156d313f1d0405dd787c0927e06e"
  },
  "getter": {
    "id": "getter",
    "repository": "NetOfficeFw/NetOffice",
    "revision": "193ef43d3185c93a82a197e9f773b1f130e3d53c",
    "source_path": "Source/VBIDE/DispatchInterfaces/_VBComponent_Old.cs",
    "source_sha256": "75a34869918f94117b8d3351e6fa0249634ef56798736b32690350d9889ec769",
    "selection": "b2-owner-getter-v1",
    "path": "inputs/getter.txt",
    "sha256": "7494c2b55d38dd7fec3cf3a56b61ed09fe3091c25bda72c983450016dbd74fce"
  },
  "enum": {
    "id": "enum",
    "repository": "NetOfficeFw/NetOffice",
    "revision": "193ef43d3185c93a82a197e9f773b1f130e3d53c",
    "source_path": "Source/VBIDE/Enums/vbext_ComponentType.cs",
    "source_sha256": "b85f605423954764f8e84617e9e382c2e2c971a3206b5ef51ac848a104183774",
    "selection": "b2-enum-v1",
    "path": "inputs/enum.txt",
    "sha256": "74fdf813162b6407cb8bc7f7ee94b66c70a59601b852f82348394387797257d8"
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
  "NetOfficeFw/NetOffice": "Sebastian Lange and Jozef Izso. MIT; original copyright and permission notice retained. Reviewed property and enum snippets only; selection and projection are modifications; no endorsement implied."
}
MEMBER = {"name": "Type", "return_type": "VBIDE.vbext_ComponentType", "parameters": [], "read_only": True}
VALUES = {"vbext_ct_StdModule": "1", "vbext_ct_ClassModule": "2", "vbext_ct_MSForm": "3",
          "vbext_ct_ActiveXDesigner": "11", "vbext_ct_Document": "100"}
FOREIGN = {
    "Window": {"vbext_wt_CodeWindow": "0", "vbext_wt_Designer": "1", "vbext_wt_Browser": "2",
               "vbext_wt_Immediate": "5", "vbext_wt_ProjectWindow": "6", "vbext_wt_PropertyWindow": "7",
               "vbext_wt_Find": "8", "vbext_wt_FindReplace": "9", "vbext_wt_LinkedWindowFrame": "11",
               "vbext_wt_MainWindow": "12", "vbext_wt_Watch": "3", "vbext_wt_Locals": "4",
               "vbext_wt_Toolbox": "10", "vbext_wt_ToolWindow": "15"},
    "Reference": {"vbext_rk_TypeLib": "0", "vbext_rk_Project": "1"},
    "VBProject": {"vbext_pt_HostProject": "100", "vbext_pt_StandAlone": "101"},
}
ROLES = ("Window", "VBComponent", "Reference", "VBProject")
NON_TABLE_SHA256 = "d8140c96133c1ca70b40247be99caee39d4a7c2b8d40718e9731968ded29fbe9"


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


def role_heading(name):
    return ("The **Type** property settings for the **[" + name + "]"
            "(objects-visual-basic-add-in-model.md#" + name.lower() + ")** object are described in the following table.")


def type_tables(text):
    # This selected Markdown grammar rejects every HTML form, including PI/CDATA.
    require("<" not in text and ">" not in text.replace("> [!IMPORTANT]", "").replace("> Objects", "Objects"),
            "HTML/directive syntax is unsupported")
    require(text.startswith("# Type\n\nReturns a numeric or string value containing the type of object. Read-only.\n"),
            "Type access/evidence differs")
    require(re.findall(r"^#+ .*", text, re.M) == ["# Type"], "unknown/duplicate section")
    non_table = "\n".join(line for line in text.splitlines() if not line.startswith("|")) + "\n"
    require(base.sha(non_table.encode()) == NON_TABLE_SHA256, "unknown non-table text or markup")
    headings = [role_heading(name) for name in ROLES]
    require(all(text.count(h) == 1 for h in headings), "missing/duplicate object role")
    require(len(re.findall(r"The \*\*Type\*\* property settings for", text)) == 4, "unknown object role")
    offsets = [text.index(h) for h in headings]
    require(offsets == sorted(offsets) and not re.search(r"^\|", text[:offsets[0]], re.M), "role order or extra table")
    result = {}
    for index, name in enumerate(ROLES):
        region = text[offsets[index] + len(headings[index]):offsets[index + 1] if index + 1 < 4 else len(text)]
        lines = [line for line in region.splitlines() if line.startswith("|")]
        require(lines[:2] == ["|Constant|Value|Description|", "|:-----|:-----|:-----|"], "unknown table header")
        values = {}
        for line in lines[2:]:
            row = re.fullmatch(r"\|\*\*(vbext_[A-Za-z_]+)\*\*\|((?:0|[1-9][0-9]*))\|([^|]+)\|", line, re.ASCII)
            require(row and row[1] not in values and row[3].strip(), "unknown/duplicate/value expression row")
            values[row[1]] = base.number(row[2])
        expected = VALUES if name == "VBComponent" else FOREIGN[name]
        require(values == expected and len(lines) == len(expected) + 2, "object-specific table differs")
        require(len(re.findall(r"^\|Constant\|", region, re.M)) == 1, "extra table")
        if name == "VBComponent":
            result = values
    return result


def validate_facts(sources):
    values = type_tables(sources["type"])
    getter = sources["getter"]
    require(re.fullmatch(r'namespace NetOffice\.VBIDEApi\npublic class _VBComponent_Old : COMObject\n'
                        r'public NetOffice\.VBIDEApi\.Enums\.vbext_ComponentType Type\s*\{\s*get\s*\{\s*'
                        r'return Factory\.ExecuteEnumPropertyGet<NetOffice\.VBIDEApi\.Enums\.vbext_ComponentType>'
                        r'\(this, "Type"\);\s*\}\s*\}\n', getter), "owner/type/get-only declaration differs")
    lines = sources["enum"].splitlines()
    require(lines[:2] == ["namespace NetOffice.VBIDEApi.Enums", "public enum vbext_ComponentType"], "enum owner differs")
    matches = [re.fullmatch(r"(vbext_ct_[A-Za-z]+) = (0|[1-9][0-9]*),?", line, re.ASCII) for line in lines[2:]]
    require(len(matches) == 5 and all(matches), "unknown enum declaration/expression")
    pairs = [(m[1], m[2]) for m in matches]
    require(len(dict(pairs)) == 5 and dict(pairs) == values, "enum source cross-check differs")
    return values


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
    require(isinstance(lock["sources"], list) and len(lock["sources"]) == 7, "source allowlist differs")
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
    values = validate_facts(sources)
    body = base.encode({"types": [{"name": "VBIDE.VBComponent", "library": "VBIDE", "source": "xlflow",
                       "confidence": "curated", "properties": [{"name": "Type", "return_type": "VBIDE.vbext_ComponentType", "read_only": True}]}],
                       "constants": [{"name": n, "library": "VBIDE", "type": "Long", "value": v,
                                      "enum_group": "vbext_ComponentType"} for n, v in sorted(values.items())]})
    provenance = {"catalog_revision": "portable-vbide-b2", "coverage": "partial-positive-only",
                  "generator": "scripts/portable-catalog/vbide-component-type/generate.py",
                  "generator_sha256": GENERATOR_SHA256, "shared_generator_sha256": base.GENERATOR_SHA256,
                  "source_lock_sha256": lock_hash, "source_lock": lock,
                  "facts": {"member": MEMBER, "component_values": values,
                            "excluded_roles": {"Window": "validated, not projected",
                                               "Reference": "validated, not projected",
                                               "VBProject": "validated, not projected"}},
                  "output": {"path": DATA_NAME, "sha256": base.sha(body), "members": 1, "constants": 5},
                  "changes": "Selected public sections/getter/enum; normalized whitespace; projected curated metadata. No endorsement implied.",
                  "limits": "Historical unscoped correction/fill only; no profile/LCID/default/element inference; partial misses cannot prove absence."}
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
        parser.exit(1, "portable VBComponent.Type catalog: " + str(error) + "\n")


if __name__ == "__main__":
    main()
