#!/usr/bin/env python3
"""Generate the bounded documentation-derived catalog without runtime I/O.

Only ``fetch`` accesses the network. Generate/check validate the entire source
bundle and all facts before touching an output. No Office metadata is loaded.
"""

import argparse
import hashlib
import json
import os
from pathlib import Path
import re
import sys
import tempfile
import urllib.request


ROOT = Path(__file__).resolve().parent
# Observed after Python loaded this module; not authentication of loader input.
GENERATOR_SHA256 = hashlib.sha256(Path(__file__).read_bytes()).hexdigest()
REVISION = "98410e36dbec545ad507cbca370a13c1b948b881"
REPOSITORY = "https://github.com/MicrosoftDocs/VBA-Docs"
LICENSES = {"LICENSE", "LICENSE-CODE", "ThirdPartyNotices"}
LIBRARIES = {"VBA", "Excel", "MSForms"}
VERSION = 1
DATA_NAME = "zz-portable-tier1.json"
PROVENANCE_NAME = "portable-tier1-provenance.json"


class InvalidInput(ValueError):
    """The pinned bundle cannot establish the selected source facts."""


def sha(body):
    return hashlib.sha256(body).hexdigest()


def verify_generator_snapshot():
    if sha(Path(__file__).read_bytes()) != GENERATOR_SHA256:
        raise InvalidInput("generator changed after startup snapshot")


def encode(value):
    return (json.dumps(value, ensure_ascii=False, indent=2) + "\n").encode("utf-8")


def confined(root, relative):
    path = Path(relative)
    if path.is_absolute() or ".." in path.parts or "\\" in relative:
        raise InvalidInput("non-relative input path: " + relative)
    target = root / path
    if not target.resolve().is_relative_to(root.resolve()):
        raise InvalidInput("input path escapes bundle: " + relative)
    return target


def clean(value):
    value = re.sub(r"\[([^\]]+)\]\([^)]*\)", r"\1", value)
    return value.replace("**", "").replace("_", "").replace("`", "").strip()


def tables(text):
    result = []
    for line in text.splitlines():
        if not line.startswith("|"):
            continue
        cells = [part.strip() for part in line.strip().strip("|").split("|")]
        if all(re.fullmatch(r":?-+:?", cell) for cell in cells):
            continue
        result.append(cells)
    return result


def select_source(body, selection):
    text = body.decode("utf-8-sig").replace("\r\n", "\n")
    text = "\n".join(line.rstrip() for line in text.split("\n")).rstrip() + "\n"
    if selection == "license-v1":
        return text.encode("utf-8")
    if selection == "constants-v1":
        # Select identifiers/values only, without examples or descriptions.
        lines = []
        active = False
        for line in text.splitlines():
            if not line.startswith("|"):
                active = False
                continue
            cells = line.strip().strip("|").split("|")
            if clean(cells[0]).lower() in ("constant", "name"):
                active = len(cells) >= 3 and clean(cells[1]).lower() in ("value", "equivalent")
            if active:
                lines.append("|" + "|".join(cells[:2]) + "|")
        if not lines:
            raise InvalidInput("no recognized constant table")
        return ("\n".join(lines) + "\n").encode("utf-8")
    if selection == "signature-v1":
        # Upstream introductions and syntax/parameter/return sections only.
        selected = re.split(r"^## (?:Remarks|Example|Examples|See also)\b", text, maxsplit=1, flags=re.M)[0]
        if "```" in selected or "<!--" in selected or "## Syntax" not in selected:
            raise InvalidInput("unreviewed signature section shape")
        return selected.rstrip().encode("utf-8") + b"\n"
    if selection == "reference-v1":
        # Keep reviewed object/property remarks, never fenced examples.
        selected = re.split(r"^## (?:Example|Examples|See also)\b", text, maxsplit=1, flags=re.M)[0]
        if "```" in selected or "<!--" in selected or "\n# " not in selected:
            raise InvalidInput("unreviewed reference section shape")
        return selected.rstrip().encode("utf-8") + b"\n"
    raise InvalidInput("unsupported selection: " + selection)


def load_lock(root):
    body = (root / "sources.lock.json").read_bytes()
    lock = json.loads(body)
    if lock.get("schema_version") != 1 or lock.get("generator_version") != VERSION:
        raise InvalidInput("unsupported source lock/generator version")
    if lock.get("repository") != REPOSITORY or lock.get("revision") != REVISION:
        raise InvalidInput("unreviewed upstream source")
    if {item["source_path"] for item in lock.get("licenses", [])} != LICENSES:
        raise InvalidInput("license evidence is missing")
    paths = set()
    for item in lock["licenses"] + lock["inputs"]:
        if any(field in item for field in ("aliases", "assignable_to", "namespace_coverage", "value_name_guards")):
            raise InvalidInput("unsupported alias or completeness assertion")
        for field in ("source_sha256", "sha256"):
            if not re.fullmatch(r"[0-9a-f]{64}", item.get(field, "")):
                raise InvalidInput("missing digest: " + field)
        if item["path"] in paths:
            raise InvalidInput("duplicate input path")
        paths.add(item["path"])
        confined(root, item["path"])
        if item["selection"] not in ("constants-v1", "signature-v1", "reference-v1", "license-v1"):
            raise InvalidInput("unsupported selection")
    if not lock.get("attribution") or lock.get("license") != "CC-BY-4.0":
        raise InvalidInput("license/attribution is missing")
    return lock, sha(body)


def verify_bundle(root, lock):
    decoded = {}
    for item in lock["licenses"] + lock["inputs"]:
        path = confined(root, item["path"])
        body = path.read_bytes()
        if sha(body) != item["sha256"]:
            raise InvalidInput("input digest mismatch: " + item["path"])
        decoded[item["path"]] = body.decode("utf-8")
    notice = next(item for item in lock["licenses"] if item["source_path"] == "ThirdPartyNotices")
    if "Creative Commons Attribution 4.0" not in decoded[notice["path"]]:
        raise InvalidInput("unrecognized license notice")
    return decoded


def number(value):
    value = clean(value)
    if re.fullmatch(r"-?\d+", value):
        result = int(value)
    elif re.fullmatch(r"0x[0-9a-fA-F]+", value):
        result = int(value, 16)
    else:
        raise InvalidInput("unsupported constant syntax: " + value)
    if not -(2**31) <= result <= 2**31 - 1:
        raise InvalidInput("constant is outside signed VBA Long")
    return str(result)


def constant_facts(item, text):
    facts = []
    exclusions = item.get("exclude", {})
    for cells in tables(text):
        if len(cells) != 2:
            raise InvalidInput("unsupported constant table width")
        name, value = map(clean, cells)
        if name.lower() in ("constant", "name"):
            continue
        if not re.fullmatch(r"[A-Za-z][A-Za-z0-9]*", name):
            raise InvalidInput("unsupported constant name: " + name)
        if not name.lower().startswith(item["prefix"].lower()):
            raise InvalidInput("constant outside reviewed ownership: " + name)
        if name in exclusions:
            if not exclusions[name]:
                raise InvalidInput("excluded fact needs a reason")
            continue
        typ = "Long"
        if re.fullmatch(r"Chr\(\d+\)(?: \+ Chr\(\d+\))*", value):
            typ = "String"
            # Keep the established DB's escaped string-literal convention.
            value = "".join(chr(int(n)) for n in re.findall(r"\d+", value))
            value = {"\0": r"\0", "\v": r"\v"}.get(value, json.dumps(value, ensure_ascii=True)[1:-1])
        else:
            value = number(value)
        fact = {"name": name, "library": item["library"], "kind": "constant", "type": typ, "value": value}
        if item.get("enum_group"):
            fact.update(kind="enum", enum_group=item["enum_group"])
        facts.append(fact)
    if not facts:
        raise InvalidInput("empty constant input")
    return facts


def signature_fact(item, text):
    profile = item["signature"]
    for evidence in profile["evidence"]:
        if evidence not in text:
            raise InvalidInput("reviewed signature evidence missing: " + evidence)
    parameters = []
    for cells in tables(text):
        if (
            clean(cells[0]).lower() in ("name", "argument", "part")
            and len(cells) == 4
            and clean(cells[1]) == "Required/Optional"
            and clean(cells[2]).lower() in ("data type", "type")
        ):
            continue
        if profile.get("parameters_from_table"):
            if len(cells) != 4:
                raise InvalidInput("unsupported parameter table")
            name, optional, typ = map(clean, cells[:3])
            if optional not in ("Required", "Optional"):
                raise InvalidInput("unsupported parameter optionality")
            mapped_type = profile.get("type_map", {}).get(typ, typ)
            if (typ == "MsoAutoShapeType") != (mapped_type == "Office.MsoAutoShapeType"):
                raise InvalidInput("MsoAutoShapeType requires its exact reviewed source/Office pairing")
            typ = mapped_type
            if not re.fullmatch(r"(?:Variant|String|Boolean|Byte|Integer|Long|Single|Double|Date|Object|Excel\.[A-Za-z0-9]+|Office\.MsoAutoShapeType)", typ):
                raise InvalidInput("unsupported parameter type: " + typ)
            param = {"name": name, "type": typ}
            if optional == "Optional":
                param["optional"] = True
            parameters.append(param)
    if profile.get("parameters_from_table"):
        if [p["name"] for p in parameters] != profile["parameter_names"]:
            raise InvalidInput("parameter signature differs from reviewed syntax")
    else:
        parameters = profile.get("parameters", [])
    member = {"name": profile["name"], "return_type": profile["return_type"]}
    if parameters:
        member["parameters"] = parameters
    if profile.get("read_only"):
        member["read_only"] = True
    if profile.get("write_only"):
        member["write_only"] = True
    return member


def receiver_type(types, item):
    receiver, library = item["receiver"], item["library"]
    if not receiver.casefold().startswith(library.casefold() + "."):
        raise InvalidInput("signature outside declaring library")
    profile = (item.get("type_kind", "class"), bool(item.get("global_namespace")))
    typ = types.get(receiver.casefold())
    if typ is None:
        typ = types[receiver.casefold()] = {"name": receiver, "library": library, "kind": profile[0], "confidence": "curated", "source": "xlflow"}
        if profile[1]:
            typ["global_namespace"] = True
    elif (typ["kind"], typ.get("global_namespace", False)) != profile:
        raise InvalidInput("conflicting type profile: " + receiver)
    return typ


def type_fact(item, text, typ):
    evidence = item.get("evidence", [])
    if not isinstance(evidence, list) or not evidence or any(not isinstance(fragment, str) or not fragment.strip() or fragment not in text for fragment in evidence):
        raise InvalidInput("reviewed type evidence missing")
    metadata = item.get("type_metadata", {})
    allowed = {"default_member", "default_member_type", "element_type", "collection"}
    if set(metadata) - allowed:
        raise InvalidInput("unsupported type metadata")
    for key, value in metadata.items():
        if key == "collection":
            if not isinstance(value, bool):
                raise InvalidInput("collection hint must be boolean")
        elif not isinstance(value, str) or not re.fullmatch(r"[A-Za-z][A-Za-z0-9]*(?:\.[A-Za-z][A-Za-z0-9]*)?", value):
            raise InvalidInput("unsupported type hint syntax")
        elif "." in value and not value.casefold().startswith(item["library"].casefold() + "."):
            raise InvalidInput("type hint outside declaring library")
        if key in typ and str(typ[key]).casefold() != str(value).casefold():
            raise InvalidInput("conflicting type metadata: " + key)
        typ.setdefault(key, value)
    if typ.get("collection") and not typ.get("element_type"):
        raise InvalidInput("collection hint needs reviewed element type")
    if typ.get("default_member_type") and not typ.get("default_member"):
        raise InvalidInput("default member type needs reviewed member")
    return {"receiver": item["receiver"], "type_metadata": metadata, "evidence": "\n".join(evidence)}


def generate(root):
    verify_generator_snapshot()
    lock, lock_sha256 = load_lock(root)
    texts = verify_bundle(root, lock)
    constants = {}
    spellings = {}
    types = {}
    facts = []
    retained = []
    for item in lock["inputs"]:
        library = item["library"]
        if library not in LIBRARIES:
            raise InvalidInput("undeclared library ownership")
        text = texts[item["path"]]
        if item["kind"] == "constants":
            for fact in constant_facts(item, text):
                key = (library.lower(), fact.get("enum_group", "").lower(), fact["name"].lower())
                value = (fact["type"], fact["value"])
                bare = (library.lower(), fact["name"].lower())
                if bare in spellings and spellings[bare] != value:
                    raise InvalidInput("conflicting constant: " + fact["name"])
                spellings[bare] = value
                retained_names = {name.lower(): reason for name, reason in item.get("retain_legacy", {}).items()}
                if fact["name"].lower() in retained_names:
                    if not retained_names[fact["name"].lower()]:
                        raise InvalidInput("legacy retention needs a reason")
                    retained.append({"source": item["path"], "constant": fact})
                    continue
                if key in constants and constants[key] != fact:
                    # Case-only duplicates keep a deterministic original spelling.
                    other = constants[key]
                    if (other["type"], other["value"]) != value:
                        raise InvalidInput("conflicting enum declaration")
                    fact = min(fact, other, key=lambda c: c["name"])
                constants[key] = fact
                facts.append({"source": item["path"], "constant": fact})
        elif item["kind"] == "type":
            typ = receiver_type(types, item)
            facts.append({"source": item["path"], **type_fact(item, text, typ)})
        elif item["kind"] == "signature":
            receiver = item["receiver"]
            if not receiver.casefold().startswith(library.casefold() + "."):
                raise InvalidInput("signature outside declaring library")
            if item["member_kind"] not in ("methods", "properties"):
                raise InvalidInput("unsupported member category")
            if item.get("disposition") == "retain-legacy":
                # A documented conflict must never silently weaken the old API.
                if not item.get("reason"):
                    raise InvalidInput("retained legacy signature needs a reason")
                facts.append({"source": item["path"], "disposition": "retain-legacy", "reason": item["reason"]})
                continue
            typ = receiver_type(types, item)
            member = signature_fact(item, text)
            existing = next((m for category in ("methods", "properties") for m in typ.get(category, []) if m["name"].lower() == member["name"].lower()), None)
            if existing and existing != {**member, "name": existing["name"]}:
                raise InvalidInput("conflicting member signature")
            if not existing:
                typ.setdefault(item["member_kind"], []).append(member)
            facts.append({"source": item["path"], "receiver": receiver, "member_kind": item["member_kind"], "member": member})
        else:
            raise InvalidInput("unsupported input kind")
    for typ in types.values():
        for kind in ("methods", "properties"):
            if kind in typ:
                typ[kind].sort(key=lambda m: (m["name"].lower(), m["name"]))
    data = {"types": sorted(types.values(), key=lambda t: t["name"].lower()), "constants": [constants[k] for k in sorted(constants)]}
    body = encode(data)
    provenance = {
        "catalog_revision": "portable-tier1-1",
        "generator": "scripts/portable-catalog/generate.py",
        "generator_version": VERSION,
        "generator_sha256": GENERATOR_SHA256,
        "coverage": "partial-positive-only",
        "repository": REPOSITORY,
        "revision": REVISION,
        "license": lock["license"],
        "license_url": "https://creativecommons.org/licenses/by/4.0/",
        "attribution": lock["attribution"],
        "changes": "Selected API identifiers, values and reviewed signatures transformed into xlflow JSON; descriptions and code examples omitted from generated metadata. No endorsement implied.",
        "source_lock_sha256": lock_sha256,
        "inputs": [{key: item[key] for key in ("path", "source_path", "source_sha256", "sha256", "selection", "library", "kind")} for item in lock["inputs"]],
        "licenses": lock["licenses"],
        "selection_profiles": lock["selection_profiles"],
        "limits": lock["limits"],
        "output": {"path": DATA_NAME, "sha256": sha(body), "types": len(types), "members": sum(len(t.get("methods", [])) + len(t.get("properties", [])) for t in types.values()), "constants": len(constants)},
        "legacy_provenance": "catalog-provenance.json (unchanged; pre-existing entries retain their original source contract)",
        "facts": facts,
        "retained_constants": retained,
    }
    verify_generator_snapshot()
    return {DATA_NAME: body, PROVENANCE_NAME: encode(provenance)}


def fetch(root):
    lock, _ = load_lock(root)
    staged = []
    # Verify every download and extraction before publishing any bundle file.
    for item in lock["licenses"] + lock["inputs"]:
        source = item["source_path"]
        if ".." in Path(source).parts or "\\" in source or source.startswith("/"):
            raise InvalidInput("unsafe source path")
        url = "https://raw.githubusercontent.com/MicrosoftDocs/VBA-Docs/" + REVISION + "/" + source
        with urllib.request.urlopen(url, timeout=60) as response:
            body = response.read(2_000_001)
        if len(body) > 2_000_000 or sha(body) != item["source_sha256"]:
            raise InvalidInput("upstream digest mismatch: " + source)
        body = select_source(body, item["selection"])
        if sha(body) != item["sha256"]:
            raise InvalidInput("selected source differs: " + source)
        staged.append((confined(root, item["path"]), body))
    for path, body in staged:
        atomic_write(path, body)


def atomic_write(path, body):
    path.parent.mkdir(parents=True, exist_ok=True)
    temporary = None
    try:
        with tempfile.NamedTemporaryFile(dir=path.parent, delete=False) as out:
            temporary = Path(out.name)
            out.write(body)
        os.replace(temporary, path)
    finally:
        if temporary is not None:
            temporary.unlink(missing_ok=True)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("command", choices=("generate", "check", "fetch"))
    parser.add_argument("--inputs", type=Path, default=ROOT)
    parser.add_argument("--output", type=Path, default=ROOT.parents[1] / "internal/vbadb/builtin")
    args = parser.parse_args()
    try:
        if args.command == "fetch":
            fetch(args.inputs)
            print("Verified pinned public source bundle")
            return
        outputs = generate(args.inputs)
        if args.command == "check":
            for name, body in outputs.items():
                if (args.output / name).read_bytes() != body:
                    raise InvalidInput("generated output is stale: " + name)
        else:
            for name, body in outputs.items():
                atomic_write(args.output / name, body)
        for name, body in outputs.items():
            print(sha(body), name)
    except (InvalidInput, OSError, KeyError, ValueError) as error:
        parser.exit(1, "portable catalog: " + str(error) + "\n")


if __name__ == "__main__":
    main()
