#!/usr/bin/env python3
"""Offline Tier 2 projection using the Tier 1 source selection/fact parsers."""

import argparse
import importlib.util
import json
from pathlib import Path
import re
import urllib.request

ROOT = Path(__file__).resolve().parent
SPEC = importlib.util.spec_from_file_location("tier1", ROOT.parent / "generate.py")
base = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(base)
InvalidInput = base.InvalidInput
DATA_NAME = "zz-portable-tier2.json"
PROVENANCE_NAME = "portable-tier2-provenance.json"


def load_lock(root):
    lock = json.loads((root / "sources.lock.json").read_bytes())
    if lock.get("schema_version") != 1 or lock.get("generator_version") != 1:
        raise InvalidInput("unsupported source lock/generator version")
    if lock.get("repository") != base.REPOSITORY or lock.get("revision") != base.REVISION:
        raise InvalidInput("unreviewed upstream source")
    if lock.get("license") != "CC-BY-4.0" or not lock.get("attribution"):
        raise InvalidInput("missing attribution/license")
    if {x["source_path"] for x in lock.get("licenses", [])} != base.LICENSES:
        raise InvalidInput("missing license evidence")
    paths = set()
    for item in lock["licenses"] + lock["inputs"]:
        for field in ("aliases", "assignable_to", "namespace_coverage", "value_name_guards", "default_member", "collection"):
            if field in item:
                raise InvalidInput("unsupported alias/default/completeness assertion")
        for field in ("source_sha256", "sha256"):
            if not re.fullmatch(r"[0-9a-f]{64}", item.get(field, "")):
                raise InvalidInput("missing digest: " + field)
        if item["path"] in paths:
            raise InvalidInput("duplicate input path")
        paths.add(item["path"])
        base.confined(root, item["path"])
        base.confined(root, item["source_path"])
        if item["selection"] not in ("constants-v1", "signature-v1", "license-v1"):
            raise InvalidInput("unsupported selection")
    return lock


def validate_signature(item, text):
    profile = item["signature"]
    for field in ("default", "aliases", "collection", "confidence", "source"):
        if field in profile:
            raise InvalidInput("unsupported signature assertion")
    if item["member_kind"] not in ("methods", "properties"):
        raise InvalidInput("unsupported member category")
    if profile.get("read_only") and profile.get("write_only"):
        raise InvalidInput("contradictory property access")
    syntax = re.search(r"^_(?:object|expression)_\.\*\*([A-Za-z][A-Za-z0-9]*)\*\*", text, re.M)
    if not syntax or syntax[1].casefold() != profile["name"].casefold():
        raise InvalidInput("member name differs from source syntax")
    if not profile.get("evidence"):
        raise InvalidInput("missing reviewed signature evidence")
    member = base.signature_fact(item, text)
    if profile.get("parameters_from_parts"):
        parts = []
        for cells in base.tables(text):
            name = base.clean(cells[0])
            if name.lower() in ("part", "object", "newkey") or len(cells) != 2:
                continue
            description = cells[1]
            if not re.match(r"(?:Required|Optional)\.", description):
                raise InvalidInput("unsupported parameter optionality")
            parts.append((name.casefold(), description.startswith("Optional.")))
        expected = [(p["name"].casefold(), p.get("optional", False)) for p in member.get("parameters", [])]
        if parts != expected:
            raise InvalidInput("parameter signature differs from source parts")
    return member


def generate(root):
    lock = load_lock(root)
    texts = base.verify_bundle(root, lock)
    types, constants, spellings = {}, {}, {}
    facts, retained = [], []
    for item in lock["inputs"]:
        library = item["library"]
        if library not in ("Office", "Scripting"):
            raise InvalidInput("undeclared library ownership")
        text = texts[item["path"]]
        if item["kind"] == "constants":
            for fact in base.constant_facts(item, text):
                if library == "Office" and not fact["name"].casefold().startswith("mso"):
                    raise InvalidInput("constant outside reviewed ownership")
                key = (library.casefold(), fact.get("enum_group", "").casefold(), fact["name"].casefold())
                bare = (library.casefold(), fact["name"].casefold())
                value = (fact["type"], fact["value"])
                if bare in spellings and spellings[bare] != value:
                    raise InvalidInput("conflicting constant")
                spellings[bare] = value
                if fact["name"] in item.get("retain_legacy", {}):
                    if not item["retain_legacy"][fact["name"]]:
                        raise InvalidInput("legacy retention needs a reason")
                    retained.append({"source": item["path"], "constant": fact})
                    continue
                if key in constants:
                    fact = min(fact, constants[key], key=lambda f: f["name"])
                constants[key] = fact
                facts.append({"source": item["path"], "constant": fact})
        elif item["kind"] == "signature":
            receiver = item["receiver"]
            if not receiver.casefold().startswith(library.casefold() + "."):
                raise InvalidInput("signature outside declaring library")
            member = validate_signature(item, text)
            if item.get("disposition") == "retain-legacy":
                if not item.get("reason"):
                    raise InvalidInput("legacy retention needs a reason")
                facts.append({"source": item["path"], "receiver": receiver, "member": member, "disposition": "retain-legacy", "reason": item["reason"]})
                continue
            kind = item["type_kind"]
            if kind not in ("class", "interface", "collection"):
                raise InvalidInput("unsupported type kind")
            typ = types.setdefault(receiver.casefold(), {"name": receiver, "library": library, "kind": kind, "source": "xlflow", "confidence": "curated"})
            if typ["kind"] != kind:
                raise InvalidInput("conflicting type kind")
            # Fold receiver names and check both member categories, as in 538eeaf3.
            prior = next(((category, m) for category in ("methods", "properties") for m in typ.get(category, []) if m["name"].casefold() == member["name"].casefold()), None)
            if prior and (prior[0] != item["member_kind"] or prior[1] != member):
                raise InvalidInput("conflicting member signature")
            if not prior:
                typ.setdefault(item["member_kind"], []).append(member)
            facts.append({"source": item["path"], "receiver": receiver, "member_kind": item["member_kind"], "member": member})
        else:
            raise InvalidInput("unsupported input kind")
    for typ in types.values():
        for category in ("methods", "properties"):
            if category in typ:
                typ[category].sort(key=lambda m: m["name"].casefold())
    body = base.encode({"types": sorted(types.values(), key=lambda t: t["name"].casefold()), "constants": [constants[k] for k in sorted(constants)]})
    provenance = {"catalog_revision": "portable-tier2-1", "generator": "scripts/portable-catalog/tier2/generate.py", "generator_sha256": base.sha(Path(__file__).read_bytes()), "shared_generator_sha256": base.sha((ROOT.parent / "generate.py").read_bytes()), "generator_version": 1, "coverage": "partial-positive-only", "source_lock_sha256": base.sha((root / "sources.lock.json").read_bytes()), "output": {"path": DATA_NAME, "sha256": base.sha(body), "types": len(types), "constants": len(constants), "members": sum(len(t.get("methods", [])) + len(t.get("properties", [])) for t in types.values())}, "facts": facts, "retained_constants": retained, "legacy_provenance": "catalog-provenance.json and portable-tier1-provenance.json unchanged", "changes": "Bounded documentation sections selected and projected to identifiers, numeric values and signatures; prose and examples omitted from generated metadata. No endorsement implied."}
    provenance["license_url"] = "https://creativecommons.org/licenses/by/4.0/"
    provenance["inputs"] = [
        {key: item[key] for key in ("path", "source_path", "source_sha256", "sha256", "selection", "library", "kind", "receiver", "disposition", "reason", "exclude") if key in item}
        for item in lock["inputs"]
    ]
    for key in ("repository", "revision", "license", "attribution", "licenses", "selection_profiles", "limits", "source_audit"):
        provenance[key] = lock[key]
    return {DATA_NAME: body, PROVENANCE_NAME: base.encode(provenance)}


def fetch(root):
    lock = load_lock(root)
    staged = []
    for item in lock["licenses"] + lock["inputs"]:
        url = "https://raw.githubusercontent.com/MicrosoftDocs/VBA-Docs/" + base.REVISION + "/" + item["source_path"]
        with urllib.request.urlopen(url, timeout=60) as response:
            body = response.read(2_000_001)
        if len(body) > 2_000_000 or base.sha(body) != item["source_sha256"]:
            raise InvalidInput("upstream digest mismatch")
        selected = base.select_source(body, item["selection"])
        if base.sha(selected) != item["sha256"]:
            raise InvalidInput("selected source differs")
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
                if (args.output / name).read_bytes() != body:
                    raise InvalidInput("generated output is stale: " + name)
            else:
                base.atomic_write(args.output / name, body)
            print(base.sha(body), name)
    except (InvalidInput, OSError, KeyError, ValueError) as error:
        parser.exit(1, "portable tier2 catalog: " + str(error) + "\n")


if __name__ == "__main__":
    main()
