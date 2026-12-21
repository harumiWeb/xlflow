#!/usr/bin/env python3
"""Offline, unscoped-only reviewed VBIDE CodeModule projection."""

import argparse
import importlib.util
from pathlib import Path
import re

ROOT = Path(__file__).resolve().parent
SPEC = importlib.util.spec_from_file_location("tier2", ROOT.parent / "tier2/generate.py")
shared = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(shared)
base = shared.base
InvalidInput = base.InvalidInput
GENERATOR_SHA256 = base.sha(Path(__file__).read_bytes())
DATA_NAME = "zz-portable-tier3.json"
PROVENANCE_NAME = "portable-tier3-provenance.json"
METHODS = {"AddFromFile", "CreateEventProc", "DeleteLines", "InsertLines", "ReplaceLine"}
PROPERTIES = {"CountOfDeclarationLines", "CountOfLines", "Lines"}
PREFIX = "Language/Reference/"


def verify_generators():
    if base.sha(Path(__file__).read_bytes()) != GENERATOR_SHA256:
        raise InvalidInput("Tier 3 generator changed after startup snapshot")
    shared.verify_generator_snapshots()


def load_lock(root):
    lock, digest = base.load_lock(root)
    if lock.get("applicability") != "legacy-unscoped-only; no portable reference profile":
        raise InvalidInput("unsupported applicability assertion")
    if {i.get("signature", {}).get("name") for i in lock["inputs"]} != METHODS | PROPERTIES:
        raise InvalidInput("reviewed member allowlist is incomplete")
    for item in lock["inputs"]:
        profile = item["signature"]
        name = profile["name"]
        category = "methods" if name in METHODS else "properties" if name in PROPERTIES else None
        if category is None or item["member_kind"] != category:
            raise InvalidInput("member outside reviewed allowlist")
        if item["library"] != "VBIDE" or item["receiver"] != "VBIDE.CodeModule" or item["type_kind"] != "class":
            raise InvalidInput("unsupported receiver ownership")
        expected = PREFIX + ("User-Interface-Help/" + name.lower() + "-method-vba-add-in-object-model.md" if category == "methods" else "Visual-Basic-Add-in-Model/properties-visual-basic-add-in-model.md")
        if item["source_path"] != expected or item.get("section") != (name if category == "properties" else None):
            raise InvalidInput("unreviewed source/section ownership")
        if item["selection"] != ("signature-v1" if category == "methods" else "reference-v1"):
            raise InvalidInput("unsupported source selection")
        if set(item) - {"path", "source_path", "source_sha256", "sha256", "selection", "section", "library", "receiver", "type_kind", "member_kind", "kind", "signature"} or item["kind"] != "signature":
            raise InvalidInput("unsupported input assertion")
        if set(profile) - {"name", "return_type", "parameters", "parameters_from_parts", "read_only", "evidence"}:
            raise InvalidInput("unsupported signature assertion")
        if name in METHODS | {"Lines"} and profile.get("parameters_from_parts") is not True:
            raise InvalidInput("source parameter validation cannot be disabled")
        evidence = profile.get("evidence")
        if not isinstance(evidence, list) or not evidence or any(not isinstance(e, str) or not e.strip() for e in evidence):
            raise InvalidInput("reviewed evidence must be a nonempty list of nonempty strings")
        for parameter in profile.get("parameters", []):
            if set(parameter) - {"name", "type", "optional"} or parameter["type"] not in ("Long", "String") or not re.fullmatch(r"[A-Za-z][A-Za-z0-9]*", parameter["name"]) or ("optional" in parameter and not isinstance(parameter["optional"], bool)):
                raise InvalidInput("unsupported parameter assertion")
    return lock, digest


def select(item, body):
    section = item.get("section")
    if section:
        text = body.decode("utf-8-sig").replace("\r\n", "\n")
        matches = re.findall(r"^## " + re.escape(section) + r"\n(.*?)(?=^## |\Z)", text, re.M | re.S)
        if len(matches) != 1:
            raise InvalidInput("missing or duplicate reviewed property section")
        # Demote only the selected section's title to the reference-v1 page title.
        body = ("\n# " + section + "\n" + matches[0]).encode()
    return base.select_source(body, item["selection"])


def member_fact(item, text):
    profile = item["signature"]
    name = profile["name"]
    if name in {"CountOfDeclarationLines", "CountOfLines"}:
        if profile.get("parameters") or profile.get("return_type") != "Long" or profile.get("read_only") is not True or "Read-only." not in text or "Returns a Long containing" not in base.clean(text) or not text.startswith("\n# " + name + "\n"):
            raise InvalidInput("unsupported count property shape")
        return base.signature_fact(item, text)
    member = shared.validate_signature(item, text)
    # The reviewed two-column parts retain type words as well as optionality.
    parts = [cells for cells in base.tables(text) if len(cells) == 2 and base.clean(cells[0]).lower() not in ("part", "object")]
    if len(parts) != len(member.get("parameters", [])):
        raise InvalidInput("parameter count differs from source")
    for cells, parameter in zip(parts, member.get("parameters", [])):
        description = base.clean(cells[1])
        if not re.search(r"\b" + parameter["type"] + r"\b", description, re.I):
            raise InvalidInput("parameter type differs from source")
    declared = re.search(r"\*\*As (Long|String)\*\*", text)
    if profile["return_type"] != (declared[1] if declared else ""):
        raise InvalidInput("return type differs from source syntax")
    if profile.get("read_only"):
        raise InvalidInput("unsupported access assertion")
    return member


def generate(root):
    verify_generators()
    lock, digest = load_lock(root)
    texts = base.verify_bundle(root, lock)
    typ = {"name": "VBIDE.CodeModule", "library": "VBIDE", "kind": "class", "source": "xlflow", "confidence": "curated"}
    facts, names = [], {}
    for item in lock["inputs"]:
        member = member_fact(item, texts[item["path"]])
        key = member["name"].casefold()
        identity = (item["member_kind"], member)
        if key in names and names[key] != identity:
            raise InvalidInput("conflicting member signature")
        if key not in names:
            typ.setdefault(item["member_kind"], []).append(member)
        names[key] = identity
        facts.append({"input": item["path"], "member_kind": item["member_kind"], "member": member})
    for category in ("methods", "properties"):
        typ[category].sort(key=lambda m: m["name"].casefold())
    body = base.encode({"types": [typ], "constants": []})
    provenance = {"catalog_revision": "portable-tier3-codemodule-1", "generator": "scripts/portable-catalog/tier3/generate.py", "generator_sha256": GENERATOR_SHA256, "signature_validator_sha256": shared.GENERATOR_SHA256, "shared_generator_sha256": base.GENERATOR_SHA256, "source_lock_sha256": digest, "coverage": "partial-positive-only", "output": {"path": DATA_NAME, "sha256": base.sha(body), "types": 1, "members": len(names), "constants": 0}, "facts": facts, "source_lock": lock, "legacy_provenance": "All earlier catalogs and provenance unchanged; two existing CodeModule stubs gain reviewed parameters. AddFromString remains an unreviewed legacy stub.", "changes": "Selected documentation sections normalized and projected to identifiers and signatures; no examples imported, no endorsement implied."}
    verify_generators()
    return {DATA_NAME: body, PROVENANCE_NAME: base.encode(provenance)}


def fetch(root):
    lock, _ = load_lock(root)
    staged = []
    for item in lock["licenses"] + lock["inputs"]:
        url = "https://raw.githubusercontent.com/MicrosoftDocs/VBA-Docs/" + base.REVISION + "/" + item["source_path"]
        with base.urllib.request.urlopen(url, timeout=60) as response:
            body = response.read(2_000_001)
        if len(body) > 2_000_000 or base.sha(body) != item["source_sha256"]:
            raise InvalidInput("upstream digest mismatch")
        selected = select(item, body)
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
    except (InvalidInput, OSError, KeyError, ValueError, TypeError) as error:
        parser.exit(1, "portable tier3 catalog: " + str(error) + "\n")


if __name__ == "__main__":
    main()
