#!/usr/bin/env python3
"""Offline, historical-unscoped-only ADODB.Stream documentation projection."""

import argparse
from html.parser import HTMLParser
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
DATA_NAME = "zz-portable-adodb-stream.json"
PROVENANCE_NAME = "portable-adodb-stream-provenance.json"
PINS = {
    "MicrosoftDocs/VBA-Docs": "98410e36dbec545ad507cbca370a13c1b948b881",
    "MicrosoftDocs/office-developer-client-docs": "eedbd61ca40689e7cfed5e1cfd9440a9dc3ab7a5",
    "NetOfficeFw/NetOffice": "193ef43d3185c93a82a197e9f773b1f130e3d53c",
}
LICENSES = {
    ("MicrosoftDocs/VBA-Docs", "LICENSE"): "8b4b326e154373693cfa6db9b3a77b26c45e1b269c140d20f945e7460cc6c6ea",
    ("MicrosoftDocs/VBA-Docs", "LICENSE-CODE"): "91f7258203fd43ba6d6f7f72b644eaedee9e3430f035c053beb6f34052f045e2",
    ("MicrosoftDocs/VBA-Docs", "ThirdPartyNotices"): "6a5ea4e4109b59cad5db1436cb1a1e5e4b001cc8c83909d81167caf7c556d683",
    ("MicrosoftDocs/office-developer-client-docs", "LICENSE"): "7183ef9749eb9b75e710a81a4c812a9405cc184f087500581a973e5929ac3f5e",
    ("MicrosoftDocs/office-developer-client-docs", "LICENSE-CODE"): "91f7258203fd43ba6d6f7f72b644eaedee9e3430f035c053beb6f34052f045e2",
    ("MicrosoftDocs/office-developer-client-docs", "ThirdPartyNotices"): "d45b694be4373592e745f6c46b3f20b8465a1e2fb9c648b1e9b19de2843ac22b",
    ("NetOfficeFw/NetOffice", "LICENSE.txt"): "129ba7f813549405e2b8d2691cbe88ce3a71b607b25342e867c9d50f3259289b",
}
SELECTED_LICENSES = [
    "3f01bc9e1fb76a8b9a3302648ffe5aa69b979852b43a418bf9a242e412236991",
    "72f3485b222651683a05737bf04c2382f6cb5326c1564d7eda54e31ef7e7a5a0",
    "6a5ea4e4109b59cad5db1436cb1a1e5e4b001cc8c83909d81167caf7c556d683",
    "7e7170e3cebf88a9f60c7b8421418323c09304da1af4d5e90f4da1dc1c8a2661",
    "72f3485b222651683a05737bf04c2382f6cb5326c1564d7eda54e31ef7e7a5a0",
    "9ab3deefcfba0ab15e5882a6a271400684f5ab05df9e2fd8ce5419cc61b24cfb",
    "129ba7f813549405e2b8d2691cbe88ce3a71b607b25342e867c9d50f3259289b",
]
METHODS = {"Close", "Read", "ReadText", "Write", "WriteText", "LoadFromFile"}
PROPERTIES = {"Charset", "Position", "Type", "Size", "EOS", "State"}
ENUMS = {
    "StreamTypeEnum": {"adTypeBinary": "1", "adTypeText": "2"},
    "SaveOptionsEnum": {"adSaveCreateNotExist": "1", "adSaveCreateOverWrite": "2"},
    "StreamReadEnum": {"adReadAll": "-1", "adReadLine": "-2"},
    "StreamWriteEnum": {"adWriteChar": "0", "adWriteLine": "1"},
}
TYPES = {"BSTR": "String", "LONG": "Long", "long": "Long", "VARIANT": "Variant",
         "StreamWriteEnum": "ADODB.StreamWriteEnum", "StreamTypeEnum": "ADODB.StreamTypeEnum",
         "VARIANT_BOOL": "Boolean", "ObjectStateEnum": "Long"}
SOURCE_PATHS = {
    "declarations": ("MicrosoftDocs/VBA-Docs", "access/Concepts/Miscellaneous/stream-ado-for-visual-c-plus-plus-syntax.md", "reference-v1"),
    "size": ("MicrosoftDocs/VBA-Docs", "access/Concepts/Miscellaneous/size-property-ado-stream.md", "reference-v1"),
    "constructor": ("NetOfficeFw/NetOffice", "Source/ADODB/Classes/Stream.cs", "constructor-v1"),
    "object": ("MicrosoftDocs/office-developer-client-docs", "docs/access/desktop-database-reference/stream-object-ado.md", "reference-v1"),
}
for _name in METHODS | (PROPERTIES - {"Size"}):
    _suffix = "-method-ado.md" if _name in METHODS else "-property-ado.md"
    if _name == "Type":
        _suffix = "-property-ado-stream.md"
    SOURCE_PATHS[_name] = ("MicrosoftDocs/office-developer-client-docs", "docs/access/desktop-database-reference/" + _name.lower() + _suffix, "reference-v1")
for _group in ENUMS:
    SOURCE_PATHS[_group] = ("MicrosoftDocs/office-developer-client-docs", "docs/access/desktop-database-reference/" + _group.lower() + ".md", "reference-v1")
    SOURCE_PATHS["net-" + _group] = ("NetOfficeFw/NetOffice", "Source/ADODB/Enums/" + _group + ".cs", "enum-csharp-v1")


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
    require(base.sha(Path(__file__).read_bytes()) == GENERATOR_SHA256,
            "generator changed after startup snapshot")
    base.verify_generator_snapshot()


def select(body, profile):
    if profile == "license-v1":
        return base.select_source(body, "license-v1")
    text = body.decode("utf-8-sig").replace("\r\n", "\n")
    text = "\n".join(line.rstrip() for line in text.splitlines()).rstrip() + "\n"
    if profile == "constructor-v1":
        matches = re.findall(r'^\s*public Stream\(\):base\("ADODB.Stream"\)\s*$', text, re.M)
        require(len(matches) == 1, "missing or duplicate Stream constructor")
        return (matches[0].strip() + "\n").encode()
    if profile == "enum-csharp-v1":
        matches = re.findall(r"^\s*(ad\w+)\s*=\s*(-?\d+)\s*,?\s*$", text, re.M)
        require(matches and len({n for n, _ in matches}) == len(matches), "invalid enum cross-check")
        return ("\n".join(n + " = " + v for n, v in matches) + "\n").encode()
    require(profile == "reference-v1", "unsupported source selection")
    return base.select_source(body, "reference-v1")


class EnumTable(HTMLParser):
    """Accept only the reviewed three-column table and simple inline markup."""

    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.stack = []
        self.rows = []
        self.row = None
        self.cell = None
        self.groups = []
        self.columns = 0

    def handle_starttag(self, tag, attrs):
        allowed_parents = {
            "table": {None}, "colgroup": {"table"}, "col": {"colgroup"},
            "thead": {"table"}, "tbody": {"table"}, "tr": {"thead", "tbody"},
            "th": {"tr"}, "td": {"tr"}, "p": {"th", "td"},
            "strong": {"p", "strong", "em", "a"}, "em": {"p", "strong", "em", "a"},
            "a": {"p", "strong", "em"},
        }
        parent = self.stack[-1] if self.stack else None
        require(tag in allowed_parents and parent in allowed_parents[tag], "unknown HTML table structure")
        require(len(dict(attrs)) == len(attrs), "duplicate HTML attribute")
        if tag == "tr":
            require(attrs in ([('class', 'header')], [('class', 'odd')], [('class', 'even')]),
                    "unknown row attributes")
            self.row = []
        elif tag == "a":
            require(len(attrs) == 1 and attrs[0][0] == "href" and
                    re.fullmatch(r"[a-z-]+\.md", attrs[0][1]), "unknown table link")
        else:
            require(not attrs, "unknown HTML attributes")
        if tag == "col":
            self.columns += 1
            return
        if tag in {"thead", "tbody"}:
            self.groups.append(tag)
        if tag in {"td", "th"}:
            require(self.row is not None and self.cell is None, "invalid table cell")
            require(tag == ("th" if self.stack[-2] == "thead" else "td"), "wrong table cell kind")
            self.cell = []
        self.stack.append(tag)

    def handle_endtag(self, tag):
        require(self.stack and self.stack[-1] == tag, "unbalanced HTML table")
        if tag in {"th", "td"}:
            self.row.append("".join(self.cell).strip())
            self.cell = None
        if tag == "tr":
            require(len(self.row) == 3, "enum table must have three cells")
            self.rows.append(self.row)
            self.row = None
        self.stack.pop()

    def handle_startendtag(self, tag, attrs):
        require(tag == "col", "unsupported self-closing HTML tag")
        self.handle_starttag(tag, attrs)

    def handle_data(self, data):
        if self.cell is not None:
            self.cell.append(data)
        else:
            require(not data.strip(), "text outside enum cell")

    def handle_comment(self, data):
        raise InvalidInput("comments in enum table are unsupported")

    def handle_decl(self, decl):
        raise InvalidInput("HTML declarations are unsupported")

    def handle_pi(self, data):
        raise InvalidInput("HTML processing instructions are unsupported")

    def unknown_decl(self, data):
        raise InvalidInput("unknown HTML declarations are unsupported")


def enum_values(text):
    tables = re.findall(r"<table>.*?</table>", text, re.S)
    require(len(tables) == 1 and text.count("<table") == 1, "missing or duplicate enum table")
    parser = EnumTable()
    parser.feed(tables[0])
    parser.close()
    require(not parser.stack and parser.columns == 3 and parser.groups == ["thead", "tbody"] and
            parser.rows[0] == ["Constant", "Value", "Description"], "unsupported enum table layout")
    values = {}
    for name, value, description in parser.rows[1:]:
        require(re.fullmatch(r"ad[A-Za-z]+", name) and re.fullmatch(r"-?(?:0|[1-9][0-9]*)", value)
                and description and name.casefold() not in {n.casefold() for n in values},
                "duplicate name or unsupported enum value syntax")
        values[name] = value
    return values


def load_bundle(root):
    raw_lock = (root / "sources.lock.json").read_bytes()
    lock = json.loads(raw_lock, object_pairs_hook=unique_object)
    require(set(lock) == {"schema_version", "applicability", "attribution", "sources", "members", "limits"}
            and lock["schema_version"] == 1 and type(lock["schema_version"]) is int,
            "unknown lock schema")
    require(lock["applicability"] == "legacy-unscoped-only; no portable reference profile", "unsupported applicability")
    require(isinstance(lock["attribution"], dict) and set(lock["attribution"]) == set(PINS)
            and all(isinstance(v, str) and v.strip() for v in lock["attribution"].values()), "missing attribution")
    require(isinstance(lock["limits"], list) and lock["limits"] and
            all(isinstance(v, str) and v.strip() for v in lock["limits"]), "missing limitations")
    sources, licenses, paths = {}, set(), set()
    for item in lock["sources"]:
        require(set(item) == {"id", "repository", "revision", "source_path", "source_sha256", "selection", "path", "sha256"},
                "unknown source assertion")
        require(all(isinstance(v, str) and v.strip() for v in item.values()), "invalid source field")
        require(item["repository"] in PINS and item["revision"] == PINS[item["repository"]], "unreviewed source revision")
        require(item["id"] not in sources and item["path"] not in paths, "duplicate source identity/path")
        require(re.fullmatch(r"[0-9a-f]{64}", item["sha256"]) and
                re.fullmatch(r"[0-9a-f]{64}", item["source_sha256"]), "invalid digest")
        data = base.confined(root, item["path"]).read_bytes()
        require(base.sha(data) == item["sha256"], "input digest mismatch")
        identity = (item["repository"], item["source_path"])
        if item["selection"] == "license-v1":
            require(identity in LICENSES and item["source_sha256"] == LICENSES[identity] and
                    item["sha256"] == dict(zip(LICENSES, SELECTED_LICENSES))[identity], "license mismatch")
            require(identity not in licenses, "duplicate license")
            licenses.add(identity)
        else:
            require(item["id"] in SOURCE_PATHS and (item["repository"], item["source_path"], item["selection"]) == SOURCE_PATHS[item["id"]],
                    "unreviewed source ownership/selection")
        sources[item["id"]] = (item, data.decode("utf-8-sig"))
        paths.add(item["path"])
    require(licenses == set(LICENSES), "missing license/notice")
    expected = {"declarations", "size", "constructor", "object"} | METHODS | PROPERTIES | set(ENUMS) | {"net-" + e for e in ENUMS}
    expected -= {"Size"}  # Stream.Size uses the dedicated VBA page.
    require(set(sources) == expected | {"license-" + str(i) for i in range(7)}, "source allowlist differs")
    require(isinstance(lock["members"], list) and len(lock["members"]) == 12, "member allowlist differs")
    require({m.get("name") for m in lock["members"]} == METHODS | PROPERTIES, "unknown/duplicate member")
    return lock, base.sha(raw_lock), sources


def validate_member(profile, sources):
    require(set(profile) == {"name", "category", "return_type", "parameters", "read_only", "evidence"}, "unknown member assertion")
    name = profile["name"]
    require(profile["category"] == ("methods" if name in METHODS else "properties"), "unsupported member kind")
    require(type(profile["read_only"]) is bool, "read-only must be Boolean")
    evidence = profile["evidence"]
    require(isinstance(evidence, list) and evidence and all(isinstance(e, str) and e.strip() for e in evidence),
            "evidence must be a nonempty list of nonempty strings")
    cpp = sources["declarations"][1]
    docs = sources["size" if name == "Size" else name][1]
    require(all(e in cpp + docs for e in evidence), "missing literal source evidence")
    pattern = r"^\[" + ("get_" if name in PROPERTIES else "") + re.escape(name) + r"\]\([^\n]+?\)\(([^\n]*)$"
    declarations = re.findall(pattern, cpp, re.M)
    require(len(declarations) == 1, "missing/duplicate C++ declaration")
    line = declarations[0]
    read_only = name in PROPERTIES and "put_" + name not in line
    require(profile["read_only"] == read_only, "read-only differs from source get/put declaration")
    if name in PROPERTIES:
        require(not profile["parameters"], "property parameters unsupported")
        output = re.match(r"(\w+) _\*\w+_\s*\)", line)
        require(output and output[1] in TYPES, "unsupported property return declaration")
        result = TYPES[output[1]]
        # State's primary VBA-oriented page declares Long; do not create an enum/flags constraint.
        if name == "State":
            require("Returns a **Long** value" in docs and "property is read-only" in docs, "unsupported State fact")
        if name == "Size":
            require("# Size property (ADO stream)" in docs and "Returns a **Long** value" in docs, "wrong Size receiver/type")
        parameters = []
    else:
        parts = re.fullmatch(r"(.+?)\)", line)
        require(parts, "unsupported method declaration")
        parts = parts[1].split(", ") if parts[1] != "void" else []
        parameters, result = [], ""
        rows = [r for r in base.tables(docs) if len(r) == 2 and base.clean(r[0]).lower() not in {"parameter", "name"}]
        for part in parts:
            output = re.fullmatch(r"(VARIANT|BSTR) _\*\w+_ ?", part)
            if output:
                require(not result, "multiple output returns unsupported")
                result = TYPES[output[1]]
                continue
            arg = re.fullmatch(r"(\w+) _(\w+)_\s*(?:=adWriteChar)?", part)
            require(arg and arg[1] in TYPES, "unknown parameter syntax/type")
            matches = [r for r in rows if r[0].strip("* ").casefold() == arg[2].casefold()]
            require(len(matches) == 1, "parameter table differs from declaration")
            description = matches[0][1]
            short_type = TYPES[arg[1]].removeprefix("ADODB.")
            require(re.search(r"\b" + short_type + r"\b", description), "parameter type differs from documentation")
            parameter = {"name": arg[2], "type": TYPES[arg[1]]}
            if description.startswith("Optional."):
                parameter["optional"] = True
            parameters.append(parameter)
        require(len(rows) == len(parameters), "unknown/duplicate parameter row")
    require(profile["return_type"] == result and profile["parameters"] == parameters, "reviewed signature differs from source")
    # Equality above alone would allow true == 1. Assert each schema field's type.
    for p in profile["parameters"]:
        require(set(p) <= {"name", "type", "optional"} and all(isinstance(p[k], str) for k in ("name", "type"))
                and ("optional" not in p or type(p["optional"]) is bool), "invalid parameter assertion")
    member = {"name": name}
    if result:
        member["return_type"] = result
    if parameters:
        member["parameters"] = parameters
    if read_only:
        member["read_only"] = True
    return member


def generate(root):
    verify_generators()
    lock, lock_hash, sources = load_bundle(root)
    require(sources["constructor"][1].strip() == 'public Stream():base("ADODB.Stream")', "unsupported ProgID/class")
    require("# Stream object (ADO)" in sources["object"][1], "missing Stream ownership")
    typ = {"name": "ADODB.Stream", "library": "ADODB", "kind": "class", "source": "xlflow", "confidence": "curated"}
    facts = []
    for profile in lock["members"]:
        member = validate_member(profile, sources)
        typ.setdefault(profile["category"], []).append(member)
        facts.append({"member": member, "category": profile["category"], "evidence": profile["evidence"]})
    for category in ("methods", "properties"):
        typ[category].sort(key=lambda m: m["name"].casefold())
    constants = []
    for group, expected in ENUMS.items():
        values = enum_values(sources[group][1])
        require(values == expected, "reviewed enum values differ")
        cross = re.findall(r"^(ad\w+) = (-?\d+)$", sources["net-" + group][1], re.M)
        require(len(cross) == len(sources["net-" + group][1].splitlines()) and
                len(cross) == len(dict(cross)) and dict(cross) == expected, "NetOffice enum cross-check differs")
        for name, value in values.items():
            constants.append({"name": name, "library": "ADODB", "type": "Long", "value": value, "enum_group": group})
    constants.sort(key=lambda c: c["name"].casefold())
    body = base.encode({"types": [typ], "constants": constants, "progids": {"ADODB.Stream": "ADODB.Stream"}})
    provenance = {"catalog_revision": "portable-adodb-stream-a1", "coverage": "partial-positive-only",
                  "generator": "scripts/portable-catalog/adodb-stream/generate.py", "generator_sha256": GENERATOR_SHA256,
                  "shared_generator_sha256": base.GENERATOR_SHA256, "source_lock_sha256": lock_hash, "source_lock": lock,
                  "facts": facts, "output": {"path": DATA_NAME, "sha256": base.sha(body), "types": 1, "members": 12, "constants": 8, "progids": 1},
                  "changes": "Selected documentation and declaration/enum/constructor snippets, normalized whitespace, projected curated identifiers/signatures. No endorsement implied.",
                  "legacy_provenance": "All prior catalogs and provenance unchanged. No new reference profile or identity/version/LCID assertion."}
    verify_generators()
    return {DATA_NAME: body, PROVENANCE_NAME: base.encode(provenance)}


def fetch(root):
    # Audit the lock locally first; never silently refresh hashes from the network.
    lock, _, _ = load_bundle(root)
    staged = []
    for item in lock["sources"]:
        url = "https://raw.githubusercontent.com/" + item["repository"] + "/" + item["revision"] + "/" + item["source_path"]
        with urllib.request.urlopen(url, timeout=60) as response:
            body = response.read(2_000_001)
        require(len(body) <= 2_000_000 and base.sha(body) == item["source_sha256"], "upstream source digest mismatch")
        selected = select(body, item["selection"])
        require(base.sha(selected) == item["sha256"], "selected input differs")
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
    except (InvalidInput, OSError, KeyError, ValueError, TypeError) as error:
        parser.exit(1, "portable ADODB.Stream catalog: " + str(error) + "\n")


if __name__ == "__main__":
    main()
