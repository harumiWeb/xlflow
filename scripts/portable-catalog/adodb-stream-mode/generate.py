#!/usr/bin/env python3
"""Offline ADODB.Stream.Mode positive metadata, historical unscoped only."""

import argparse
from html.parser import HTMLParser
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
DATA_NAME = "zz-portable-adodb-stream-mode.json"
PROVENANCE_NAME = "portable-adodb-stream-mode-provenance.json"
APPLICABILITY = "legacy-unscoped-only; no portable reference profile"
MICROSOFT_ATTRIBUTION = (
    "Microsoft Corporation and contributors. Documentation CC BY 4.0, code MIT; original licenses and notices retained. "
    "Selections and metadata projections are modifications; no endorsement implied."
)
ATTRIBUTION = {
    "MicrosoftDocs/VBA-Docs": MICROSOFT_ATTRIBUTION,
    "MicrosoftDocs/office-developer-client-docs": MICROSOFT_ATTRIBUTION,
    "NetOfficeFw/NetOffice": "Sebastian Lange and Jozef Izso. MIT; original copyright and permission notice retained. "
    "Reviewed Mode property and enum snippets only; selection and projection are modifications; no endorsement implied.",
}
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
    "repository": "MicrosoftDocs/office-developer-client-docs",
    "revision": "eedbd61ca40689e7cfed5e1cfd9440a9dc3ab7a5",
    "source_path": "LICENSE",
    "source_sha256": "7183ef9749eb9b75e710a81a4c812a9405cc184f087500581a973e5929ac3f5e",
    "selection": "license-v1",
    "path": "inputs/license-1.txt",
    "sha256": "7e7170e3cebf88a9f60c7b8421418323c09304da1af4d5e90f4da1dc1c8a2661"
  },
  "license-2": {
    "id": "license-2",
    "repository": "MicrosoftDocs/VBA-Docs",
    "revision": "98410e36dbec545ad507cbca370a13c1b948b881",
    "source_path": "LICENSE-CODE",
    "source_sha256": "91f7258203fd43ba6d6f7f72b644eaedee9e3430f035c053beb6f34052f045e2",
    "selection": "license-v1",
    "path": "inputs/license-2.txt",
    "sha256": "72f3485b222651683a05737bf04c2382f6cb5326c1564d7eda54e31ef7e7a5a0"
  },
  "license-3": {
    "id": "license-3",
    "repository": "MicrosoftDocs/office-developer-client-docs",
    "revision": "eedbd61ca40689e7cfed5e1cfd9440a9dc3ab7a5",
    "source_path": "LICENSE-CODE",
    "source_sha256": "91f7258203fd43ba6d6f7f72b644eaedee9e3430f035c053beb6f34052f045e2",
    "selection": "license-v1",
    "path": "inputs/license-3.txt",
    "sha256": "72f3485b222651683a05737bf04c2382f6cb5326c1564d7eda54e31ef7e7a5a0"
  },
  "license-4": {
    "id": "license-4",
    "repository": "MicrosoftDocs/VBA-Docs",
    "revision": "98410e36dbec545ad507cbca370a13c1b948b881",
    "source_path": "ThirdPartyNotices",
    "source_sha256": "6a5ea4e4109b59cad5db1436cb1a1e5e4b001cc8c83909d81167caf7c556d683",
    "selection": "license-v1",
    "path": "inputs/license-4.txt",
    "sha256": "6a5ea4e4109b59cad5db1436cb1a1e5e4b001cc8c83909d81167caf7c556d683"
  },
  "license-5": {
    "id": "license-5",
    "repository": "MicrosoftDocs/office-developer-client-docs",
    "revision": "eedbd61ca40689e7cfed5e1cfd9440a9dc3ab7a5",
    "source_path": "ThirdPartyNotices",
    "source_sha256": "d45b694be4373592e745f6c46b3f20b8465a1e2fb9c648b1e9b19de2843ac22b",
    "selection": "license-v1",
    "path": "inputs/license-5.txt",
    "sha256": "9ab3deefcfba0ab15e5882a6a271400684f5ab05df9e2fd8ce5419cc61b24cfb"
  },
  "license-6": {
    "id": "license-6",
    "repository": "NetOfficeFw/NetOffice",
    "revision": "193ef43d3185c93a82a197e9f773b1f130e3d53c",
    "source_path": "LICENSE.txt",
    "source_sha256": "129ba7f813549405e2b8d2691cbe88ce3a71b607b25342e867c9d50f3259289b",
    "selection": "license-v1",
    "path": "inputs/license-6.txt",
    "sha256": "129ba7f813549405e2b8d2691cbe88ce3a71b607b25342e867c9d50f3259289b"
  },
  "declarations": {
    "id": "declarations",
    "repository": "MicrosoftDocs/VBA-Docs",
    "revision": "98410e36dbec545ad507cbca370a13c1b948b881",
    "source_path": "access/Concepts/Miscellaneous/stream-ado-for-visual-c-plus-plus-syntax.md",
    "source_sha256": "99102c81db5cee712b498d623248568b793b98a06f878725505a6ebbcf10ca00",
    "selection": "a2-declarations-v1",
    "path": "inputs/declarations.txt",
    "sha256": "6532816c4c0b53e4d81edc57513bd5cb53c741edfe0651ecca50109ca9b60334"
  },
  "mode": {
    "id": "mode",
    "repository": "MicrosoftDocs/office-developer-client-docs",
    "revision": "eedbd61ca40689e7cfed5e1cfd9440a9dc3ab7a5",
    "source_path": "docs/access/desktop-database-reference/mode-property-ado.md",
    "source_sha256": "c8392964329d862e2e9854eb637f1dafc1e28ee3d0dd84185e2396673ef95c21",
    "selection": "a2-mode-v1",
    "path": "inputs/mode.txt",
    "sha256": "1e3276d333e3e66cf85fa262e261177b987adbd94c7222ba976b8bf23b8cd43d"
  },
  "enum": {
    "id": "enum",
    "repository": "MicrosoftDocs/office-developer-client-docs",
    "revision": "eedbd61ca40689e7cfed5e1cfd9440a9dc3ab7a5",
    "source_path": "docs/access/desktop-database-reference/connectmodeenum.md",
    "source_sha256": "b2a7fab22af0eb711a21908a81a602abe9b3c1eaccd0978d7c9194e6071e4bb6",
    "selection": "a2-enum-v1",
    "path": "inputs/enum.txt",
    "sha256": "559fa4b8d1bc84ce165233047468b8b2464745ef4fbfde296b001a523e8377f0"
  },
  "wrapper": {
    "id": "wrapper",
    "repository": "NetOfficeFw/NetOffice",
    "revision": "193ef43d3185c93a82a197e9f773b1f130e3d53c",
    "source_path": "Source/ADODB/DispatchInterfaces/_Stream.cs",
    "source_sha256": "767b3cba5fbae0a09daf4245e287827749e0cb114d7aa38b7f5f421016357b73",
    "selection": "a2-wrapper-v1",
    "path": "inputs/wrapper.txt",
    "sha256": "bb8c93db3f1a9d13bcde35f72b20f40438efdeb178f0abe48a0eaf4431bcd917"
  },
  "net-enum": {
    "id": "net-enum",
    "repository": "NetOfficeFw/NetOffice",
    "revision": "193ef43d3185c93a82a197e9f773b1f130e3d53c",
    "source_path": "Source/ADODB/Enums/ConnectModeEnum.cs",
    "source_sha256": "e7de82405224d52b902f2c112b51265ea05a98b00894cb9767e3605b81c58a25",
    "selection": "a2-net-enum-v1",
    "path": "inputs/net-enum.txt",
    "sha256": "4f106879f3e1f2fcef55dafdbb74e3bafaba4be4f899100794a1a7abb51bfcbb"
  }
}
RAW_VALUES = {
    "adModeRead": "1", "adModeReadWrite": "3", "adModeRecursive": "0x400000",
    "adModeShareDenyNone": "16", "adModeShareDenyRead": "4",
    "adModeShareDenyWrite": "8", "adModeShareExclusive": "12",
    "adModeUnknown": "0", "adModeWrite": "2",
}
VALUES = dict(RAW_VALUES, adModeRecursive="4194304")
WFC = ["READ", "READWRITE", "RECURSIVE", "SHAREDENYNONE", "SHAREDENYREAD",
       "SHAREDENYWRITE", "SHAREEXCLUSIVE", "UNKNOWN", "WRITE"]
MEMBER = {"name": "Mode", "return_type": "ADODB.ConnectModeEnum", "parameters": [],
          "read_only": False, "evidence": ["ConnectModeEnum _*pMode_",
          "**put_Mode** (ConnectModeEnum _Mode_ )", "Sets or returns a [ConnectModeEnum]"]}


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


class EnumTable(HTMLParser):
    """Accept only the reviewed three-column table and simple inline markup."""

    def __init__(self, width):
        super().__init__(convert_charrefs=True)
        self.stack = []
        self.rows = []
        self.row = None
        self.cell = None
        self.groups = []
        self.columns = 0
        self.width = width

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
            require(len(self.row) == self.width, "enum table must have three cells")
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




def table(region, width):
    # Do not extract just the first table and silently discard surrounding HTML.
    require(region.count("<table>") == 1 and region.count("</table>") == 1,
            "missing or duplicate table")
    parser = EnumTable(width)
    parser.feed(region)
    parser.close()
    require(not parser.stack and parser.columns == width and
            parser.groups == ["thead", "tbody"] and len(parser.rows) == 10,
            "unsupported table layout")
    return parser.rows


def enum_values(text):
    require(text.count("### ADO/WFC equivalent") == 1 and
            re.findall(r"^#{2,} .+$", text, re.M) == ["### ADO/WFC equivalent"],
            "unknown or duplicate enum section")
    primary, wfc = text.split("### ADO/WFC equivalent")
    start = primary.find("<table>")
    require(start >= 0 and "# ConnectModeEnum" in primary[:start] and
            "[Stream](stream-object-ado.md)" in primary[:start] and
            "<" not in primary[:start], "wrong enum owner or pre-table markup")
    require(wfc.startswith("\n\nPackage: **com.ms.wfc.data**\n\n"), "unknown WFC role")
    rows = table(primary[start:], 3)
    excluded = table(wfc.removeprefix("\n\nPackage: **com.ms.wfc.data**\n\n"), 1)
    require(rows[0] == ["Constant", "Value", "Description"] and
            excluded[0] == ["Constant"], "unknown table header")
    expected_wfc = [["AdoEnums.ConnectMode." + name] for name in WFC]
    expected_wfc[2] = ["(There is no equivalent of AdoEnums.ConnectMode.RECURSIVE)"]
    require(excluded[1:] == expected_wfc, "WFC cross-check differs; never used as value evidence")
    result = {}
    for name, literal, description in rows[1:]:
        require(name not in result and description and name in RAW_VALUES,
                "unknown/duplicate enum name or empty description")
        require(re.fullmatch(r"(?:0|[1-9][0-9]*|0x[0-9A-Fa-f]+)", literal, re.ASCII),
                "unsupported ASCII numeric lexeme")
        require(literal == RAW_VALUES[name], "unreviewed raw numeric literal")
        value = base.number(literal)
        require(value == VALUES[name] and -2147483648 <= int(value) <= 2147483647,
                "numeric projection or Long range differs")
        result[name] = value
    require(result == VALUES, "incomplete enum")
    return result


def validate_facts(sources):
    declaration = sources["declarations"].strip()
    require(re.fullmatch(r"\[get_Mode\]\(https://msdn\.microsoft\.com/library/"
                        r"62086f4f-8624-16c4-dae1-a17475d1864d%28Office\.15%29\.aspx\)"
                        r"\(ConnectModeEnum _\*pMode_ \) \*\*put_Mode\*\* \(ConnectModeEnum _Mode_ \)",
                        declaration), "unknown get/put declaration")
    docs = sources["mode"]
    for evidence in ["# Mode property (ADO)", "[Stream](stream-object-ado.md)",
                     "Sets or returns a [ConnectModeEnum](connectmodeenum.md) value.",
                     "This property is read/write while the object is closed and read-only while the object is open."]:
        require(evidence in docs, "Mode owner/type/state evidence differs")
    wrapper = sources["wrapper"]
    require(len(re.findall(r"public NetOffice\.ADODBApi\.Enums\.ConnectModeEnum Mode\b", wrapper)) == 1,
            "wrong wrapper owner/type")
    require('return Factory.ExecuteEnumPropertyGet<NetOffice.ADODBApi.Enums.ConnectModeEnum>(this, "Mode");' in wrapper and
            'Factory.ExecuteEnumPropertySet(this, "Mode", value);' in wrapper, "wrapper access differs")
    values = enum_values(sources["enum"])
    cross = sources["net-enum"].splitlines()
    require(cross[:2] == ["namespace NetOffice.ADODBApi.Enums", "public enum ConnectModeEnum"],
            "wrong enum cross-check owner")
    matches = [re.fullmatch(r"(adMode[A-Za-z]+) = (0|[1-9][0-9]*),?", line, re.ASCII) for line in cross[2:]]
    require(len(matches) == 9 and all(matches), "unknown enum cross-check expression")
    pairs = [(m[1], m[2]) for m in matches]
    require(len(dict(pairs)) == 9 and dict(pairs) == values, "enum cross-check differs")
    return values


def load_bundle(root):
    raw = (root / "sources.lock.json").read_bytes()
    lock = json.loads(raw, object_pairs_hook=unique_object)
    require(set(lock) == {"schema_version", "applicability", "attribution", "sources", "member", "limits"} and
            type(lock["schema_version"]) is int and lock["schema_version"] == 1 and
            lock["applicability"] == APPLICABILITY, "unknown lock schema/applicability")
    require(lock["member"] == MEMBER and type(lock["member"]["read_only"]) is bool,
            "unreviewed member assertion")
    require(lock["attribution"] == ATTRIBUTION and
            isinstance(lock["limits"], list) and lock["limits"] and
            all(isinstance(v, str) and v.strip() for v in lock["limits"]), "missing attribution/limits")
    require(isinstance(lock["sources"], list) and len(lock["sources"]) == 12, "source allowlist differs")
    sources = {}
    for item in lock["sources"]:
        require(isinstance(item, dict) and item.get("id") in SOURCE_SPECS and
                item == SOURCE_SPECS[item["id"]] and item["id"] not in sources,
                "unreviewed or duplicate source identity/license/hash/selection")
        data = base.confined(root, item["path"]).read_bytes()
        require(base.sha(data) == item["sha256"], "input digest mismatch")
        sources[item["id"]] = data.decode("utf-8-sig")
    require(set(sources) == set(SOURCE_SPECS), "missing source/license")
    return lock, base.sha(raw), sources


def generate(root):
    verify_generators()
    lock, lock_hash, sources = load_bundle(root)
    values = validate_facts(sources)
    body = base.encode({"types": [{"name": "ADODB.Stream", "library": "ADODB", "source": "xlflow",
                       "confidence": "curated", "properties": [{"name": "Mode", "return_type": "ADODB.ConnectModeEnum"}]}],
                       "constants": [{"name": n, "library": "ADODB", "type": "Long", "value": v,
                                      "enum_group": "ConnectModeEnum"} for n, v in sorted(values.items())]})
    provenance = {"catalog_revision": "portable-adodb-stream-a2", "coverage": "partial-positive-only",
                  "generator": "scripts/portable-catalog/adodb-stream-mode/generate.py",
                  "generator_sha256": GENERATOR_SHA256, "shared_generator_sha256": base.GENERATOR_SHA256,
                  "source_lock_sha256": lock_hash, "source_lock": lock,
                  "facts": {"member": MEMBER, "primary_raw_values": RAW_VALUES,
                            "wfc_table": "validated separately; no values imported"},
                  "output": {"path": DATA_NAME, "sha256": base.sha(body), "members": 1, "constants": 9},
                  "changes": "Selected immutable declarations/documentation; normalized whitespace; projected curated metadata. No endorsement implied.",
                  "limits": "No runtime state, flag-validity, scoped profile or LCID assertion. Historical unscoped correction/fill only."}
    verify_generators()
    return {DATA_NAME: body, PROVENANCE_NAME: base.encode(provenance)}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("command", choices=("generate", "check"))
    parser.add_argument("--inputs", type=Path, default=ROOT)
    parser.add_argument("--output", type=Path, default=ROOT.parents[2] / "internal/vbadb/builtin")
    args = parser.parse_args()
    try:
        # Validate the entire bundle before replacing either per-file atomic output.
        outputs = generate(args.inputs)
        for name, body in outputs.items():
            if args.command == "check":
                require((args.output / name).read_bytes() == body, "stale output: " + name)
            else:
                base.atomic_write(args.output / name, body)
            print(base.sha(body), name)
    except (InvalidInput, OSError, ValueError, KeyError, TypeError) as error:
        parser.exit(1, "portable ADODB.Stream.Mode catalog: " + str(error) + "\n")


if __name__ == "__main__":
    main()
