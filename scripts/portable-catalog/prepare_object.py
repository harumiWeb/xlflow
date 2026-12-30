"""Prepare reviewed scalar-property batches in the existing catalog format.

No network, type inference or product-runtime API. Review the stage before apply.
"""
import argparse
import copy
import os
from pathlib import Path
import re
import shutil
import subprocess

import generate as catalog


def local_git_environment():
    # Repository-local variables (git rev-parse --local-env-vars), not a
    # general Git configuration policy. Also exclude namespace redirection.
    repository_vars = {
        "GIT_DIR", "GIT_WORK_TREE", "GIT_IMPLICIT_WORK_TREE", "GIT_INDEX_FILE",
        "GIT_COMMON_DIR", "GIT_OBJECT_DIRECTORY", "GIT_ALTERNATE_OBJECT_DIRECTORIES",
        "GIT_GRAFT_FILE", "GIT_SHALLOW_FILE", "GIT_REPLACE_REF_BASE",
        "GIT_NO_REPLACE_OBJECTS", "GIT_PREFIX", "GIT_NAMESPACE",
    }
    env = {k: v for k, v in os.environ.items() if k.upper() not in repository_vars}
    env.update(GIT_NO_LAZY_FETCH="1", GIT_ALLOW_PROTOCOL="")
    return env


def source_bytes(upstream, revision, path):
    env = local_git_environment()
    def git(*args):
        return subprocess.check_output(["git", "-C", str(upstream), *args], env=env, stderr=subprocess.PIPE)
    if git("rev-parse", "HEAD").decode().strip() != revision:
        raise catalog.InvalidInput("upstream revision differs from pinned revision")
    return git("show", revision + ":" + path)


def properties(groups):
    result = {}
    for group in groups:
        typ, separator, members = group.partition(":")
        if not separator or typ not in ("Single", "Double", "String", "Boolean"):
            raise catalog.InvalidInput("explicit Single/Double/String/Boolean property group required")
        for member in members.split(","):
            if not re.fullmatch(r"[A-Za-z][A-Za-z0-9]*", member):
                raise catalog.InvalidInput("invalid explicit member name")
            key = member.casefold()
            if key in result:
                raise catalog.InvalidInput("duplicate explicit member")
            result[key] = (member, typ)
    if not result:
        raise catalog.InvalidInput("empty object batch")
    return [result[key] for key in sorted(result)]


def property_record(receiver, name, typ, selected, source_hash, read_only=False):
    if typ not in ("Single", "Double", "String", "Boolean") or type(read_only) is not bool:
        raise catalog.InvalidInput("unsupported scalar property intent")
    short = receiver.split(".")[1]
    source = "api/" + receiver + "." + name + ".md"
    text = selected.decode("utf-8")
    syntax = "_expression_.**" + name + "**"
    heading = "# " + short + "." + name + " property (Excel)"
    syntax_sections = re.findall(r"^## Syntax\s*$", text, re.M)
    if len(syntax_sections) != 1:
        raise catalog.InvalidInput("ambiguous property syntax: " + name)
    syntax_body = text.split("## Syntax", 1)[1].split("\n## ", 1)[0]
    syntax_forms = [line.strip() for line in syntax_body.splitlines()
                    if line.lstrip().startswith("_expression_.")]
    if heading not in text or syntax_forms != [syntax] or "[" + short + "](" not in text:
        raise catalog.InvalidInput("property ownership/syntax missing: " + name)
    intro = text.split("## Syntax")[0].split(heading, 1)[1]
    returns = re.search(r"## Return value\s+\*\*(Single|Double|String|Boolean)\*\*", text)
    access = "Read-only" if read_only else "Read/write"
    evidence = re.search(r"(?:" + ("" if read_only else r"Returns or sets[^\n]*\*\*" + typ + r"\*\*|") + re.escape(access) + r" \*\*" + typ + r"\*\*)", intro)
    if evidence is None and (returns is None or returns[1] != typ):
        raise catalog.InvalidInput("explicit property type missing: " + name)
    declaration = (r"(?:(?i:Read/write|Read-only)\s+|Returns\s+or\s+sets\s+(?:(?:a|an|the)\s+)?|"
                   r"(?P<getter>Returns)\s+(?P<article>(?:a|an|the)\s+)?)"
                   r"(?P<em>\*\*|__)(?P<type>[A-Za-z][A-Za-z0-9.]*)(?P=em)")
    return_sections = [section.split("##", 1)[0] for section in text.split("## Return value")[1:]]
    facts = "\n".join([intro, *return_sections])
    literals = {"True", "False"} if typ == "Boolean" else set()
    other = {match["type"] for match in re.finditer(declaration, facts)
             if not (match["getter"] and not match["article"] and match["type"] in literals)}
    for section in return_sections:
        other.update(match["type"] for match in re.finditer(
            r"(?P<em>\*\*|__)(?P<type>[A-Za-z][A-Za-z0-9.]*)(?P=em)", section)
                     if match["type"] not in literals)
    readonly_declaration = (
        r"(?:\A|(?<=\.))\s*(?i:Read-only)(?:"
        r"\s*(?:\.(?=\s|$)|\Z)|"
        r"\s+(?P<access_em>\*\*|__)[A-Za-z][A-Za-z0-9.]*"
        r"(?P=access_em)\s*(?:\.(?=\s|$)|\Z))")
    readonly_statement = any(re.search(readonly_declaration, section)
                             for section in [intro, *return_sections])
    # Strict RO proof does not replace conservative rejection of RW conflicts.
    readonly_conflict = bool(re.search(r"\bread[\s/-]*only\b", facts, re.I))
    readwrite_statement = bool(re.search(r"\bread\s*/\s*write\b|Returns\s+or\s+sets", facts, re.I))
    if (other - {typ} or re.search(r"\bwrite[\s/-]*only\b", facts, re.I)
            or (read_only and (not readonly_statement or readwrite_statement))
            or (not read_only and (readonly_conflict or not ("Returns or sets" in intro or "Read/write" in intro)))):
        raise catalog.InvalidInput("ambiguous property type/access: " + name)
    fragment = evidence[0] if evidence else returns[0]
    item = {"path": "inputs/" + receiver + "." + name + ".txt", "source_path": source,
            "source_sha256": source_hash, "sha256": catalog.sha(selected),
            "selection": "signature-v1", "library": "Excel", "kind": "signature",
            "receiver": receiver, "member_kind": "properties",
            "signature": {"name": name, "return_type": typ, "evidence": [heading, syntax, fragment]}}

    if read_only:
        item["signature"]["read_only"] = True
    return item


def prepare(bundle, upstream, receiver, groups, stage, readonly_groups=()):
    lock, _ = catalog.load_lock(bundle)
    catalog.generate(bundle)
    if not re.fullmatch(r"Excel\.[A-Za-z][A-Za-z0-9]*", receiver):
        raise catalog.InvalidInput("explicit Excel receiver required")
    if stage.resolve() == bundle.resolve() or stage.resolve().is_relative_to(bundle.resolve()):
        raise catalog.InvalidInput("stage must be outside the source bundle")
    for notice in lock["licenses"]:
        raw = source_bytes(upstream, lock["revision"], notice["source_path"])
        if catalog.sha(raw) != notice["source_sha256"]:
            raise catalog.InvalidInput("pinned source license mismatch")
    updated = copy.deepcopy(lock)
    additions = {}
    short = receiver.split(".")[1]
    requested = properties(list(groups) + list(readonly_groups))
    readonly_names = {name.casefold() for name, _ in properties(readonly_groups)} if readonly_groups else set()
    for name, typ in requested:
        source = "api/" + receiver + "." + name + ".md"
        raw = source_bytes(upstream, lock["revision"], source)
        selected = catalog.select_source(raw, "signature-v1")
        item = property_record(receiver, name, typ, selected, catalog.sha(raw), name.casefold() in readonly_names)
        prior = next((x for x in lock["inputs"] if x["path"] == item["path"]), None)
        if prior is not None:
            if prior != item:
                raise catalog.InvalidInput("existing record conflicts: " + name)
            continue
        existing = next((x for x in lock["inputs"] if x.get("receiver", "").casefold() == receiver.casefold()
                         and x.get("signature", {}).get("name", "").casefold() == name.casefold()), None)
        if existing:
            raise catalog.InvalidInput("member already has a reviewed record: " + name)
        updated["inputs"].append(item)
        additions[item["path"]] = selected
    if stage.exists():
        staged, _ = catalog.load_lock(stage)
        if staged != updated:
            raise catalog.InvalidInput("stage differs; use a new isolated stage")
        catalog.generate(stage)
        return len(additions)
    stage.mkdir(parents=True)
    try:
        shutil.copytree(bundle / "inputs", stage / "inputs")
        for path, body in additions.items():
            (stage / path).write_bytes(body)
        (stage / "sources.lock.json").write_bytes(catalog.encode(updated))
        catalog.generate(stage)
    except Exception:
        # This directory was created by this call, never a pre-existing stage.
        shutil.rmtree(stage)
        raise
    return len(additions)


def apply(bundle, stage, upstream):
    current, _ = catalog.load_lock(bundle)
    staged, _ = catalog.load_lock(stage)
    catalog.generate(bundle)
    catalog.generate(stage)
    current_header = {k: v for k, v in current.items() if k != "inputs"}
    if current_header != {k: v for k, v in staged.items() if k != "inputs"}:
        raise catalog.InvalidInput("stage changes existing bundle policy")
    if staged["inputs"][:len(current["inputs"])] != current["inputs"]:
        raise catalog.InvalidInput("stage changes/removes/reorders an existing record")
    existing = {i["path"] for i in current["inputs"]}
    additions = [i for i in staged["inputs"] if i["path"] not in existing]
    for item in additions:
        if item.get("kind") != "signature" or item.get("member_kind") != "properties" or item.get("signature", {}).get("return_type") not in ("Single", "Double", "String", "Boolean"):
            raise catalog.InvalidInput("stage is not a scalar property addition")
        receiver = item.get("receiver", "")
        name = item["signature"]["name"]
        if not re.fullmatch(r"Excel\.[A-Za-z][A-Za-z0-9]*", receiver) or not re.fullmatch(r"[A-Za-z][A-Za-z0-9]*", name):
            raise catalog.InvalidInput("invalid property identity")
        if item["path"] != "inputs/" + receiver + "." + name + ".txt":
            raise catalog.InvalidInput("noncanonical property input path")
        selected = catalog.confined(stage, item["path"]).read_bytes()
        canonical = property_record(receiver, name, item["signature"]["return_type"], selected, item["source_sha256"], item["signature"].get("read_only", False))
        if item != canonical:
            raise catalog.InvalidInput("stage property record differs from selected source")
        raw = source_bytes(upstream, staged["revision"], item["source_path"])
        if catalog.sha(raw) != item["source_sha256"]:
            raise catalog.InvalidInput("staged upstream source digest mismatch")
        if catalog.select_source(raw, item["selection"]) != selected:
            raise catalog.InvalidInput("staged selected source differs from pinned upstream")
        target = catalog.confined(bundle, item["path"])
        for parent in target.parents:
            if parent.exists() and not parent.is_dir():
                raise catalog.InvalidInput("input destination parent is not a directory")
            if parent == bundle.resolve():
                break
        if target.exists() and not target.is_file():
            raise catalog.InvalidInput("input destination is not a file")
        if target.exists() and target.read_bytes() != (stage / item["path"]).read_bytes():
            raise catalog.InvalidInput("new input path already contains different bytes")
    for item in additions:
        catalog.atomic_write(catalog.confined(bundle, item["path"]), (stage / item["path"]).read_bytes())
    if additions:
        catalog.atomic_write(bundle / "sources.lock.json", catalog.encode(staged))
    return len(additions)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--bundle", type=Path, default=catalog.ROOT)
    parser.add_argument("--stage", type=Path, required=True)
    parser.add_argument("--receiver")
    parser.add_argument("--property", action="append", default=[], dest="groups")
    parser.add_argument("--readonly-property", action="append", default=[], dest="readonly_groups")
    parser.add_argument("--upstream-root", type=Path)
    parser.add_argument("--apply", action="store_true")
    args = parser.parse_args()
    try:
        if args.apply:
            if not args.upstream_root:
                parser.error("application requires --upstream-root")
            count = apply(args.bundle, args.stage, args.upstream_root)
        else:
            if not args.upstream_root or not args.receiver:
                parser.error("preparation requires --upstream-root and --receiver")
            count = prepare(args.bundle, args.upstream_root, args.receiver, args.groups, args.stage, args.readonly_groups)
        print(str(count) + " scalar property records; review source/PIA before applying")
    except (catalog.InvalidInput, OSError, subprocess.CalledProcessError, KeyError, ValueError) as error:
        parser.exit(1, "object preparation: " + str(error) + "\n")


if __name__ == "__main__":
    main()
