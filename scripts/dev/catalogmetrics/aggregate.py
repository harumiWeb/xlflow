"""Deterministic aggregation and strictly paired comparison of developer evidence."""

import argparse
from collections import Counter, defaultdict
import hashlib
from itertools import zip_longest
import json
from pathlib import Path


def read_json(path):
    return json.loads(Path(path).read_text(encoding="utf-8"))


def rows(path):
    with Path(path).open(encoding="utf-8") as stream:
        for line in stream:
            yield json.loads(line)


def file_digest(path):
    h = hashlib.sha256()
    with Path(path).open("rb") as stream:
        for block in iter(lambda: stream.read(1024 * 1024), b""):
            h.update(block)
    return h.hexdigest()


def verify_run(root):
    seal = read_json(root / "seal.json")
    if "evidence_contract" in seal:
        if seal["evidence_contract"] not in (1, 2):
            raise ValueError("unsupported evidence contract")
        for field in ("lexical_results_sha256", "gold_ledger_sha256", "gold_results_sha256"):
            if not seal.get(field):
                raise ValueError(f"current evidence contract missing {field}")
        if seal["evidence_contract"] == 2:
            if seal.get("collection_mode") != "bounded-canonical-selected-files":
                raise ValueError("bounded contract 2 requires its collection mode")
            for field in ("selection_sha256", "reference_profiles_sha256", "cache_mode"):
                if not seal.get(field):
                    raise ValueError(f"bounded contract 2 missing {field}")
            if seal["cache_mode"] not in ("cold", "warm"):
                raise ValueError("bounded contract 2 requires cold/warm cache mode")
    if file_digest(root / "sites.jsonl") != seal["raw_sha256"]:
        raise ValueError("raw digest mismatch")
    if "gold_results_sha256" in seal and file_digest(root / "gold-results.json") != seal["gold_results_sha256"]:
        raise ValueError("gold results digest mismatch")
    if "lexical_results_sha256" in seal:
        if not (root / "lexical-results.json").is_file():
            raise ValueError("lexical stream missing")
        if file_digest(root / "lexical-results.json") != seal["lexical_results_sha256"]:
            raise ValueError("lexical results digest mismatch")
    return seal


CALL_CLASSIFICATION_POLICY = "canonical-external-call-is-unverified-v1"


def exported_input(root, seal):
    """Export recorded scope and byte identities without guessing missing history."""
    scope_fields = ("evidence_contract", "collection_mode", "project_binding_complete", "projects",
                    "selected_documents", "selection_sha256", "reference_profiles_sha256", "profiles",
                    "cache_mode", "cache_scope", "generated_cache")
    identity_fields = ("source_sha", "collector_head_sha", "compiled_revision", "collector_tree_sha256",
                       "raw_sha256", "manifest_sha256", "corpus_tree_sha256", "metadata_tree_sha256",
                       "binding_implementation_sha256", "selected_source_sha256", "gold_ledger_sha256",
                       "gold_results_sha256", "lexical_results_sha256", "parser", "go_version",
                       "goos", "goarch", "python_version")
    return {
        "scope": {field: seal.get(field, "unknown") for field in scope_fields},
        "identity": {"seal_sha256": file_digest(root / "seal.json"),
                     **{field: seal.get(field, "unknown") for field in identity_fields}},
    }


def measurement_row(source):
    """Project unchecked call placeholders without rewriting producer evidence.

    ResolutionExternal is not a catalog lookup for calls. Confirmed external
    value queries deliberately do not enter this correction path.
    """
    if source.get("fact") != "call" or source.get("canonical_binding") != "external":
        return source
    if source["state"] == "incomplete" and source["library"] == "unknown":
        # Correctly classified producer rows already distinguish omitted bounded
        # files from actual conditional/recovered syntax. Preserve sealed reasons.
        return source
    result = dict(source)
    result["state"] = "incomplete"
    result["library"] = "unknown"
    result["reason"] = ("unverified-external-or-host-binding" if source["project_binding_complete"]
                        else "conditional-or-recovered-syntax")
    return result


def aggregate(root):
    seal = verify_run(root)
    exported = exported_input(root, seal)
    groups = defaultdict(lambda: {"occurrences": Counter(), "unique": defaultdict(set), "bound_libraries": Counter(),
                                  "canonical_bindings": Counter()})
    reasons = Counter()
    reclassified = Counter()
    count = 0
    for source in rows(root / "sites.jsonl"):
        r = measurement_row(source)
        if r != source:
            reclassified[r["profile"]] += 1
        count += 1
        cohort_library = r.get("demand_library", "unknown")
        group = groups[(r["profile"], cohort_library, r["kind"], r["fact"], r.get("measurement", "unknown"))]
        group["occurrences"][r["state"]] += 1
        group["bound_libraries"][r["library"]] += 1
        group["canonical_bindings"][r.get("canonical_binding", "not_recorded")] += 1
        # Unknown receivers retain project/file context. Do not merge arbitrary
        # obj.Value sites from unrelated files into one supposed external symbol.
        identity = r["name"].casefold()
        if cohort_library in ("unknown", "project"):
            identity = (r["project"], r["file"], identity)
        group["unique"][r["state"]].add(identity)
        if r["state"] == "incomplete":
            reasons[(r["profile"], r["reason"])] += 1
    if count != seal["site_rows"]:
        raise ValueError("site row count mismatch")
    coverage_groups = []
    for key, g in sorted(groups.items()):
        all_symbols = set().union(*g["unique"].values())
        coverage_groups.append({
            "profile": key[0], "demand_library": key[1], "kind": key[2], "fact": key[3], "measurement": key[4],
            "occurrence_denominator": sum(g["occurrences"].values()),
            "occurrences": dict(sorted(g["occurrences"].items())),
            "unique_denominator": len(all_symbols),
            "bound_libraries": dict(sorted(g["bound_libraries"].items())),
            "canonical_bindings": dict(sorted(g["canonical_bindings"].items())),
            # A symbol may be resolved at one site and incomplete at another;
            # these state counts intentionally overlap rather than erase context.
            "unique_by_state_nonexclusive": {s: len(v) for s, v in sorted(g["unique"].items())},
        })
    gold_groups = defaultdict(Counter)
    if (root / "gold-results.json").exists():
        for result in read_json(root / "gold-results.json"):
            group = gold_groups[(result["profile"], result["surface"])]
            for field in ("tp", "fp", "fn", "inconclusive"):
                group[field] += result[field]
            group["sites"] += 1
            group["range_or_multiplicity_mismatches"] += result["range_or_multiplicity_mismatch"]
    lexical_groups = defaultdict(lambda: {"states": Counter(), "symbols": set(), "queries": 0,
                                         "occurrences": 0, "present_occurrences": 0, "present_symbols": set()})
    lexical_states = Counter()
    lexical_available = (root / "lexical-results.json").is_file()
    if lexical_available:
        for result in read_json(root / "lexical-results.json")["rows"]:
            lexical_states[result["query_state"]] += 1
            key = (result["library"].casefold(), result["kind"])
            group = lexical_groups[key]
            symbol = (result.get("receiver", "").casefold(), result["name"].casefold())
            group["symbols"].add(symbol)
            group["queries"] += 1
            group["occurrences"] += result["occurrences"]
            group["states"][result["query_state"]] += 1
            if result["catalog_positive"]:
                group["present_symbols"].add(symbol)
                group["present_occurrences"] += result["occurrences"]
    return {
        "source_sha": seal["source_sha"], "raw_sha256": seal["raw_sha256"],
        "collection_scope": exported["scope"], "input_identity": exported["identity"],
        "aggregation_implementation_sha256": file_digest(Path(__file__)),
        "site_rows": count, "groups": coverage_groups,
        "aggregation_classification": {
            "policy": CALL_CLASSIFICATION_POLICY,
            "source_raw_sha256": seal["raw_sha256"],
            "producer_rows_modified": False,
            "derived_reclassified_occurrences": sum(reclassified.values()),
            "derived_reclassified_by_profile": dict(sorted(reclassified.items())),
        },
        "unresolved_reasons": [{"profile": p, "reason": r, "occurrences": n}
                               for (p, r), n in sorted(reasons.items())],
        "authoritative_corpus_reference_profiles": 0,
        "gold": [{"profile": p, "surface": s, **dict(counts)} for (p, s), counts in sorted(gold_groups.items())],
        "lexical_only": {"availability": "available" if lexical_available else "unavailable",
                         "integrity": ("producer-digest-verified" if "lexical_results_sha256" in seal else
                                       "historical-unsealed" if lexical_available else "not-available"),
                         "query_states": dict(sorted(lexical_states.items())) if lexical_available else None, "groups": [
            {"library": library, "kind": kind, "queries": g["queries"], "unique_denominator": len(g["symbols"]),
             "catalog_positive_unique": len(g["present_symbols"]), "occurrence_denominator": g["occurrences"],
             "catalog_positive_occurrences": g["present_occurrences"], "query_states": dict(sorted(g["states"].items()))}
            for (library, kind), g in sorted(lexical_groups.items())] if lexical_available else None},
        "declared_library_strata": [
            {"library": library, "lexical_queries": sum(g["queries"] for (name, _), g in lexical_groups.items() if name == library.casefold()) if lexical_available else None,
             "note": "zero is unsampled demand, never proof of namespace absence" if lexical_available else "lexical evidence unavailable"}
            for library in ("VBA", "Excel", "MSForms", "Office", "Scripting", "VBIDE", "ADODB", "MSXML2", "unknown")],
        "warning": "Counterfactual queries, project bindings, unsupported sites and catalog presence are separate observations; no overall semantic accuracy or performance score.",
    }


def compare(before, after):
    b, a = verify_run(before), verify_run(after)
    if 2 in (b.get("evidence_contract"), a.get("evidence_contract")) and b.get("evidence_contract") != a.get("evidence_contract"):
        raise ValueError("unpaired comparison: evidence_contract")
    if b.get("gold_ledger_sha256") != a.get("gold_ledger_sha256"):
        raise ValueError("unpaired gold ledger input")
    gold_before, gold_after = [], []
    gold_available = (before / "gold-results.json").is_file()
    if gold_available != (after / "gold-results.json").is_file():
        raise ValueError("unpaired gold results input availability")
    if gold_available:
        gold_before = read_json(before / "gold-results.json")
        gold_after = read_json(after / "gold-results.json")
    def index_gold(results):
        indexed = {(r["id"], r["profile"], r["surface"]): r for r in results}
        if len(indexed) != len(results):
            raise ValueError("duplicate gold input IDs")
        return indexed
    gold_before, gold_after = index_gold(gold_before), index_gold(gold_after)
    if gold_before.keys() != gold_after.keys():
        raise ValueError("changed gold denominator")
    # Validate every site's evaluation inputs before considering observations/FP.
    for key in gold_before:
        for field in ("expected", "verdict", "config_sha256"):
            if gold_before[key][field] != gold_after[key][field]:
                raise ValueError(f"unpaired gold input: {key}/{field}")
    for field in ("manifest_sha256", "corpus_tree_sha256", "profiles", "parser",
                  "go_version", "goos", "goarch", "collector_tree_sha256"):
        if b[field] != a[field]:
            raise ValueError(f"unpaired comparison: {field}")
    for field in ("collection_mode", "selection_sha256", "cache_mode", "reference_profiles_sha256"):
        if b.get(field) != a.get(field):
            raise ValueError(f"unpaired comparison: {field}")
    if b.get("python_version") != a.get("python_version"):
        raise ValueError("unpaired comparison: python_version")
    changes = []
    metadata_changed = b["metadata_tree_sha256"] != a["metadata_tree_sha256"]
    binding_changed = b.get("binding_implementation_sha256") != a.get("binding_implementation_sha256")
    seen = set()
    # Pair deterministic raw order in one pass rather than retaining millions
    # of full row dictionaries in RAM. Order drift itself requires review.
    for old, new in zip_longest(rows(before / "sites.jsonl"), rows(after / "sites.jsonl")):
        if old is None or new is None or old["id"] != new["id"]:
            raise ValueError("changed site denominator/order; explicit review required")
        key = old["id"]
        if key in seen:
            raise ValueError("duplicate site IDs")
        seen.add(key)
        if old == new:
            continue
        # Metadata digest alone cannot establish causality. Mixed changes stay
        # unattributed until a controlled catalog-only/binder-only rerun exists.
        attribution = "requires-controlled-rerun"
        if metadata_changed and not binding_changed and "binding_implementation_sha256" in b:
            attribution = "catalog-only-implementation-delta"
        elif binding_changed and not metadata_changed:
            attribution = "binding-implementation-delta"
        changes.append({"id": key, "before": old, "after": new,
                        "attribution": attribution,
                        "metadata_changed": metadata_changed})
    if len(seen) != b["site_rows"] or len(seen) != a["site_rows"]:
        raise ValueError("site row count mismatch")
    gold_changes = []
    new_fp = []
    if gold_available:
        for key in sorted(gold_before):
            if gold_before[key] != gold_after[key]:
                gold_changes.append({"id": key, "before": gold_before[key], "after": gold_after[key]})
            if gold_after[key]["fp"] > gold_before[key]["fp"]:
                new_fp.append(key)
    evaluated_gold = any(r["verdict"] in ("valid", "invalid") for r in gold_before.values())
    return {"baseline_sha": b["source_sha"], "target_sha": a["source_sha"],
            "inputs": {"before": exported_input(before, b), "after": exported_input(after, a)},
            "aggregation_implementation_sha256": file_digest(Path(__file__)),
            "comparison_kind": "repeatability-only" if b["source_sha"] == a["source_sha"] else "before-after",
            "paired_site_rows": len(seen), "changed_rows": changes,
            "gold_input_pairing": "ledger-digest-and-result-inputs" if "gold_ledger_sha256" in b else "historical-result-inputs-only; ledger identity unavailable",
            "gold_changes": gold_changes, "new_false_positives": new_fp,
            "new_false_positive_gate": ("FAIL" if new_fp else
                                        "unavailable: no evaluated gold results" if not evaluated_gold else
                                        "no new FP within evaluated gold scope; inconclusive sites remain unevaluated")}


def main():
    parser = argparse.ArgumentParser(__doc__)
    parser.add_argument("run", type=Path)
    parser.add_argument("--after", type=Path)
    parser.add_argument("--out", type=Path, required=True)
    args = parser.parse_args()
    result = compare(args.run, args.after) if args.after else aggregate(args.run)
    args.out.write_text(json.dumps(result, indent=2, sort_keys=True) + "\n", encoding="utf-8")


if __name__ == "__main__":
    main()
