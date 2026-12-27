"""Deterministic aggregation and strictly paired comparison of developer evidence."""

import argparse
from collections import Counter, defaultdict
import hashlib
from itertools import zip_longest
import json
import re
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


def _registered_fixture_scopes(manifest_path=None):
    if manifest_path is None:
        manifest_path = Path(__file__).resolve().parents[3] / "testdata" / "static-analysis-corpus" / "manifest.json"
    manifest = read_json(manifest_path)
    projects = manifest.get("projects") if isinstance(manifest, dict) else None
    if not isinstance(projects, list):
        raise ValueError("source corpus manifest has no project registry")
    registered = {}
    for project in projects:
        if not isinstance(project, dict):
            continue
        source = project.get("source")
        if not isinstance(source, dict) or source.get("origin") != "xlflow-owned-fixture":
            continue
        project_id = project.get("id")
        source_path = source.get("path")
        destination_path = project.get("path")
        if (project.get("enabled") is not False
                or not isinstance(project_id, str)
                or re.fullmatch(r"[a-z0-9][a-z0-9._-]*", project_id) is None
                or source_path != f"fixtures/{project_id}"
                or destination_path != f"projects/third_party/{project_id}"):
            raise ValueError("source corpus manifest has invalid owned-fixture scope")
        if project_id in registered:
            raise ValueError("source corpus manifest has duplicate owned-fixture identity")
        registered[project_id] = {"source_path": source_path, "destination_path": destination_path}
    return registered


def _recorded_registered_fixture_identity(root, seal, registered):
    selected = seal.get("selected_source_sha256")
    if isinstance(selected, dict):
        for key in selected:
            if not isinstance(key, str):
                continue
            project_id, separator, _ = key.partition("/")
            if separator and project_id in registered:
                return project_id

    declared_digest = seal.get("saved_profile_sha256")
    descriptor_path = root / "saved-profile.json"
    if (isinstance(declared_digest, str) and descriptor_path.is_file()
            and file_digest(descriptor_path) == declared_digest):
        try:
            descriptor = strict_saved_json(descriptor_path)
        except (OSError, ValueError):
            descriptor = None
        project_id = descriptor.get("project_id") if isinstance(descriptor, dict) else None
        if isinstance(project_id, str) and project_id in registered:
            return project_id
    return None


def verify_run(root):
    seal = read_json(root / "seal.json")
    fixture_fields = ("fixture_project_opt_in", "fixture_project_origin", "measurement_scope",
                      "real_project_accuracy_included")
    if seal.get("evidence_contract") != 3 and any(field in seal for field in fixture_fields):
        raise ValueError("registered fixture scope requires evidence contract 3")
    if seal.get("evidence_contract") != 3 and ("selected_source_sha256" in seal or "saved_profile_sha256" in seal):
        registered = _registered_fixture_scopes()
        fixture_project = _recorded_registered_fixture_identity(root, seal, registered)
        if fixture_project is not None:
            raise ValueError("registered fixture identity requires evidence contract 3")
    if "evidence_contract" in seal:
        if seal["evidence_contract"] not in (1, 2, 3):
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
    if seal.get("evidence_contract") == 3:
        verify_saved_profile(root, seal)
    return seal


def strict_saved_json(path):
    def pairs(items):
        result = {}
        for key, value in items:
            if key in result:
                raise ValueError("duplicate saved-profile field")
            result[key] = value
        return result
    return json.loads(path.read_text(encoding="utf-8"), object_pairs_hook=pairs)


def verify_saved_profile(root, seal):
    """Contract 3 is an explicitly incomplete, owner-asserted bounded cohort.

    This checks producer evidence consistency, not workbook authenticity or
    licensing rights. It never opens a raw inventory or follows reference paths.
    """
    if type(seal.get("evidence_contract")) is not int or strict_saved_json(root / "seal.json") != seal:
        raise ValueError("saved-profile seal mismatch")
    identity = ("saved_profile_sha256", "saved_profile_manifest_sha256",
                "saved_inventory_sha256", "saved_provenance_sha256",
                "reference_profiles_sha256", "selection_sha256")
    sha = lambda value: isinstance(value, str) and re.fullmatch(r"[0-9a-f]{64}", value) is not None
    revision = lambda value: isinstance(value, str) and re.fullmatch(r"[0-9a-f]{40}", value) is not None
    if any(not sha(seal.get(field)) for field in identity):
        raise ValueError("saved-profile digest identity required")
    for field in ("source_sha", "compiled_revision", "collector_head_sha"):
        if not revision(seal.get(field)):
            raise ValueError("saved-profile compiled/source revision required")
    if (seal.get("collection_mode") != "bounded-canonical-selected-files-saved-incomplete"
            or seal.get("cache_mode") not in ("cold", "warm")
            or seal.get("project_binding_complete") is not False
            or seal.get("reference_list_complete") is not False
            or type(seal.get("authoritative_corpus_reference_profiles")) is not int
            or seal["authoritative_corpus_reference_profiles"] != 0
            or type(seal.get("gold_sites")) is not int or seal["gold_sites"] != 0
            or read_json(root / "gold-results.json") != []
            or seal.get("gold_ledger_sha256") != seal["selection_sha256"]
            or seal.get("lexical_profile") != "legacy-unscoped-catalog-presence"
            or seal.get("source_role") != "owner-asserted-stored-incomplete"
            or not revision(seal.get("cohort_revision"))):
        raise ValueError("saved-profile scope or completeness violation")
    profile_path = root / "saved-profile.json"
    if file_digest(profile_path) != seal["saved_profile_sha256"] or seal["reference_profiles_sha256"] != seal["saved_profile_sha256"]:
        raise ValueError("saved-profile descriptor digest mismatch")
    p = strict_saved_json(profile_path)
    expected_fields = {"schema_version", "name", "project_id", "role", "origin", "cohort_revision",
                       "manifest_sha256", "inventory_sha256", "provenance_sha256", "license_sha256",
                       "selection_sha256", "selected_source_sha256", "selected_inventory_sha256",
                       "reference_list_complete", "selected_reference_count", "decoded_reference_count",
                       "excluded_reference_count", "has_selection_warnings", "incomplete_reasons"}
    if not isinstance(p, dict) or set(p) != expected_fields:
        raise ValueError("saved-profile descriptor fields mismatch")
    if (type(p["schema_version"]) is not int or p["schema_version"] != 1
            or not isinstance(p["name"], str) or not re.fullmatch(r"saved-incomplete:[A-Za-z0-9_-]{1,64}", p["name"])
            or not isinstance(p["project_id"], str) or not re.fullmatch(r"[a-z0-9][a-z0-9._-]*", p["project_id"])
            or p["origin"] != "source-owned-synthetic" or p["role"] != seal["source_role"]
            or p["reference_list_complete"] is not False
            or type(p["has_selection_warnings"]) is not bool
            or not sha(p["selected_inventory_sha256"])
            or p["incomplete_reasons"] != ["effective-identity-and-installed-availability-unknown",
                                           "reference-list-incomplete", "selected-project-incomplete"]):
        raise ValueError("saved-profile descriptor scope mismatch")
    for field, sealed in (("manifest_sha256", "saved_profile_manifest_sha256"),
                          ("inventory_sha256", "saved_inventory_sha256"),
                          ("provenance_sha256", "saved_provenance_sha256"),
                          ("selection_sha256", "selection_sha256"), ("cohort_revision", "cohort_revision")):
        if p[field] != seal[sealed]:
            raise ValueError("saved-profile input identity mismatch")
    licenses = p["license_sha256"]
    if not isinstance(licenses, list) or not 1 <= len(licenses) <= 8 or any(not sha(x) for x in licenses) or licenses != sorted(licenses):
        raise ValueError("saved-profile license identities required")
    counts = [p[field] for field in ("selected_reference_count", "decoded_reference_count", "excluded_reference_count")]
    if any(type(x) is not int or x < 0 for x in counts) or counts[0] + counts[2] != counts[1]:
        raise ValueError("saved-profile selection counts mismatch")
    selected = p["selected_source_sha256"]
    if not isinstance(selected, dict) or not 1 <= len(selected) <= 8 or selected != seal.get("selected_source_sha256"):
        raise ValueError("saved-profile source cohort mismatch")
    for name, value in selected.items():
        parts = name.split("/")
        if (len(parts) < 2 or parts[0] != p["project_id"] or any(x in ("", ".", "..") for x in parts)
                or "\\" in name or ":" in name or not sha(value)):
            raise ValueError("saved-profile source identity invalid")
    fixture_fields = ("fixture_project_opt_in", "fixture_project_origin", "measurement_scope",
                      "real_project_accuracy_included")
    if p["project_id"] == "owned-query-p01" and not all(field in seal for field in fixture_fields):
        raise ValueError("registered fixture scope is required for owned-query-p01")
    if "fixture_project_opt_in" in seal:
        fixture = seal.get("fixture_project_opt_in")
        if (fixture != "owned-query-p01" or seal.get("fixture_project_origin") != "xlflow-owned-fixture"
                or seal.get("measurement_scope") != "registered-synthetic-fixture-only"
                or seal.get("real_project_accuracy_included") is not False or p["project_id"] != fixture
                or any(not name.startswith(fixture + "/") for name in selected)):
            raise ValueError("registered fixture scope mismatch")
    elif any(field in seal for field in ("fixture_project_origin", "measurement_scope", "real_project_accuracy_included")):
        raise ValueError("partial registered fixture scope")
    if type(seal.get("selected_documents")) is not int or seal["selected_documents"] != len(selected):
        raise ValueError("saved-profile document count mismatch")
    if seal["profiles"] != [{"name": p["name"], "evidence": p["role"], "inventory": {"complete": False}}]:
        raise ValueError("saved-profile public profile mismatch")
    if seal["profiles"][0]["inventory"]["complete"] is not False:
        raise ValueError("saved-profile reference completeness must be boolean false")
    seen = set()
    for r in rows(root / "sites.jsonl"):
        if (r["id"] in seen or r["profile"] != p["name"] or r["project"] != p["project_id"]
                or r["project"] + "/" + r["file"] not in selected
                or r["reference_list_complete"] is not False or r["project_binding_complete"] is not False
                or r["state"] not in ("resolved", "incomplete")
                or type(r["namespace_complete"]) is not bool):
            raise ValueError("saved-profile row cohort/completeness violation")
        if r["fact"] == "call" and r["canonical_binding"] == "external" and (r["state"] != "incomplete" or r["library"] != "unknown"):
            raise ValueError("saved-profile external placeholder promoted")
        seen.add(r["id"])
    if len(seen) != seal["site_rows"] or not seen:
        raise ValueError("saved-profile row denominator mismatch")


CALL_CLASSIFICATION_POLICY = "canonical-external-call-is-unverified-v1"


def exported_input(root, seal):
    """Export recorded scope and byte identities without guessing missing history."""
    scope_fields = ("evidence_contract", "collection_mode", "project_binding_complete", "projects",
                    "selected_documents", "selection_sha256", "reference_profiles_sha256", "profiles",
                    "cache_mode", "cache_scope", "generated_cache", "fixture_project_opt_in",
                    "fixture_project_origin", "measurement_scope", "real_project_accuracy_included")
    identity_fields = ("source_sha", "collector_head_sha", "compiled_revision", "collector_tree_sha256",
                       "raw_sha256", "manifest_sha256", "corpus_tree_sha256", "metadata_tree_sha256",
                       "binding_implementation_sha256", "selected_source_sha256", "gold_ledger_sha256",
                       "gold_results_sha256", "lexical_results_sha256", "parser", "go_version",
                       "goos", "goarch", "python_version")
    result = {
        "scope": {field: seal.get(field, "unknown") for field in scope_fields},
        "identity": {"seal_sha256": file_digest(root / "seal.json"),
                     **{field: seal.get(field, "unknown") for field in identity_fields}},
    }
    if seal.get("evidence_contract") == 3:
        for field in ("source_role", "reference_list_complete", "authoritative_corpus_reference_profiles", "lexical_profile"):
            result["scope"][field] = seal[field]
        for field in ("cohort_revision", "saved_profile_sha256", "saved_profile_manifest_sha256",
                      "saved_inventory_sha256", "saved_provenance_sha256"):
            result["identity"][field] = seal[field]
    return result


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
    if 3 in (b.get("evidence_contract"), a.get("evidence_contract")) and b.get("evidence_contract") != a.get("evidence_contract"):
        raise ValueError("unpaired comparison: evidence_contract")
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
    if "fixture_project_opt_in" in b or "fixture_project_opt_in" in a:
        for field in ("fixture_project_opt_in", "fixture_project_origin", "measurement_scope", "real_project_accuracy_included"):
            if b.get(field) != a.get(field):
                raise ValueError(f"unpaired comparison: {field}")
    if b.get("evidence_contract") == 3:
        for field in ("saved_profile_sha256", "saved_profile_manifest_sha256", "saved_inventory_sha256",
                      "saved_provenance_sha256", "cohort_revision", "source_role", "lexical_profile"):
            if b[field] != a[field]:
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
