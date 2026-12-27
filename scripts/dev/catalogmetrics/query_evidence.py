"""Detached positive-query evidence. Semantic contracts and counts are unchanged."""
import argparse
import json
import re
from pathlib import Path

import aggregate


def validate_member_info(info):
    strings = {"name", "summary", "return_type"}
    flags = {"read_only", "write_only", "default"}
    if type(info) is not dict or "name" not in info or set(info) - strings - flags - {"parameters"}:
        raise ValueError("invalid query member schema")
    if any(type(info[k]) is not str for k in strings & info.keys()) or any(type(info[k]) is not bool for k in flags & info.keys()):
        raise ValueError("invalid query member fields")
    if "parameters" in info:
        if type(info["parameters"]) is not list:
            raise ValueError("invalid query parameters")
        for param in info["parameters"]:
            if type(param) is not dict or "name" not in param or set(param) - {"name", "type", "optional", "param_array"}:
                raise ValueError("invalid query parameter schema")
            if any(type(param[k]) is not str for k in {"name", "type"} & param.keys()) or any(type(param[k]) is not bool for k in {"optional", "param_array"} & param.keys()):
                raise ValueError("invalid query parameter fields")


def prepare(root, fixture_project=None):
    root = Path(root)
    seal = aggregate.verify_run(root)
    if seal.get("evidence_contract") != 3:
        raise ValueError("owned query requires saved-incomplete contract3")
    sealed_fixture = seal.get("fixture_project_opt_in")
    if sealed_fixture:
        descriptor = aggregate.read_json(root / "saved-profile.json")
        selected = seal.get("selected_source_sha256", {})
        if (fixture_project != sealed_fixture or sealed_fixture != "owned-query-p01"
                or seal.get("fixture_project_origin") != "xlflow-owned-fixture"
                or seal.get("measurement_scope") != "registered-synthetic-fixture-only"
                or seal.get("real_project_accuracy_included") is not False
                or descriptor.get("project_id") != sealed_fixture
                or any(not name.startswith(sealed_fixture + "/") for name in selected)):
            raise ValueError("registered fixture opt-in does not match semantic run")
    elif fixture_project:
        raise ValueError("fixture opt-in requested for a non-fixture semantic run")
    return {
        "seal": seal,
        "seal_sha256": aggregate.file_digest(root / "seal.json"),
        "rows": list(aggregate.rows(root / "sites.jsonl")),
        "descriptor": aggregate.read_json(root / "saved-profile.json"),
    }


def verify(root, semantic, fixture_project=None):
    root = Path(root)
    basis = prepare(semantic, fixture_project)
    seal = aggregate.strict_saved_json(root / "query-seal.json")
    expected = {"schema_version", "purpose", "producer_seal_sha256", "semantic_raw_sha256", "semantic_runtime_sha", "query_runtime_sha", "query_plan_sha256", "query_raw_sha256", "semantic_rows", "semantic_rows_modified", "FPFN", "oracle"}
    fixture = basis["seal"].get("fixture_project_opt_in")
    if fixture:
        expected |= {"fixture_project_opt_in", "fixture_project_origin"}
    if type(seal) is not dict or set(seal) != expected or type(seal["schema_version"]) is not int or seal["schema_version"] != 1 or seal["purpose"] != "explicit-owned-Me-catalog-query-only":
        raise ValueError("unsupported query seal")
    if fixture and (seal["fixture_project_opt_in"] != fixture or seal["fixture_project_origin"] != "xlflow-owned-fixture"):
        raise ValueError("query fixture scope mismatch")
    if any(type(seal[k]) is not str for k in expected - {"schema_version", "semantic_rows", "semantic_rows_modified", "oracle"}):
        raise ValueError("invalid query identity fields")
    if not re.fullmatch(r"[0-9a-f]{40}", seal["query_runtime_sha"]) or (seal["query_plan_sha256"] and not re.fullmatch(r"[0-9a-f]{64}", seal["query_plan_sha256"])):
        raise ValueError("invalid query implementation or plan identity")
    if type(seal["semantic_rows"]) is not int or type(seal["oracle"]) is not int:
        raise ValueError("invalid query counts")
    if (seal["producer_seal_sha256"] != basis["seal_sha256"] or seal["semantic_raw_sha256"] != basis["seal"]["raw_sha256"] or seal["semantic_runtime_sha"] != basis["seal"]["source_sha"] or seal["semantic_rows_modified"] is not False or seal["FPFN"] != "unavailable" or seal["oracle"] != 0):
        raise ValueError("query semantic identity mismatch")
    if aggregate.file_digest(root / "queries.json") != seal["query_raw_sha256"]:
        raise ValueError("query digest mismatch")
    rows = aggregate.strict_saved_json(root / "queries.json")
    if type(rows) is not list or len(rows) != len(basis["rows"]) or len(rows) != seal["semantic_rows"]:
        raise ValueError("changed query denominator")
    attempted = positive = 0
    for i, (q, source) in enumerate(zip(rows, basis["rows"])):
        if type(q) is not dict or set(q) != {"row_id", "row_index", "status", "reason", "receiver_type", "member", "member_info", "attempted"} or type(q["row_index"]) is not int or type(q["attempted"]) is not bool:
            raise ValueError("invalid query fields")
        if any(type(q[k]) is not str for k in ("row_id", "status", "reason", "receiver_type", "member")):
            raise ValueError("invalid query string fields")
        if q["row_index"] != i or q["row_id"] != source["id"]:
            raise ValueError("query row identity mismatch")
        if q["status"] not in ("not_run", "unknown_member", "catalog_member_positive") or q["attempted"] != (q["status"] != "not_run"):
            raise ValueError("invalid query result")
        if (q["member_info"] is not None) != (q["status"] == "catalog_member_positive"):
            raise ValueError("query positive payload mismatch")
        if q["status"] == "catalog_member_positive":
            validate_member_info(q["member_info"])
            if q["member_info"]["name"].casefold() != q["member"].casefold():
                raise ValueError("query member identity mismatch")
        if q["attempted"] and (not seal["query_plan_sha256"] or source["fact"] != "member-expression" or source.get("source_kind") != "form" or not q["receiver_type"] or not q["member"]):
            raise ValueError("attempted query without proof identity")
        if not q["reason"]:
            raise ValueError("query explanation missing")
        attempted += q["attempted"]
        positive += q["status"] == "catalog_member_positive"
    return {"query_records": len(rows), "attempted_queries": attempted, "catalog_member_positive": positive, "not_run": len(rows) - attempted, "semantic_rows_modified": False, "FPFN": "unavailable", "oracle": 0}


def main():
    p = argparse.ArgumentParser(__doc__)
    p.add_argument("mode", choices=("prepare", "verify"))
    p.add_argument("root", type=Path)
    p.add_argument("--semantic", type=Path)
    p.add_argument("--fixture-project")
    a = p.parse_args()
    if a.mode == "verify" and a.semantic is None:
        p.error("verify requires --semantic")
    print(json.dumps(prepare(a.root, a.fixture_project) if a.mode == "prepare" else verify(a.root, a.semantic, a.fixture_project), sort_keys=True))


if __name__ == "__main__":
    main()
