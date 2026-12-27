"""Detached positive-query evidence. Semantic contracts and counts are unchanged."""
import argparse
import json
import re
from pathlib import Path

import aggregate


def prepare(root):
    root = Path(root)
    seal = aggregate.verify_run(root)
    if seal.get("evidence_contract") != 3:
        raise ValueError("owned query requires saved-incomplete contract3")
    return {
        "seal": seal,
        "seal_sha256": aggregate.file_digest(root / "seal.json"),
        "rows": list(aggregate.rows(root / "sites.jsonl")),
        "descriptor": aggregate.read_json(root / "saved-profile.json"),
    }


def verify(root, semantic):
    root = Path(root)
    basis = prepare(semantic)
    seal = aggregate.strict_saved_json(root / "query-seal.json")
    expected = {"schema_version", "purpose", "producer_seal_sha256", "semantic_raw_sha256", "semantic_runtime_sha", "query_runtime_sha", "query_plan_sha256", "query_raw_sha256", "semantic_rows", "semantic_rows_modified", "FPFN", "oracle"}
    if set(seal) != expected or type(seal["schema_version"]) is not int or seal["schema_version"] != 1 or seal["purpose"] != "explicit-owned-Me-catalog-query-only":
        raise ValueError("unsupported query seal")
    if not re.fullmatch(r"[0-9a-f]{40}", seal["query_runtime_sha"]) or (seal["query_plan_sha256"] and not re.fullmatch(r"[0-9a-f]{64}", seal["query_plan_sha256"])):
        raise ValueError("invalid query implementation or plan identity")
    if type(seal["semantic_rows"]) is not int or type(seal["oracle"]) is not int:
        raise ValueError("invalid query counts")
    if (seal["producer_seal_sha256"] != basis["seal_sha256"] or seal["semantic_raw_sha256"] != basis["seal"]["raw_sha256"] or seal["semantic_runtime_sha"] != basis["seal"]["source_sha"] or seal["semantic_rows_modified"] is not False or seal["FPFN"] != "unavailable" or seal["oracle"] != 0):
        raise ValueError("query semantic identity mismatch")
    if aggregate.file_digest(root / "queries.json") != seal["query_raw_sha256"]:
        raise ValueError("query digest mismatch")
    rows = aggregate.strict_saved_json(root / "queries.json")
    if len(rows) != len(basis["rows"]) or len(rows) != seal["semantic_rows"]:
        raise ValueError("changed query denominator")
    attempted = positive = 0
    for i, (q, source) in enumerate(zip(rows, basis["rows"])):
        if set(q) != {"row_id", "row_index", "status", "reason", "receiver_type", "member", "member_info", "attempted"} or type(q["row_index"]) is not int or type(q["attempted"]) is not bool:
            raise ValueError("invalid query fields")
        if q["row_index"] != i or q["row_id"] != source["id"]:
            raise ValueError("query row identity mismatch")
        if q["status"] not in ("not_run", "unknown_member", "catalog_member_positive") or q["attempted"] != (q["status"] != "not_run"):
            raise ValueError("invalid query result")
        if (q["member_info"] is not None) != (q["status"] == "catalog_member_positive"):
            raise ValueError("query positive payload mismatch")
        if q["status"] == "catalog_member_positive" and (not isinstance(q["member_info"], dict) or str(q["member_info"].get("name", "")).casefold() != q["member"].casefold()):
            raise ValueError("query member identity mismatch")
        if q["attempted"] and (not seal["query_plan_sha256"] or source["fact"] != "member-expression" or not q["receiver_type"] or not q["member"]):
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
    a = p.parse_args()
    if a.mode == "verify" and a.semantic is None:
        p.error("verify requires --semantic")
    print(json.dumps(prepare(a.root) if a.mode == "prepare" else verify(a.root, a.semantic), sort_keys=True))


if __name__ == "__main__":
    main()
