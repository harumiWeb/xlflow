"""Detached query evidence controls. No corpus, Go or Office execution."""
import json
from pathlib import Path
import tempfile
import unittest

import aggregate
import query_evidence
import test_saved_profile as saved


class QueryEvidenceTest(unittest.TestCase):
    def fixture(self, base):
        semantic = base / "semantic"
        s, p, r = saved.SavedProfileEvidenceTest().fixture(semantic)
        output = base / "query"
        output.mkdir()
        rows = [{"row_id": r["id"], "row_index": 0, "status": "not_run",
                 "reason": "owned-pair-not-provided", "receiver_type": "", "member": "",
                 "member_info": None, "attempted": False}]
        (output / "queries.json").write_text(json.dumps(rows), encoding="utf-8")
        seal = {"schema_version": 1, "purpose": "explicit-owned-Me-catalog-query-only",
                "producer_seal_sha256": aggregate.file_digest(semantic / "seal.json"),
                "semantic_raw_sha256": s["raw_sha256"], "semantic_runtime_sha": s["source_sha"],
                "query_runtime_sha": "d" * 40, "query_plan_sha256": "",
                "query_raw_sha256": aggregate.file_digest(output / "queries.json"),
                "semantic_rows": 1, "semantic_rows_modified": False, "FPFN": "unavailable", "oracle": 0}
        (output / "query-seal.json").write_text(json.dumps(seal), encoding="utf-8")
        return semantic, output, rows, seal

    def test_P17_P19_unknown_retained_and_semantic_immutable(self):
        with tempfile.TemporaryDirectory() as tmp:
            semantic, output, _, _ = self.fixture(Path(tmp))
            before = {p.name: p.read_bytes() for p in semantic.iterdir() if p.is_file()}
            result = query_evidence.verify(output, semantic)
            self.assertEqual((result["query_records"], result["attempted_queries"], result["not_run"]), (1, 0, 1))
            self.assertEqual(result["FPFN"], "unavailable")
            self.assertEqual(before, {p.name: p.read_bytes() for p in semantic.iterdir() if p.is_file()})

    def test_P18_seal_and_scope_tampering(self):
        for field, value in [("schema_version", 2), ("producer_seal_sha256", saved.sha("other")),
                             ("schema_version", True), ("oracle", False),
                             ("semantic_raw_sha256", saved.sha("other")), ("semantic_runtime_sha", "e" * 40),
                             ("semantic_rows", 2), ("semantic_rows_modified", True), ("oracle", 1),
                             ("FPFN", "passed"), ("query_raw_sha256", saved.sha("other"))]:
            with self.subTest(field=field), tempfile.TemporaryDirectory() as tmp:
                semantic, output, _, seal = self.fixture(Path(tmp))
                seal[field] = value
                (output / "query-seal.json").write_text(json.dumps(seal), encoding="utf-8")
                with self.assertRaises(ValueError):
                    query_evidence.verify(output, semantic)

    def test_P18_duplicate_fields(self):
        with tempfile.TemporaryDirectory() as tmp:
            semantic, output, _, _ = self.fixture(Path(tmp))
            (output / "query-seal.json").write_text('{"schema_version":1,"schema_version":1}', encoding="utf-8")
            with self.assertRaises(ValueError):
                query_evidence.verify(output, semantic)

    def test_P20_no_fabricated_attempt_or_changed_rows(self):
        mutations = [lambda r: r.update(row_id="foreign"), lambda r: r.update(row_index=1),
                     lambda r: r.update(attempted=True), lambda r: r.update(status="resolved"),
                     lambda r: r.update(member_info={"name": "Text"}), lambda r: r.update(extra=True)]
        for mutate in mutations:
            with tempfile.TemporaryDirectory() as tmp:
                semantic, output, rows, seal = self.fixture(Path(tmp))
                mutate(rows[0])
                (output / "queries.json").write_text(json.dumps(rows), encoding="utf-8")
                seal["query_raw_sha256"] = aggregate.file_digest(output / "queries.json")
                (output / "query-seal.json").write_text(json.dumps(seal), encoding="utf-8")
                with self.assertRaises(ValueError):
                    query_evidence.verify(output, semantic)


if __name__ == "__main__":
    unittest.main()
