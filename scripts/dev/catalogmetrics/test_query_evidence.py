"""Detached query evidence controls. No corpus, Go or Office execution."""
import json
from pathlib import Path
import tempfile
import unittest

import aggregate
import query_evidence
import test_saved_profile as saved


class QueryEvidenceTest(unittest.TestCase):
    def rewrite_query(self, output, rows, seal):
        (output / "queries.json").write_text(json.dumps(rows), encoding="utf-8")
        seal["query_raw_sha256"] = aggregate.file_digest(output / "queries.json")
        (output / "query-seal.json").write_text(json.dumps(seal), encoding="utf-8")

    def positive_fixture(self, base, source_kind="form"):
        semantic, output, rows, seal = self.fixture(base)
        original = list(aggregate.rows(semantic / "sites.jsonl"))[0]
        original.update(fact="member-expression", source_kind=source_kind,
                        measurement="unsupported-member-binding", canonical_binding="not_attempted")
        (semantic / "sites.jsonl").write_text(json.dumps(original) + "\n", encoding="utf-8")
        semantic_seal = aggregate.read_json(semantic / "seal.json")
        semantic_seal["raw_sha256"] = aggregate.file_digest(semantic / "sites.jsonl")
        (semantic / "seal.json").write_text(json.dumps(semantic_seal), encoding="utf-8")
        seal.update(producer_seal_sha256=aggregate.file_digest(semantic / "seal.json"),
                    semantic_raw_sha256=semantic_seal["raw_sha256"], query_plan_sha256="a" * 64)
        rows[0].update(status="catalog_member_positive", reason="owned-Me-catalog-query-only",
                       receiver_type="MSForms.TextBox", member="Text",
                       member_info={"name": "Text", "return_type": "String"}, attempted=True)
        self.rewrite_query(output, rows, seal)
        return semantic, output, rows, seal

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

    def register_fixture_scope(self, semantic):
        seal = aggregate.read_json(semantic / "seal.json")
        descriptor = aggregate.read_json(semantic / "saved-profile.json")
        records = list(aggregate.rows(semantic / "sites.jsonl"))
        fixture = "owned-query-p01"
        source_hash = next(iter(descriptor["selected_source_sha256"].values()))
        descriptor["project_id"] = fixture
        descriptor["selected_source_sha256"] = {fixture + "/Main.bas": source_hash}
        for record in records:
            record["project"] = fixture
        (semantic / "saved-profile.json").write_text(json.dumps(descriptor), encoding="utf-8")
        (semantic / "sites.jsonl").write_text("".join(json.dumps(record) + "\n" for record in records), encoding="utf-8")
        descriptor_hash = aggregate.file_digest(semantic / "saved-profile.json")
        seal.update(saved_profile_sha256=descriptor_hash, reference_profiles_sha256=descriptor_hash,
                    selected_source_sha256=descriptor["selected_source_sha256"], raw_sha256=aggregate.file_digest(semantic / "sites.jsonl"),
                    fixture_project_opt_in=fixture, fixture_project_origin="xlflow-owned-fixture",
                    measurement_scope="registered-synthetic-fixture-only", real_project_accuracy_included=False)
        (semantic / "seal.json").write_text(json.dumps(seal), encoding="utf-8")
        return fixture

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

    def test_fix1_valid_positive_unknown_and_false_optional_fields(self):
        with tempfile.TemporaryDirectory() as tmp:
            semantic, output, rows, seal = self.positive_fixture(Path(tmp))
            rows[0]["member_info"].update(read_only=False, write_only=False, default=False,
                                         parameters=[{"name": "value", "type": "String", "optional": False, "param_array": False}])
            self.rewrite_query(output, rows, seal)
            result = query_evidence.verify(output, semantic)
            self.assertEqual((result["attempted_queries"], result["catalog_member_positive"], result["query_records"]), (1, 1, 1))
            rows[0].update(status="unknown_member", member_info=None, reason="partial-catalog-no-positive")
            self.rewrite_query(output, rows, seal)
            result = query_evidence.verify(output, semantic)
            self.assertEqual((result["attempted_queries"], result["catalog_member_positive"]), (1, 0))

    def test_fix1_reject_nonstring_identities_and_rows(self):
        for value in [None, False, True, 0, 1, [], {}, {"known": False}]:
            for field in ["query_plan_sha256", "query_runtime_sha"]:
                with self.subTest(field=field, value=value), tempfile.TemporaryDirectory() as tmp:
                    semantic, output, rows, seal = self.fixture(Path(tmp))
                    seal[field] = value
                    self.rewrite_query(output, rows, seal)
                    with self.assertRaises(ValueError):
                        query_evidence.verify(output, semantic)
            for field in ["reason", "receiver_type", "member"]:
                with self.subTest(field=field, value=value), tempfile.TemporaryDirectory() as tmp:
                    semantic, output, rows, seal = self.positive_fixture(Path(tmp))
                    rows[0][field] = value
                    self.rewrite_query(output, rows, seal)
                    with self.assertRaises(ValueError):
                        query_evidence.verify(output, semantic)

    def test_fix1_reject_unknown_member_schema_and_wrong_types(self):
        invalid = [{}, None, False, {"name": 1}, {"name": False}, {"name": {"known": False}},
                   {"name": "Text", "known": False}, {"name": "Text", "return_type": None},
                   {"name": "Text", "read_only": 0}, {"name": "Text", "default": "false"},
                   {"name": "Text", "parameters": None}, {"name": "Text", "parameters": [False]},
                   {"name": "Text", "parameters": [{"name": "x", "optional": 1}]},
                   {"name": "Text", "parameters": [{"name": "x", "known": False}]}]
        for info in invalid:
            with self.subTest(info=info), tempfile.TemporaryDirectory() as tmp:
                semantic, output, rows, seal = self.positive_fixture(Path(tmp))
                rows[0]["member_info"] = info
                self.rewrite_query(output, rows, seal)
                with self.assertRaises(ValueError):
                    query_evidence.verify(output, semantic)

    def test_fix1_attempted_query_requires_form_source(self):
        for source_kind in ["standard", "class", None, False]:
            with self.subTest(source_kind=source_kind), tempfile.TemporaryDirectory() as tmp:
                semantic, output, _, _ = self.positive_fixture(Path(tmp), source_kind)
                with self.assertRaises(ValueError):
                    query_evidence.verify(output, semantic)

    def test_fix1_positive_proof_and_payload_conditions(self):
        for mutation in ["empty_plan", "wrong_member", "null_payload", "false_attempted", "missing_receiver"]:
            with self.subTest(mutation=mutation), tempfile.TemporaryDirectory() as tmp:
                semantic, output, rows, seal = self.positive_fixture(Path(tmp))
                if mutation == "empty_plan":
                    seal["query_plan_sha256"] = ""
                elif mutation == "wrong_member":
                    rows[0]["member_info"]["name"] = "Value"
                elif mutation == "null_payload":
                    rows[0]["member_info"] = None
                elif mutation == "false_attempted":
                    rows[0]["attempted"] = False
                else:
                    del rows[0]["receiver_type"]
                self.rewrite_query(output, rows, seal)
                with self.assertRaises(ValueError):
                    query_evidence.verify(output, semantic)

    def test_registered_fixture_requires_exact_optin_and_matching_query_seal(self):
        with tempfile.TemporaryDirectory() as tmp:
            semantic, output, _, query_seal = self.fixture(Path(tmp))
            with self.assertRaises(ValueError):
                query_evidence.prepare(semantic, "owned-query-p01")
            fixture = self.register_fixture_scope(semantic)
            with self.assertRaises(ValueError):
                query_evidence.prepare(semantic)
            with self.assertRaises(ValueError):
                query_evidence.prepare(semantic, "other-fixture")
            prepared = query_evidence.prepare(semantic, fixture)
            self.assertEqual(prepared["descriptor"]["project_id"], fixture)
            query_seal.update(producer_seal_sha256=aggregate.file_digest(semantic / "seal.json"),
                              semantic_raw_sha256=prepared["seal"]["raw_sha256"],
                              semantic_runtime_sha=prepared["seal"]["source_sha"],
                              fixture_project_opt_in=fixture, fixture_project_origin="xlflow-owned-fixture")
            (output / "query-seal.json").write_text(json.dumps(query_seal), encoding="utf-8")
            result = query_evidence.verify(output, semantic, fixture)
            self.assertEqual((result["query_records"], result["attempted_queries"], result["not_run"]), (1, 0, 1))
            query_seal["fixture_project_opt_in"] = "other-fixture"
            (output / "query-seal.json").write_text(json.dumps(query_seal), encoding="utf-8")
            with self.assertRaises(ValueError):
                query_evidence.verify(output, semantic, fixture)

    def test_registered_fixture_rejects_partial_or_changed_semantic_marker(self):
        for field, value in [("fixture_project_origin", "tree-sitter-vba"),
                             ("fixture_project_opt_in", "other-fixture"),
                             ("real_project_accuracy_included", True)]:
            with self.subTest(field=field, value=value), tempfile.TemporaryDirectory() as tmp:
                semantic, _, _, _ = self.fixture(Path(tmp))
                fixture = self.register_fixture_scope(semantic)
                seal = aggregate.read_json(semantic / "seal.json")
                seal[field] = value
                (semantic / "seal.json").write_text(json.dumps(seal), encoding="utf-8")
                with self.assertRaises(ValueError):
                    query_evidence.prepare(semantic, fixture)

    def test_registered_fixture_requires_all_scope_markers_even_when_all_are_missing(self):
        with tempfile.TemporaryDirectory() as tmp:
            semantic, _, _, _ = self.fixture(Path(tmp))
            self.register_fixture_scope(semantic)
            seal = aggregate.read_json(semantic / "seal.json")
            for field in ("fixture_project_opt_in", "fixture_project_origin", "measurement_scope",
                          "real_project_accuracy_included"):
                del seal[field]
            (semantic / "seal.json").write_text(json.dumps(seal), encoding="utf-8")
            with self.assertRaisesRegex(ValueError, "registered fixture scope is required"):
                aggregate.verify_run(semantic)
            with self.assertRaisesRegex(ValueError, "registered fixture scope is required"):
                query_evidence.prepare(semantic)


if __name__ == "__main__":
    unittest.main()
