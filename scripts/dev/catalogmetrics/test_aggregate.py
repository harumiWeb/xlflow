import json
from pathlib import Path
import tempfile
import unittest

import aggregate


class EvidenceComparisonTest(unittest.TestCase):
    def test_bounded_selection_mode_and_reference_pairing(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            contract = {"collection_mode": "bounded-canonical-selected-files", "selection_sha256": "fixed-sites",
                        "cache_mode": "cold", "reference_profiles_sha256": "six-profiles"}
            self.run_fixture(root / "before", [], **contract)
            self.run_fixture(root / "same", [], **contract)
            aggregate.compare(root / "before", root / "same")
            for field in contract:
                self.run_fixture(root / field, [], **dict(contract, **{field: "different"}))
                with self.subTest(field=field), self.assertRaisesRegex(ValueError, field):
                    aggregate.compare(root / "before", root / field)

    def test_fp_gate_requires_evaluated_gold_and_preserves_failure(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            common = {"id": "site", "profile": "portable-only", "surface": "lint",
                      "config_sha256": "config", "fp": 0}
            cases = [("empty", None, 0, "unavailable"),
                     ("all-inconclusive", "inconclusive", 0, "unavailable"),
                     ("valid", "valid", 0, "no new FP"),
                     ("invalid", "invalid", 0, "no new FP"),
                     ("observed-fp-increase", "valid", 1, "FAIL"),
                     ("failure-precedes-unavailable", "inconclusive", 1, "FAIL")]
            for name, verdict, new_fp, expected_gate in cases:
                before, after = root / (name + "-before"), root / (name + "-after")
                self.run_fixture(before, [])
                self.run_fixture(after, [])
                records = [] if verdict is None else [dict(common, verdict=verdict, expected={"verdict": verdict})]
                self.write_gold(before, records)
                self.write_gold(after, [dict(r, fp=new_fp) for r in records])
                original = (before / "gold-results.json").read_bytes(), (after / "gold-results.json").read_bytes()
                with self.subTest(case=name):
                    result = aggregate.compare(before, after)
                    self.assertTrue(result["new_false_positive_gate"].startswith(expected_gate), result)
                    self.assertEqual(len(result["new_false_positives"]), new_fp)
                    self.assertEqual(original, ((before / "gold-results.json").read_bytes(),
                                                (after / "gold-results.json").read_bytes()))

    def write_gold(self, root, records):
        path = root / "gold-results.json"
        path.write_text(json.dumps(records), encoding="utf-8")
        seal = aggregate.read_json(root / "seal.json")
        seal["gold_results_sha256"] = aggregate.file_digest(path)
        (root / "seal.json").write_text(json.dumps(seal), encoding="utf-8")

    def test_gold_inputs_are_paired_before_fp_gate(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            gold = {"id": "site", "profile": "portable-only", "surface": "lint", "fp": 1,
                    "config_sha256": "config", "verdict": "valid",
                    "expected": {"verdict": "valid", "code": "VB029", "severity": "warning", "count": 0,
                                 "range": {"start_line": 1}}}
            self.run_fixture(root / "before", [])
            self.write_gold(root / "before", [gold])
            mutations = [{"verdict": "inconclusive", "expected": dict(gold["expected"], verdict="inconclusive"), "fp": 0},
                         {"config_sha256": "changed"},
                         {"expected": dict(gold["expected"], count=2)}]
            for i, mutation in enumerate(mutations):
                after = root / str(i)
                self.run_fixture(after, [])
                self.write_gold(after, [dict(gold, **mutation)])
                with self.subTest(mutation=mutation), self.assertRaisesRegex(ValueError, "gold.*input"):
                    aggregate.compare(root / "before", after)
            self.run_fixture(root / "observation", [])
            self.write_gold(root / "observation", [dict(gold, fp=2, observed=[{"code": "VB029"}])])
            result = aggregate.compare(root / "before", root / "observation")
            self.assertEqual(result["new_false_positive_gate"], "FAIL")
            self.assertEqual(len(result["gold_changes"]), 1)

    def test_ledger_identity_and_explicit_no_ledger(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            self.run_fixture(root / "before", [], gold_ledger_sha256="ledger-a")
            for i, identity in enumerate(("ledger-b", "no-ledger", None)):
                after = root / str(i)
                self.run_fixture(after, [], **({} if identity is None else {"gold_ledger_sha256": identity}))
                with self.subTest(identity=identity), self.assertRaisesRegex(ValueError, "gold.*input"):
                    aggregate.compare(root / "before", after)
            self.run_fixture(root / "none-a", [], gold_ledger_sha256="no-ledger")
            self.run_fixture(root / "none-b", [], gold_ledger_sha256="no-ledger")
            self.assertEqual(aggregate.compare(root / "none-a", root / "none-b")["paired_site_rows"], 0)

    def test_lexical_missing_zero_and_tampering_are_distinct(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            self.run_fixture(root / "historical", [])
            result = aggregate.aggregate(root / "historical")
            self.assertEqual(result["lexical_only"]["availability"], "unavailable")
            self.assertIsNone(result["declared_library_strata"][0]["lexical_queries"])
            (root / "historical" / "lexical-results.json").write_text('{"rows": []}', encoding="utf-8")
            self.assertEqual(aggregate.aggregate(root / "historical")["lexical_only"]["integrity"], "historical-unsealed")
            zero = root / "zero"
            self.run_fixture(zero, [])
            stream = zero / "lexical-results.json"
            stream.write_text('{"rows": []}', encoding="utf-8")
            seal = aggregate.read_json(zero / "seal.json")
            (zero / "gold-results.json").write_text('[]', encoding="utf-8")
            seal.update(evidence_contract=1, gold_ledger_sha256="no-ledger",
                        gold_results_sha256=aggregate.file_digest(zero / "gold-results.json"),
                        lexical_results_sha256=aggregate.file_digest(stream))
            (zero / "seal.json").write_text(json.dumps(seal), encoding="utf-8")
            result = aggregate.aggregate(zero)
            self.assertEqual(result["lexical_only"]["availability"], "available")
            self.assertEqual(result["declared_library_strata"][0]["lexical_queries"], 0)
            incomplete_seal = dict(seal)
            del incomplete_seal["lexical_results_sha256"]
            (zero / "seal.json").write_text(json.dumps(incomplete_seal), encoding="utf-8")
            with self.assertRaisesRegex(ValueError, "contract missing lexical"):
                aggregate.aggregate(zero)
            (zero / "seal.json").write_text(json.dumps(seal), encoding="utf-8")
            stream.write_text('{"rows": [], "tampered": true}', encoding="utf-8")
            with self.assertRaisesRegex(ValueError, "lexical.*digest"):
                aggregate.aggregate(zero)
            stream.unlink()
            with self.assertRaisesRegex(ValueError, "lexical.*missing"):
                aggregate.aggregate(zero)

    def run_fixture(self, root, records, **changes):
        root.mkdir()
        raw = root / "sites.jsonl"
        raw.write_text("".join(json.dumps(r) + "\n" for r in records), encoding="utf-8")
        seal = {"source_sha": "baseline", "raw_sha256": aggregate.file_digest(raw), "site_rows": len(records),
                "manifest_sha256": "manifest", "corpus_tree_sha256": "corpus", "profiles": [],
                "parser": {"vba": "0.15"}, "go_version": "fixed", "goos": "linux", "goarch": "amd64",
                "collector_tree_sha256": "collector", "metadata_tree_sha256": "metadata"}
        seal.update(changes)
        (root / "seal.json").write_text(json.dumps(seal), encoding="utf-8")

    def test_comparison_refuses_missing_unknown_site_and_changed_parser(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            records = [{"id": "known"}, {"id": "unknown"}]
            self.run_fixture(root / "before", records)
            self.run_fixture(root / "missing", records[:1])
            self.run_fixture(root / "parser", records, parser={"vba": "0.18"})
            for target in ("missing", "parser"):
                with self.assertRaises(ValueError):
                    aggregate.compare(root / "before", root / target)

    def test_unknown_and_incomplete_are_not_removed_from_denominators(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp) / "run"
            common = {"profile": "no-reference", "library": "unknown", "kind": "method-or-property",
                      "fact": "member-expression", "state": "incomplete", "reason": "late-binding",
                      "project": "example", "file": "Main.bas", "name": "obj.Value"}
            self.run_fixture(root, [dict(common, id="1"), dict(common, id="2")])
            # Real runs include both auxiliary streams. Their last row must not
            # overwrite the IR coverage group list during aggregation.
            (root / "gold-results.json").write_text(json.dumps([{
                "profile": "no-reference", "surface": "lsp", "tp": 0, "fp": 0, "fn": 0,
                "inconclusive": 1, "range_or_multiplicity_mismatch": False}]), encoding="utf-8")
            (root / "lexical-results.json").write_text(json.dumps({"rows": [{
                "library": "Office", "kind": "constant", "name": "Office.msoTrue", "occurrences": 1,
                "catalog_positive": False, "query_state": "incomplete"}]}), encoding="utf-8")
            result = aggregate.aggregate(root)
            self.assertIsInstance(result["groups"], list)
            self.assertEqual(result["groups"][0]["occurrence_denominator"], 2)
            self.assertEqual(result["groups"][0]["occurrences"], {"incomplete": 2})
            self.assertEqual(result["groups"][0]["unique_denominator"], 1)

    def test_canonical_external_call_is_not_aggregated_as_project_success(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp) / "run"
            common = {"profile": "no-reference", "demand_library": "unknown", "kind": "method-or-property",
                      "fact": "call", "measurement": "canonical-call-binding", "project": "fixture",
                      "file": "Main.frm", "project_binding_complete": True}
            external = dict(common, id="external", name="Application.UnknownMethod", canonical_binding="external",
                            state="resolved", library="project", reason="external-binding")
            matched = dict(common, id="matched", name="Helper", canonical_binding="matched",
                           state="resolved", library="project", reason="project-binding")
            ambiguous = dict(common, id="ambiguous", name="Duplicate", canonical_binding="ambiguous",
                             state="incomplete", library="unknown", reason="ambiguity")
            value = dict(common, id="value", fact="value-read", measurement="canonical-value-binding",
                         name="vbCrLf", canonical_binding="external", state="resolved", library="VBA",
                         reason="external-symbol-query-positive")
            self.run_fixture(root, [external, matched, ambiguous, value])
            original = (root / "sites.jsonl").read_bytes()
            result = aggregate.aggregate(root)
            calls = next(g for g in result["groups"] if g["fact"] == "call")
            values = next(g for g in result["groups"] if g["fact"] == "value-read")
            self.assertEqual(calls["occurrences"], {"resolved": 1, "incomplete": 2})
            self.assertEqual(calls["bound_libraries"], {"project": 1, "unknown": 2})
            self.assertEqual(calls["canonical_bindings"], {"external": 1, "matched": 1, "ambiguous": 1})
            self.assertEqual(values["occurrences"], {"resolved": 1})
            self.assertEqual(values["bound_libraries"], {"VBA": 1})
            self.assertEqual(result["aggregation_classification"]["derived_reclassified_occurrences"], 1)
            self.assertEqual((root / "sites.jsonl").read_bytes(), original)
            self.assertEqual(aggregate.measurement_row(external)["canonical_binding"], "external")


if __name__ == "__main__":
    unittest.main()
