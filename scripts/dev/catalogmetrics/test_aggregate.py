import json
from pathlib import Path
import tempfile
import unittest

import aggregate


class EvidenceComparisonTest(unittest.TestCase):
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
