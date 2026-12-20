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


if __name__ == "__main__":
    unittest.main()
