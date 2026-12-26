"""Ordinary synthetic contract-3 evidence controls; no corpus/LSP execution."""

import copy
import hashlib
import importlib.util
import json
from pathlib import Path
import tempfile
import unittest

import aggregate
import test_aggregate as legacy


def sha(text):
    return hashlib.sha256(text.encode()).hexdigest()


class SavedProfileEvidenceTest(unittest.TestCase):
    def fixture(self, root, cache="cold"):
        legacy.EvidenceComparisonTest().bounded_fixture(root, cache, 3)
        p = {
            "schema_version": 1, "name": "saved-incomplete:example", "project_id": "fixture",
            "role": "owner-asserted-stored-incomplete", "origin": "source-owned-synthetic",
            "cohort_revision": "c" * 40, "manifest_sha256": sha("manifest"),
            "inventory_sha256": sha("inventory"), "provenance_sha256": sha("provenance"),
            "license_sha256": [sha("notice")], "selection_sha256": sha("selection"),
            "selected_source_sha256": {"fixture/Main.bas": sha("source")},
            "selected_inventory_sha256": sha("selected references"), "reference_list_complete": False,
            "selected_reference_count": 0, "decoded_reference_count": 1, "excluded_reference_count": 1,
            "has_selection_warnings": True, "incomplete_reasons": [
                "effective-identity-and-installed-availability-unknown", "reference-list-incomplete", "selected-project-incomplete"],
        }
        r = {"id": "unknown", "profile": p["name"], "project": "fixture", "file": "Main.bas",
             "fact": "value-read", "measurement": "canonical-value-binding", "kind": "constant",
             "name": "Unknown", "demand_library": "unknown", "library": "unknown", "state": "incomplete",
             "reason": "partial-namespace-or-unreferenced-library", "canonical_binding": "incomplete",
             "reference_list_complete": False, "project_binding_complete": False, "namespace_complete": False}
        (root / "sites.jsonl").write_text(json.dumps(r) + "\n", encoding="utf-8")
        s = aggregate.read_json(root / "seal.json")
        s.update(source_sha="a" * 40, compiled_revision="a" * 40, collector_head_sha="b" * 40,
                 collection_mode="bounded-canonical-selected-files-saved-incomplete", project_binding_complete=False,
                 reference_list_complete=False, authoritative_corpus_reference_profiles=0, selected_documents=1,
                 gold_sites=0, gold_ledger_sha256=p["selection_sha256"], selection_sha256=p["selection_sha256"],
                 selected_source_sha256=p["selected_source_sha256"], source_role=p["role"],
                 cohort_revision=p["cohort_revision"], lexical_profile="legacy-unscoped-catalog-presence",
                 site_rows=1, raw_sha256=aggregate.file_digest(root / "sites.jsonl"),
                 profiles=[{"name": p["name"], "evidence": p["role"], "inventory": {"complete": False}}],
                 saved_profile_manifest_sha256=p["manifest_sha256"], saved_inventory_sha256=p["inventory_sha256"],
                 saved_provenance_sha256=p["provenance_sha256"])
        self.write(root, s, p)
        return s, p, r

    def write(self, root, seal, profile):
        (root / "saved-profile.json").write_text(json.dumps(profile, sort_keys=True) + "\n", encoding="utf-8")
        seal["saved_profile_sha256"] = aggregate.file_digest(root / "saved-profile.json")
        seal["reference_profiles_sha256"] = seal["saved_profile_sha256"]
        (root / "seal.json").write_text(json.dumps(seal), encoding="utf-8")

    def test_valid_incomplete_keeps_denominator_and_fp_unavailable(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            self.fixture(root / "first")
            self.fixture(root / "second")
            summary = aggregate.aggregate(root / "first")
            self.assertEqual(summary["groups"][0]["occurrence_denominator"], 1)
            self.assertEqual(summary["groups"][0]["occurrences"], {"incomplete": 1})
            self.assertEqual(summary["authoritative_corpus_reference_profiles"], 0)
            self.assertEqual(summary["gold"], [])
            self.assertEqual(summary["input_identity"]["cohort_revision"], "c" * 40)
            self.assertFalse(summary["collection_scope"]["reference_list_complete"])
            self.assertTrue(aggregate.compare(root / "first", root / "second")["new_false_positive_gate"].startswith("unavailable"))

    def test_corpus_project_id_grammar(self):
        for project in ("fixture.v1", "a" * 80, "a-b_0", "0", "Fixture", ".fixture", "a/b"):
            with self.subTest(project=project), tempfile.TemporaryDirectory() as tmp:
                root = Path(tmp) / "run"
                s, p, r = self.fixture(root)
                p["project_id"] = r["project"] = project
                p["selected_source_sha256"] = {project + "/Main.bas": sha("source")}
                s["selected_source_sha256"] = p["selected_source_sha256"]
                (root / "sites.jsonl").write_text(json.dumps(r) + "\n", encoding="utf-8")
                s["raw_sha256"] = aggregate.file_digest(root / "sites.jsonl")
                self.write(root, s, p)
                if project in ("Fixture", ".fixture", "a/b"):
                    with self.assertRaisesRegex(ValueError, "descriptor scope mismatch"):
                        aggregate.verify_run(root)
                else:
                    summary = aggregate.aggregate(root)
                    self.assertEqual(summary["groups"][0]["occurrence_denominator"], 1)
                    self.assertEqual(summary["groups"][0]["occurrences"], {"incomplete": 1})
                    self.assertFalse(summary["collection_scope"]["reference_list_complete"])
                    self.assertEqual(summary["gold"], [])

    def test_rejects_semantic_scope_tampering_even_with_refreshed_descriptor_hash(self):
        mutations = [
            ("origin", "private-office"), ("role", "authoritative"), ("reference_list_complete", True),
            ("schema_version", True), ("name", "portable-only"), ("project_id", "../other"),
            ("license_sha256", []), ("selected_inventory_sha256", "not-a-digest"),
            ("selected_reference_count", 2), ("has_selection_warnings", "false"),
            ("incomplete_reasons", []), ("raw_reference_bytes", "PRIVATE_SENTINEL"),
            ("selected_source_sha256", {"fixture/../other.bas": sha("source")}),
            ("manifest_sha256", sha("different manifest")), ("cohort_revision", "d" * 40),
        ]
        for field, value in mutations:
            with self.subTest(field=field), tempfile.TemporaryDirectory() as tmp:
                root = Path(tmp) / "run"
                s, p, _ = self.fixture(root)
                p[field] = value
                self.write(root, s, p)
                with self.assertRaises(ValueError):
                    aggregate.verify_run(root)

    def test_rejects_seal_scope_and_gold_promotion(self):
        mutations = [("evidence_contract", 3.0), ("collection_mode", "full"), ("project_binding_complete", True),
                     ("reference_list_complete", True), ("authoritative_corpus_reference_profiles", 1),
                     ("gold_sites", 1), ("cache_mode", "unknown"), ("source_sha", "unstamped"),
                     ("selected_documents", 2), ("saved_inventory_sha256", sha("changed")),
                     ("lexical_profile", "saved-reference-resolution"),
                     ("profiles", [{"name": "saved-incomplete:example", "evidence": "owner-asserted-stored-incomplete", "inventory": {"complete": 0}}])]
        for field, value in mutations:
            with self.subTest(field=field), tempfile.TemporaryDirectory() as tmp:
                root = Path(tmp) / "run"
                s, p, _ = self.fixture(root)
                s[field] = value
                self.write(root, s, p)
                with self.assertRaises(ValueError):
                    aggregate.verify_run(root)
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp) / "run"
            s, p, _ = self.fixture(root)
            (root / "gold-results.json").write_text('[{"fp": 0}]', encoding="utf-8")
            s["gold_results_sha256"] = aggregate.file_digest(root / "gold-results.json")
            self.write(root, s, p)
            with self.assertRaises(ValueError):
                aggregate.verify_run(root)

    def test_rejects_raw_row_promotion_foreign_cohort_and_denominator_loss(self):
        for mutation in [{"state": "absent"}, {"reference_list_complete": True}, {"project_binding_complete": True},
                         {"profile": "no-reference"}, {"project": "foreign"}, {"file": "Missing.bas"},
                         {"fact": "call", "canonical_binding": "external", "state": "resolved", "library": "project"}]:
            with self.subTest(mutation=mutation), tempfile.TemporaryDirectory() as tmp:
                root = Path(tmp) / "run"
                s, p, r = self.fixture(root)
                r.update(mutation)
                (root / "sites.jsonl").write_text(json.dumps(r) + "\n", encoding="utf-8")
                s["raw_sha256"] = aggregate.file_digest(root / "sites.jsonl")
                self.write(root, s, p)
                with self.assertRaises(ValueError):
                    aggregate.verify_run(root)
        for records in ([], "duplicate"):
            with self.subTest(records=records), tempfile.TemporaryDirectory() as tmp:
                root = Path(tmp) / "run"
                s, p, r = self.fixture(root)
                text = (json.dumps(r) + "\n") * 2 if records == "duplicate" else ""
                (root / "sites.jsonl").write_text(text, encoding="utf-8")
                s["raw_sha256"] = aggregate.file_digest(root / "sites.jsonl")
                s["site_rows"] = 2 if text else 0
                self.write(root, s, p)
                with self.assertRaises(ValueError):
                    aggregate.verify_run(root)

    def test_pairing_and_separate_runtime_cohort_revisions(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            self.fixture(root / "before")
            s, p, _ = self.fixture(root / "after")
            s["source_sha"] = "f" * 40
            s["compiled_revision"] = "f" * 40
            self.write(root / "after", s, p)
            result = aggregate.compare(root / "before", root / "after")
            self.assertEqual(result["comparison_kind"], "before-after")
            self.assertEqual(result["inputs"]["after"]["identity"]["cohort_revision"], "c" * 40)
            self.fixture(root / "warm", "warm")
            with self.assertRaises(ValueError):
                aggregate.compare(root / "before", root / "warm")
            for field, sealed in [("manifest_sha256", "saved_profile_manifest_sha256"),
                                  ("inventory_sha256", "saved_inventory_sha256"),
                                  ("provenance_sha256", "saved_provenance_sha256")]:
                target = root / field
                s, p, _ = self.fixture(target)
                s[sealed] = p[field] = sha("different")
                self.write(target, s, p)
                aggregate.verify_run(target)
                with self.assertRaises(ValueError):
                    aggregate.compare(root / "before", target)

    def test_legacy_readers_reject_three_and_legacy_inputs_unchanged(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            self.fixture(root / "saved")
            historical = Path(__file__).with_name("testdata") / "aggregate_bd873721.py"
            spec = importlib.util.spec_from_file_location("saved_profile_historical_reader", historical)
            old = importlib.util.module_from_spec(spec)
            spec.loader.exec_module(old)
            with self.assertRaisesRegex(ValueError, "unsupported evidence contract"):
                old.verify_run(root / "saved")
            for version in (1, 2):
                legacy.EvidenceComparisonTest().bounded_fixture(root / str(version), version=version)
                original = (root / str(version) / "seal.json").read_bytes()
                aggregate.verify_run(root / str(version))
                with self.assertRaises(ValueError):
                    aggregate.compare(root / str(version), root / "saved")
                self.assertEqual((root / str(version) / "seal.json").read_bytes(), original)
                self.assertNotIn("saved_inventory_sha256", aggregate.aggregate(root / str(version))["input_identity"])

    def test_unknown_demand_cohort_is_retained_when_observation_becomes_positive(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            self.fixture(root / "before")
            s, p, r = self.fixture(root / "after")
            r.update(state="resolved", library="project", reason="project-binding", canonical_binding="matched")
            (root / "after" / "sites.jsonl").write_text(json.dumps(r) + "\n", encoding="utf-8")
            s["raw_sha256"] = aggregate.file_digest(root / "after" / "sites.jsonl")
            self.write(root / "after", s, p)
            before = aggregate.aggregate(root / "before")["groups"][0]
            after = aggregate.aggregate(root / "after")["groups"][0]
            self.assertEqual(before["demand_library"], "unknown")
            self.assertEqual(after["demand_library"], "unknown")
            self.assertEqual(before["occurrence_denominator"], after["occurrence_denominator"])
            self.assertTrue(aggregate.compare(root / "before", root / "after")["new_false_positive_gate"].startswith("unavailable"))

    def test_duplicate_descriptor_and_tampered_or_missing_auxiliary_file(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp) / "run"
            s, p, _ = self.fixture(root)
            (root / "saved-profile.json").write_text('{"schema_version": 1,"schema_version": 1}', encoding="utf-8")
            s["saved_profile_sha256"] = aggregate.file_digest(root / "saved-profile.json")
            s["reference_profiles_sha256"] = s["saved_profile_sha256"]
            (root / "seal.json").write_text(json.dumps(s), encoding="utf-8")
            with self.assertRaisesRegex(ValueError, "duplicate saved-profile field"):
                aggregate.verify_run(root)
            self.write(root, s, p)
            (root / "saved-profile.json").write_text(json.dumps(dict(p, name="tampered")), encoding="utf-8")
            with self.assertRaisesRegex(ValueError, "digest"):
                aggregate.verify_run(root)
            (root / "saved-profile.json").unlink()
            with self.assertRaises(FileNotFoundError):
                aggregate.verify_run(root)


if __name__ == "__main__":
    unittest.main()
