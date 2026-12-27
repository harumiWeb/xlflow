import json
import importlib.util
import hashlib
from pathlib import Path
import tempfile
import unittest

import aggregate


class EvidenceComparisonTest(unittest.TestCase):
    def test_legacy_reader_derives_registered_fixture_identity_from_source_manifest(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            manifest_path = root / "manifest.json"
            manifest_path.write_text(json.dumps({"projects": [
                {"id": "ordinary", "enabled": True, "path": "projects/third_party/ordinary",
                 "source": {"origin": "tree-sitter-vba", "path": "examples/ordinary"}},
                {"id": "derived-fixture-a", "enabled": False, "path": "projects/third_party/derived-fixture-a",
                 "source": {"origin": "xlflow-owned-fixture", "path": "fixtures/derived-fixture-a"}},
                {"id": "upstream-disabled", "enabled": False, "path": "projects/third_party/upstream-disabled",
                 "source": {"origin": "tree-sitter-vba", "path": "examples/upstream-disabled"}},
            ]}), encoding="utf-8")
            registered = aggregate._registered_fixture_scopes(manifest_path)
            self.assertEqual(registered, {"derived-fixture-a": {
                "source_path": "fixtures/derived-fixture-a",
                "destination_path": "projects/third_party/derived-fixture-a",
            }})
            self.assertEqual(
                aggregate._recorded_registered_fixture_identity(
                    root,
                    {"selected_source_sha256": {"derived-fixture-a/Main.bas": "not-used-as-authority"}},
                    registered,
                ),
                "derived-fixture-a",
            )
            for relative in ("", "../Main.bas", "\\Main.bas"):
                with self.subTest(relative=relative):
                    self.assertEqual(
                        aggregate._recorded_registered_fixture_identity(
                            root,
                            {"selected_source_sha256": {f"derived-fixture-a/{relative}": "not-used-as-authority"}},
                            registered,
                        ),
                        "derived-fixture-a",
                    )

            for invalid in (
                {"id": "enabled-fixture", "enabled": True, "path": "projects/third_party/enabled-fixture",
                 "source": {"origin": "xlflow-owned-fixture", "path": "fixtures/enabled-fixture"}},
                {"id": "wrong-path-fixture", "enabled": False, "path": "external/wrong-path-fixture",
                 "source": {"origin": "xlflow-owned-fixture", "path": "elsewhere/wrong-path-fixture"}},
            ):
                invalid_manifest_path = root / "invalid-manifest.json"
                invalid_manifest_path.write_text(json.dumps({"projects": [invalid]}), encoding="utf-8")
                with self.subTest(invalid=invalid["id"]), self.assertRaisesRegex(ValueError, "invalid owned-fixture scope"):
                    aggregate._registered_fixture_scopes(invalid_manifest_path)

            for project_id in (None, 9, ["derived-fixture-a"], {"id": "derived-fixture-a"}, "not-registered"):
                descriptor = root / "saved-profile.json"
                descriptor.write_text(json.dumps({"project_id": project_id, "origin": "source-owned-synthetic"}),
                                      encoding="utf-8")
                seal = {"saved_profile_sha256": aggregate.file_digest(descriptor)}
                with self.subTest(descriptor_project_id=project_id):
                    self.assertIsNone(aggregate._recorded_registered_fixture_identity(root, seal, registered))

    def test_legacy_reader_rejects_registered_fixture_identity_without_markers(self):
        registered = aggregate._registered_fixture_scopes()
        self.assertTrue(registered)
        project_id = next(iter(registered))
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            for version in (1, 2):
                baseline = root / f"legacy-{version}-no-identity"
                self.bounded_fixture(baseline, version=version)
                aggregate.verify_run(baseline)

                for index, suffix in enumerate(("Main.bas", "", "../Main.bas", "\\Main.bas")):
                    with self.subTest(contract=version, selected_suffix=suffix):
                        selected_only = root / f"legacy-{version}-selected-source-{index}"
                        self.bounded_fixture(selected_only, version=version)
                        seal = aggregate.read_json(selected_only / "seal.json")
                        seal["selected_source_sha256"] = {f"{project_id}/{suffix}": "not-used-as-authority"}
                        (selected_only / "seal.json").write_text(json.dumps(seal), encoding="utf-8")
                        with self.assertRaisesRegex(ValueError, "registered fixture identity requires evidence contract 3"):
                            aggregate.verify_run(selected_only)

                descriptor_only = root / f"legacy-{version}-sealed-descriptor-identity"
                self.bounded_fixture(descriptor_only, version=version)
                descriptor = descriptor_only / "saved-profile.json"
                descriptor.write_text(json.dumps({"project_id": project_id, "origin": "source-owned-synthetic"}), encoding="utf-8")
                seal = aggregate.read_json(descriptor_only / "seal.json")
                seal["saved_profile_sha256"] = aggregate.file_digest(descriptor)
                (descriptor_only / "seal.json").write_text(json.dumps(seal), encoding="utf-8")
                with self.assertRaisesRegex(ValueError, "registered fixture identity requires evidence contract 3"):
                    aggregate.verify_run(descriptor_only)

                unsealed_extra = root / f"legacy-{version}-unsealed-extra-descriptor"
                self.bounded_fixture(unsealed_extra, version=version)
                (unsealed_extra / "saved-profile.json").write_text(
                    json.dumps({"project_id": project_id, "origin": "source-owned-synthetic"}), encoding="utf-8")
                aggregate.verify_run(unsealed_extra)

                ordinary_identity = root / f"legacy-{version}-ordinary-identity"
                self.bounded_fixture(ordinary_identity, version=version)
                descriptor = ordinary_identity / "saved-profile.json"
                descriptor.write_text(json.dumps({"project_id": "ordinary-project", "origin": "source-owned-synthetic"}),
                                      encoding="utf-8")
                seal = aggregate.read_json(ordinary_identity / "seal.json")
                seal["selected_source_sha256"] = {"ordinary-project/Main.bas": "not-used-as-authority"}
                seal["saved_profile_sha256"] = aggregate.file_digest(descriptor)
                (ordinary_identity / "seal.json").write_text(json.dumps(seal), encoding="utf-8")
                aggregate.verify_run(ordinary_identity)

    def test_registered_fixture_markers_require_contract_three(self):
        markers = {
            "fixture_project_opt_in": "owned-query-p01",
            "fixture_project_origin": "xlflow-owned-fixture",
            "measurement_scope": "registered-synthetic-fixture-only",
            "real_project_accuracy_included": False,
        }
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            for version in (1, 2):
                baseline = root / f"legacy-{version}-marker-free"
                self.bounded_fixture(baseline, version=version)
                aggregate.verify_run(baseline)
                for field, value in markers.items():
                    with self.subTest(contract=version, marker=field):
                        fixture = root / f"legacy-{version}-{field}"
                        self.bounded_fixture(fixture, version=version)
                        seal = aggregate.read_json(fixture / "seal.json")
                        seal[field] = value
                        (fixture / "seal.json").write_text(json.dumps(seal), encoding="utf-8")
                        with self.assertRaisesRegex(ValueError, "fixture scope requires evidence contract 3"):
                            aggregate.verify_run(fixture)
                with self.subTest(contract=version, marker="complete-downgraded-fixture-scope"):
                    fixture = root / f"legacy-{version}-complete-fixture-scope"
                    self.bounded_fixture(fixture, version=version)
                    seal = aggregate.read_json(fixture / "seal.json")
                    seal.update(markers)
                    seal["real_project_accuracy_included"] = True
                    (fixture / "seal.json").write_text(json.dumps(seal), encoding="utf-8")
                    with self.assertRaisesRegex(ValueError, "fixture scope requires evidence contract 3"):
                        aggregate.verify_run(fixture)

    def test_standalone_exports_scope_and_both_input_identities(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            first, second = root / "looks-like-full", root / "looks-like-other-mode"
            for folder in (first, second):
                self.bounded_fixture(folder)
                seal = aggregate.read_json(folder / "seal.json")
                seal.update(project_binding_complete=False, selected_documents=2,
                            collector_head_sha="producer", compiled_revision="compiled", selected_source_sha256={"Main.bas":"pinned"})
                (folder / "seal.json").write_text(json.dumps(seal), encoding="utf-8")
            summary = aggregate.aggregate(first)
            self.assertEqual(summary["collection_scope"]["collection_mode"], "bounded-canonical-selected-files")
            self.assertIs(summary["collection_scope"]["project_binding_complete"], False)
            self.assertEqual(summary["collection_scope"]["selection_sha256"], "selection")
            self.assertEqual(summary["collection_scope"]["reference_profiles_sha256"], "profiles")
            self.assertEqual(summary["collection_scope"]["cache_mode"], "cold")
            self.assertEqual(summary["input_identity"]["seal_sha256"], hashlib.sha256((first / "seal.json").read_bytes()).hexdigest())
            compared = aggregate.compare(first, second)
            for label, folder in (("before", first), ("after", second)):
                item = compared["inputs"][label]
                self.assertEqual(item["scope"], summary["collection_scope"])
                self.assertEqual(item["identity"]["raw_sha256"], aggregate.file_digest(folder / "sites.jsonl"))
                self.assertEqual(item["identity"]["seal_sha256"], aggregate.file_digest(folder / "seal.json"))
                self.assertEqual(item["identity"]["collector_head_sha"], "producer")
                self.assertEqual(item["identity"]["compiled_revision"], "compiled")
            renamed = root / "filename-must-not-define-scope"
            first.rename(renamed)
            self.assertEqual(aggregate.aggregate(renamed)["input_identity"], summary["input_identity"])
            historical = root / "bounded-in-name-only"
            self.run_fixture(historical, [])
            legacy = aggregate.aggregate(historical)
            for field in ("collection_mode", "project_binding_complete", "selection_sha256", "reference_profiles_sha256", "cache_mode"):
                self.assertEqual(legacy["collection_scope"][field], "unknown")

    def bounded_fixture(self, root, mode="cold", version=2):
        self.run_fixture(root, [], evidence_contract=version, collection_mode="bounded-canonical-selected-files",
                         selection_sha256="selection", gold_ledger_sha256="selection",
                         reference_profiles_sha256="profiles", cache_mode=mode)
        self.write_gold(root, [])
        lexical = root / "lexical-results.json"
        lexical.write_text('{"rows": []}', encoding="utf-8")
        seal = aggregate.read_json(root / "seal.json")
        seal["lexical_results_sha256"] = aggregate.file_digest(lexical)
        (root / "seal.json").write_text(json.dumps(seal), encoding="utf-8")

    def test_bounded_contract_boundary_and_historical_compatibility(self):
        fixtures = Path(__file__).with_name("testdata")
        metadata = aggregate.read_json(fixtures / "historical-reader.json")
        self.assertEqual(metadata["revision"], "bd8737214dd6728ef4b8b7c034fcb41e84b870f6")
        expected_sha = "448e779d8b2ab79a33b5e30dfdbc413f90577f55aa792828d36c2982c8f7e22c"
        self.assertEqual(metadata["sha256"], expected_sha)
        old_path = fixtures / metadata["file"]
        self.assertEqual(hashlib.sha256(old_path.read_bytes()).hexdigest(), expected_sha)
        self.assertEqual(metadata["license"], "MIT")
        self.assertEqual(hashlib.sha256((fixtures / metadata["license_file"]).read_bytes()).hexdigest(), metadata["license_sha256"])
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            spec = importlib.util.spec_from_file_location("merge_base_aggregate", old_path)
            old_reader = importlib.util.module_from_spec(spec)
            spec.loader.exec_module(old_reader)
            for name, mode, version in (("cold-a", "cold", 2), ("cold-b", "cold", 2), ("warm", "warm", 2),
                                        ("legacy-cold", "cold", 1), ("legacy-warm", "warm", 1), ("legacy-cold-b", "cold", 1)):
                self.bounded_fixture(root / name, mode, version)
            # Demonstrates the architecture finding without altering retained artifacts.
            old_reader.compare(root / "legacy-cold", root / "legacy-warm")
            for name in ("cold-a", "warm"):
                with self.subTest(old_reader=name), self.assertRaisesRegex(ValueError, "unsupported evidence contract"):
                    old_reader.verify_run(root / name)
            result = aggregate.compare(root / "cold-a", root / "cold-b")
            self.assertTrue(result["new_false_positive_gate"].startswith("unavailable"))
            for name in ("warm", "legacy-cold"):
                with self.subTest(new_reader=name), self.assertRaises(ValueError):
                    aggregate.compare(root / "cold-a", root / name)
            aggregate.compare(root / "legacy-cold", root / "legacy-cold-b")
            full = root / "full-v1"
            self.bounded_fixture(full, version=1)
            seal = aggregate.read_json(full / "seal.json")
            for field in ("collection_mode", "selection_sha256", "cache_mode", "reference_profiles_sha256"):
                del seal[field]
            (full / "seal.json").write_text(json.dumps(seal), encoding="utf-8")
            aggregate.verify_run(full)
            old_reader.verify_run(full)

    def test_correct_external_reasons_survive_aggregation_and_legacy_is_repaired(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp) / "bounded"
            common = {"profile": "portable-only", "demand_library": "unknown", "kind": "method-or-property",
                      "fact": "call", "measurement": "canonical-call-binding", "project": "fixture",
                      "file": "Main.bas", "project_binding_complete": False, "canonical_binding": "external",
                      "name": "Application.UnknownMethod", "state": "incomplete", "library": "unknown"}
            current = dict(common, id="bounded", reason="unverified-external-or-host-binding")
            syntax = dict(common, id="syntax", reason="conditional-or-recovered-syntax")
            legacy = dict(common, id="legacy", state="resolved", library="project", reason="external-binding")
            self.run_fixture(root, [current, syntax, legacy])
            original = (root / "sites.jsonl").read_bytes()
            result = aggregate.aggregate(root)
            reasons = {r["reason"]: r["occurrences"] for r in result["unresolved_reasons"]}
            self.assertEqual(reasons, {"unverified-external-or-host-binding": 1, "conditional-or-recovered-syntax": 2})
            self.assertEqual(result["aggregation_classification"]["derived_reclassified_occurrences"], 1)
            self.assertEqual(aggregate.measurement_row(current), current)
            self.assertEqual(aggregate.measurement_row(legacy)["library"], "unknown")
            self.assertEqual((root / "sites.jsonl").read_bytes(), original)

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
