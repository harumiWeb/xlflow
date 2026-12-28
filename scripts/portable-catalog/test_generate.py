"""Offline source-contract and publication controls; no Excel or network."""

import copy
import importlib.util
import json
from pathlib import Path
import shutil
import tempfile
import unittest
from unittest.mock import patch


ROOT = Path(__file__).resolve().parent
SPEC = importlib.util.spec_from_file_location("portable_catalog", ROOT / "generate.py")
generator = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(generator)


class CatalogContract(unittest.TestCase):
    def test_reverse_enum_maps_fail_without_replacing_outputs(self):
        output = Path(self.temporary.name) / "reverse-output"
        output.mkdir()
        originals = {generator.DATA_NAME: b"previous data", generator.PROVENANCE_NAME: b"previous provenance"}
        canonical = copy.deepcopy(self.lock)
        for source, method in (("Single", "AddShape"), ("Variant", "Add")):
            with self.subTest(source=source):
                self.lock = copy.deepcopy(canonical)
                receiver = "Excel.Shapes" if source == "Single" else "Excel.Names"
                item = next(i for i in self.lock["inputs"] if i.get("receiver") == receiver and i.get("signature", {}).get("name") == method)
                item["signature"].setdefault("type_map", {})[source] = "Office.MsoAutoShapeType"
                self.write_lock()
                for name, body in originals.items():
                    (output / name).write_bytes(body)
                with patch.object(generator.sys, "argv", ["generate.py", "generate", "--inputs", str(self.root), "--output", str(output)]):
                    with self.assertRaises(SystemExit) as result:
                        generator.main()
                    self.assertEqual(result.exception.code, 1)
                self.assertEqual({name: (output / name).read_bytes() for name in originals}, originals)

    def test_addshape_exact_enum_and_required_parameters(self):
        outputs = generator.generate(ROOT)
        self.assertEqual(outputs, generator.generate(ROOT))
        types = {t["name"]: t for t in json.loads(outputs[generator.DATA_NAME])["types"]}
        method = types["Excel.Shapes"]["methods"][0]
        self.assertEqual(method, {"name": "AddShape", "return_type": "Excel.Shape", "parameters": [
            {"name": "Type", "type": "Office.MsoAutoShapeType"},
            *[{"name": n, "type": "Single"} for n in ("Left", "Top", "Width", "Height")]
        ]})
        self.assertNotIn("Office.MsoAutoShapeType", types)
        lock, _ = generator.load_lock(ROOT)
        item = next(i for i in lock["inputs"] if i.get("signature", {}).get("name") == "AddShape")
        text = (ROOT / item["path"]).read_text(encoding="utf-8")
        for bad in ("Office.UnknownEnum", "Office.MsoAutoShapeTypeExtra", "Long"):
            changed = copy.deepcopy(item)
            changed["signature"]["type_map"] = {"MsoAutoShapeType": bad}
            with self.assertRaises(generator.InvalidInput):
                generator.signature_fact(changed, text)
        changed = copy.deepcopy(item)
        changed["signature"]["parameter_names"] = ["Left", "Type", "Top", "Width", "Height"]
        with self.assertRaises(generator.InvalidInput):
            generator.signature_fact(changed, text)

    def test_parameter_name_is_not_a_header_and_invalid_rows_fail(self):
        item = {"signature": {"name": "Add", "return_type": "Excel.Name", "evidence": [],
                              "parameters_from_table": True, "parameter_names": ["Name"]}}
        for heading in ("Name", "Argument", "Part"):
            text = f"|{heading}|Required/Optional|Data type|Description|\n|Name|Optional|Variant|Name text|"
            self.assertEqual(generator.signature_fact(item, text)["parameters"],
                             [{"name": "Name", "type": "Variant", "optional": True}])
        for row in ("|Name|Sometimes|Variant|text|", "|Name|Optional|Variant|", "|Name|Optional|Unsupported|text|", "|Name|Required/Optional|", "|Name|Required/Optional|Variant|text|"):
            with self.assertRaises(generator.InvalidInput):
                generator.signature_fact(item, row)

    def test_names_creation_signature_and_visibility(self):
        outputs = generator.generate(ROOT)
        self.assertEqual(outputs, generator.generate(ROOT))
        types = {t["name"]: t for t in json.loads(outputs[generator.DATA_NAME])["types"]}
        add = types["Excel.Names"]["methods"][0]
        self.assertEqual(add, {"name": "Add", "return_type": "Excel.Name", "parameters": [
            {"name": n, "type": "Variant", "optional": True}
            for n in "Name RefersTo Visible MacroType ShortcutKey Category NameLocal RefersToLocal CategoryLocal RefersToR1C1 RefersToR1C1Local".split()
        ]})
        self.assertEqual(types["Excel.Name"]["properties"], [{"name": "Visible", "return_type": "Boolean"}])
        self.assertNotIn("default_member", types["Excel.Names"])
        limits = "\n".join(json.loads(outputs[generator.PROVENANCE_NAME])["limits"])
        self.assertIn("Conditional Name/NameLocal", limits)
        self.assertIn("non-null guarantees", limits)

    def test_count_correction_retains_conflicting_source_and_bounded_provenance(self):
        lock, _ = generator.load_lock(ROOT)
        names = {"Excel.ListRows", "Excel.ListColumns", "Excel.ListObjects"}
        items = [i for i in lock["inputs"] if i.get("receiver") in names and i.get("signature", {}).get("name") == "Count"]
        self.assertEqual(len(items), 3)
        for item in items:
            self.assertIn("**Integer**", (ROOT / item["path"]).read_text(encoding="utf-8"))
            self.assertEqual(item["signature"]["return_type"], "Long")
        provenance = json.loads(generator.generate(ROOT)[generator.PROVENANCE_NAME])
        note = "\n".join(provenance["limits"])
        for fact in ("explicit correction", "17932", "32769", "VarType=3/TypeName=Long", "initial stopped attempt"):
            self.assertIn(fact, note)

    def test_table_ten_projection_and_existing_row_add_omission(self):
        outputs = generator.generate(ROOT)
        self.assertEqual(outputs, generator.generate(ROOT))
        types = {t["name"]: t for t in json.loads(outputs[generator.DATA_NAME])["types"]}
        for name in ("ListObjects", "ListColumns", "ListRows"):
            count = next(m for m in types["Excel." + name]["properties"] if m["name"] == "Count")
            self.assertEqual(count, {"name": "Count", "return_type": "Long"})
        add = next(m for m in types["Excel.ListColumns"]["methods"] if m["name"] == "Add")
        self.assertEqual(add, {"name": "Add", "return_type": "Excel.ListColumn", "parameters": [{"name": "Position", "type": "Variant", "optional": True}]})
        self.assertNotIn("Add", [m["name"] for m in types["Excel.ListRows"].get("methods", [])])

    def test_excel_object_batch_roundtrip_and_omissions(self):
        outputs = generator.generate(ROOT)
        self.assertEqual(outputs, generator.generate(ROOT))
        data = json.loads(outputs[generator.DATA_NAME])
        types = {t["name"]: t for t in data["types"]}
        workbook = types["Excel.Workbook"]
        self.assertEqual(next(m for m in workbook["properties"] if m["name"] == "FullName"),
                         {"name": "FullName", "return_type": "String", "read_only": True})
        self.assertNotIn("SaveAs", [m["name"] for m in workbook.get("methods", [])])
        app = types["Excel.Application"]
        self.assertNotIn("StatusBar", [m["name"] for m in app["properties"]])
        add = next(m for m in types["Excel.Workbooks"]["methods"] if m["name"] == "Add")
        self.assertEqual(add["parameters"], [{"name": "Template", "type": "Variant", "optional": True}])

    def setUp(self):
        self.temporary = tempfile.TemporaryDirectory()
        self.addCleanup(self.temporary.cleanup)
        self.root = Path(self.temporary.name) / "bundle"
        shutil.copytree(ROOT / "inputs", self.root / "inputs")
        shutil.copyfile(ROOT / "sources.lock.json", self.root / "sources.lock.json")
        self.lock = json.loads((self.root / "sources.lock.json").read_bytes())

    def write_lock(self):
        (self.root / "sources.lock.json").write_bytes(generator.encode(self.lock))

    def change_input(self, index, transform):
        item = self.lock["inputs"][index]
        path = self.root / item["path"]
        body = transform(path.read_text(encoding="utf-8")).encode("utf-8")
        path.write_bytes(body)
        item["sha256"] = generator.sha(body)
        self.write_lock()

    def copy_signature(self, name="Find"):
        original = next(item for item in self.lock["inputs"] if item.get("signature", {}).get("name") == name)
        duplicate = copy.deepcopy(original)
        duplicate["path"] = "inputs/review-duplicate.txt"
        (self.root / duplicate["path"]).write_bytes((self.root / original["path"]).read_bytes())
        self.lock["inputs"].append(duplicate)
        return duplicate

    def assert_rejected_before_publication(self, tool=generator):
        output = Path(self.temporary.name) / "sentinels"
        output.mkdir(exist_ok=True)
        originals = {generator.DATA_NAME: b"previous data", generator.PROVENANCE_NAME: b"previous manifest"}
        for name, body in originals.items():
            (output / name).write_bytes(body)
        with patch.object(tool.sys, "argv", ["generate.py", "generate", "--inputs", str(self.root), "--output", str(output)]):
            with self.assertRaises(SystemExit) as result:
                tool.main()
            self.assertEqual(result.exception.code, 1)
        self.assertEqual({name: (output / name).read_bytes() for name in originals}, originals)

    def load_copied_generator(self):
        path = Path(self.temporary.name) / "copied-generate.py"
        shutil.copyfile(ROOT / "generate.py", path)
        spec = importlib.util.spec_from_file_location("copied_portable_catalog", path)
        tool = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(tool)
        return tool, path

    def replace_generator(self, path):
        body = path.read_bytes()
        changed = body.replace(b'"catalog_revision": "portable-tier1-1"', b'"catalog_revision": "replacement"')
        self.assertNotEqual(changed, body)
        path.write_bytes(changed)

    def test_generator_replacement_after_load_rejected_before_publication(self):
        tool, path = self.load_copied_generator()
        self.replace_generator(path)
        self.assert_rejected_before_publication(tool)

    def test_generator_replacement_during_generation_preserves_output_sentinels(self):
        tool, path = self.load_copied_generator()
        verify = tool.verify_bundle

        def replace_after_parse(root, lock):
            self.replace_generator(path)
            return verify(root, lock)

        with patch.object(tool, "verify_bundle", side_effect=replace_after_parse):
            self.assert_rejected_before_publication(tool)

    def test_stable_copied_generator_matches_normal_output_bytes(self):
        tool, path = self.load_copied_generator()
        outputs = tool.generate(self.root)
        self.assertEqual(outputs, generator.generate(self.root))
        manifest = json.loads(outputs[generator.PROVENANCE_NAME])
        self.assertEqual(manifest["generator_sha256"], generator.sha(path.read_bytes()))

    def test_reviewed_forms_types_defaults_and_collection_are_partial(self):
        data = json.loads(generator.generate(self.root)[generator.DATA_NAME])
        types = {t["name"]: t for t in data["types"]}
        for name in ("Frame", "MultiPage", "Image", "TabStrip", "ListBox", "CheckBox", "OptionButton", "ToggleButton", "ScrollBar", "SpinButton"):
            self.assertEqual(types["MSForms." + name]["confidence"], "curated")
        for name in ("ComboBox", "ListBox"):
            self.assertEqual(types["MSForms." + name]["default_member"], "Value")
            self.assertEqual(types["MSForms." + name]["default_member_type"], "Variant")
        self.assertTrue(types["MSForms.Controls"]["collection"])
        self.assertEqual(types["MSForms.Controls"]["element_type"], "MSForms.Control")

    def test_invalid_reviewed_type_metadata_preserves_outputs(self):
        item = next(i for i in self.lock["inputs"] if i.get("receiver") == "MSForms.Frame" and i["kind"] == "type")
        for metadata in ({"namespace_coverage": True}, {"collection": "yes"}, {"collection": True}, {"default_member_type": "Variant"}, {"element_type": "Excel.Range"}):
            with self.subTest(metadata=metadata):
                item["type_metadata"] = metadata
                self.write_lock()
                self.assert_rejected_before_publication()

    def test_conflicting_type_hints_preserve_previous_outputs(self):
        original = next(i for i in self.lock["inputs"] if i.get("receiver") == "MSForms.ListBox" and i["kind"] == "type")
        duplicate = copy.deepcopy(original)
        duplicate["path"] = "inputs/conflicting-listbox-type.txt"
        duplicate["type_metadata"]["default_member"] = "Item"
        (self.root / duplicate["path"]).write_bytes((self.root / original["path"]).read_bytes())
        self.lock["inputs"].append(duplicate)
        self.write_lock()
        self.assert_rejected_before_publication()

    def test_missing_type_evidence_preserves_previous_outputs(self):
        item = next(i for i in self.lock["inputs"] if i["kind"] == "type")
        item["evidence"] = ["Unreviewed claim absent from pinned text"]
        self.write_lock()
        self.assert_rejected_before_publication()

    def test_type_evidence_requires_nonempty_list_of_nonempty_strings(self):
        item = next(i for i in self.lock["inputs"] if i.get("receiver") == "MSForms.Frame" and i["kind"] == "type")
        item["type_metadata"] = {"default_member": "Invented", "default_member_type": "String"}
        for evidence in ([""], "-", [], None, [None], [1], [" ", ""], {}):
            with self.subTest(evidence=evidence):
                item["evidence"] = evidence
                self.write_lock()
                self.assert_rejected_before_publication()

    def test_reference_selection_retains_remarks_but_excludes_examples(self):
        body = b"---\ntitle: reviewed\n---\n# Reviewed object\n## Remarks\nread-only\n## Example\n```vb\nunreviewed example\n```\n"
        selected = generator.select_source(body, "reference-v1")
        self.assertIn(b"read-only", selected)
        self.assertNotIn(b"example", selected)
        with self.assertRaisesRegex(generator.InvalidInput, "reference section"):
            generator.select_source(body.replace(b"## Example", b"## More remarks"), "reference-v1")

    def test_receiver_type_profiles_must_agree_before_publication(self):
        saved = copy.deepcopy(self.lock)
        for name, field, value in (("Find", "type_kind", "interface"), ("Find", "global_namespace", True), ("Abs", "type_kind", "class"), ("Abs", "global_namespace", False)):
            with self.subTest(name=name, field=field):
                self.lock = copy.deepcopy(saved)
                duplicate = self.copy_signature(name)
                duplicate[field] = value
                self.write_lock()
                self.assert_rejected_before_publication()

    def test_omitted_receiver_profile_matches_explicit_defaults(self):
        expected = generator.generate(self.root)[generator.DATA_NAME]
        duplicate = self.copy_signature()
        duplicate["type_kind"] = "class"
        duplicate["global_namespace"] = False
        self.write_lock()
        self.assertEqual(generator.generate(self.root)[generator.DATA_NAME], expected)

    def test_equal_member_name_case_duplicates_keep_first_spelling(self):
        expected = generator.generate(self.root)[generator.DATA_NAME]
        duplicate = self.copy_signature()
        duplicate["receiver"] = "Excel.range"
        duplicate["signature"]["name"] = "fIND"
        for category in ("methods", "properties"):
            with self.subTest(category=category):
                duplicate["member_kind"] = category
                self.write_lock()
                self.assertEqual(generator.generate(self.root)[generator.DATA_NAME], expected)

    def test_unknown_member_categories_rejected_before_publication(self):
        saved = copy.deepcopy(self.lock)
        for duplicate_existing in (False, True):
            with self.subTest(duplicate_existing=duplicate_existing):
                self.lock = copy.deepcopy(saved)
                if duplicate_existing:
                    item = self.copy_signature()
                else:
                    item = next(i for i in self.lock["inputs"] if i.get("signature", {}).get("name") == "Value")
                item["member_kind"] = "property"
                self.write_lock()
                self.assert_rejected_before_publication()

    def test_manifest_hashes_exact_lock_snapshot_used_for_projection(self):
        lock_bytes = (self.root / "sources.lock.json").read_bytes()
        expected = generator.generate(self.root)[generator.DATA_NAME]
        verify = generator.verify_bundle

        def replace_lock_after_parse(root, lock):
            # Simulate a maintainer changing only projection metadata mid-run.
            self.lock["inputs"][0]["retain_legacy"] = {}
            self.write_lock()
            return verify(root, lock)

        with patch.object(generator, "verify_bundle", side_effect=replace_lock_after_parse):
            outputs = generator.generate(self.root)
        manifest = json.loads(outputs[generator.PROVENANCE_NAME])
        self.assertEqual(outputs[generator.DATA_NAME], expected)
        self.assertNotEqual((self.root / "sources.lock.json").read_bytes(), lock_bytes)
        self.assertEqual(manifest["source_lock_sha256"], generator.sha(lock_bytes))

    def test_offline_repeated_outputs_match_checked_in_bytes(self):
        with patch.object(generator.urllib.request, "urlopen", side_effect=AssertionError("network accessed")):
            first = generator.generate(self.root)
            self.assertEqual(first, generator.generate(self.root))
        builtin = ROOT.parents[1] / "internal/vbadb/builtin"
        for name, body in first.items():
            self.assertEqual(body, (builtin / name).read_bytes(), name)

    def test_provenance_binds_partial_curated_output_and_all_sources(self):
        outputs = generator.generate(self.root)
        data = json.loads(outputs[generator.DATA_NAME])
        provenance = json.loads(outputs[generator.PROVENANCE_NAME])
        self.assertEqual(provenance["output"]["sha256"], generator.sha(outputs[generator.DATA_NAME]))
        self.assertEqual(provenance["source_lock_sha256"], generator.sha((self.root / "sources.lock.json").read_bytes()))
        self.assertEqual(provenance["coverage"], "partial-positive-only")
        self.assertEqual(len(provenance["inputs"]), len(self.lock["inputs"]))
        self.assertGreater(len(data["constants"]), 230)
        self.assertGreaterEqual(sum(len(t.get("methods", [])) + len(t.get("properties", [])) for t in data["types"]), 10)
        for typ in data["types"]:
            self.assertEqual(typ["confidence"], "curated")
            self.assertEqual(typ["source"], "xlflow")
        self.assertNotIn("value_name_guards", data)
        self.assertNotIn("namespace_coverage", provenance)

    def test_missing_input_rejected(self):
        (self.root / self.lock["inputs"][0]["path"]).unlink()
        with self.assertRaises(FileNotFoundError):
            generator.generate(self.root)

    def test_tampered_input_rejected_before_publication(self):
        path = self.root / self.lock["inputs"][0]["path"]
        path.write_bytes(path.read_bytes() + b"tampered\n")
        with self.assertRaisesRegex(generator.InvalidInput, "digest mismatch"):
            generator.generate(self.root)

    def test_missing_license_declaration_and_bytes_rejected(self):
        for remove_declaration in (False, True):
            with self.subTest(remove_declaration=remove_declaration):
                saved = copy.deepcopy(self.lock)
                item = self.lock["licenses"].pop()
                if not remove_declaration:
                    self.lock["licenses"].append(item)
                    path = self.root / item["path"]
                    body = path.read_bytes()
                    path.unlink()
                self.write_lock()
                with self.assertRaises((generator.InvalidInput, FileNotFoundError)):
                    generator.generate(self.root)
                if not remove_declaration:
                    path.write_bytes(body)
                self.lock = saved
                self.write_lock()

    def test_unknown_numeric_syntax_rejected_even_with_matching_hash(self):
        self.change_input(0, lambda text: text.replace("|0|", "|1 << 5|", 1))
        with self.assertRaisesRegex(generator.InvalidInput, "unsupported constant syntax"):
            generator.generate(self.root)

    def test_conflicting_bare_constant_rejected_across_enum_groups(self):
        item = self.lock["inputs"][0]
        body = (self.root / item["path"]).read_text(encoding="utf-8")
        conflicting = copy.deepcopy(item)
        conflicting["path"] = "inputs/conflicting.txt"
        conflicting["enum_group"] = "OtherEnum"
        body = body.replace("|0|", "|999|", 1).encode("utf-8")
        conflicting["sha256"] = generator.sha(body)
        (self.root / conflicting["path"]).write_bytes(body)
        self.lock["inputs"].append(conflicting)
        self.write_lock()
        with self.assertRaisesRegex(generator.InvalidInput, "conflicting constant"):
            generator.generate(self.root)

    def test_documentation_table_titles_do_not_invent_vba_enum_types(self):
        data = json.loads(generator.generate(self.root)[generator.DATA_NAME])
        for constant in data["constants"]:
            if constant["library"] == "VBA":
                self.assertNotIn("enum_group", constant)
                self.assertEqual(constant["kind"], "constant")

    def test_equal_case_folded_duplicates_are_deterministic(self):
        first = generator.generate(self.root)
        index = next(i for i, item in enumerate(self.lock["inputs"]) if item.get("enum_group") == "XlReferenceStyle")
        self.change_input(index, lambda text: text + "|XLR1C1|-4150|\n")
        new = json.loads(generator.generate(self.root)[generator.DATA_NAME])
        old = json.loads(first[generator.DATA_NAME])
        self.assertEqual(len(new["constants"]), len(old["constants"]))
        self.assertEqual(sum(c["name"].lower() == "xlr1c1" for c in new["constants"]), 1)

    def test_alias_cycle_or_completeness_assertion_cannot_enter_pipeline(self):
        for key, value in (("aliases", {"A": "B", "B": "A"}), ("namespace_coverage", {"values": True})):
            with self.subTest(key=key):
                self.lock["inputs"][0][key] = value
                self.write_lock()
                with self.assertRaisesRegex(generator.InvalidInput, "alias or completeness"):
                    generator.generate(self.root)
                del self.lock["inputs"][0][key]

    def test_unknown_library_ownership_rejected(self):
        self.lock["inputs"][0]["library"] = "Scripting"
        self.write_lock()
        with self.assertRaisesRegex(generator.InvalidInput, "ownership"):
            generator.generate(self.root)

    def test_unknown_parameter_optionality_rejected(self):
        index = next(i for i, item in enumerate(self.lock["inputs"]) if item.get("receiver") == "Excel.Range" and item.get("signature", {}).get("name") == "Find")
        self.change_input(index, lambda text: text.replace("|Required|", "|Maybe|", 1))
        with self.assertRaisesRegex(generator.InvalidInput, "optionality"):
            generator.generate(self.root)

    def test_incompatible_member_signatures_fail_before_publication(self):
        original = next(item for item in self.lock["inputs"] if item.get("signature", {}).get("name") == "Find")
        conflicting = copy.deepcopy(original)
        conflicting["path"] = "inputs/conflicting-signature.txt"
        conflicting["signature"]["return_type"] = "String"
        (self.root / conflicting["path"]).write_bytes((self.root / original["path"]).read_bytes())
        self.lock["inputs"].append(conflicting)
        self.write_lock()
        with self.assertRaisesRegex(generator.InvalidInput, "conflicting member signature"):
            generator.generate(self.root)

    def test_casefolded_receiver_cannot_bypass_signature_conflicts(self):
        original = next(item for item in self.lock["inputs"] if item.get("signature", {}).get("name") == "Find")
        conflicting = copy.deepcopy(original)
        conflicting["path"] = "inputs/case-conflicting.txt"
        conflicting["receiver"] = "Excel.range"
        conflicting["signature"]["return_type"] = "String"
        (self.root / conflicting["path"]).write_bytes((self.root / original["path"]).read_bytes())
        self.lock["inputs"].append(conflicting)
        self.write_lock()
        with self.assertRaisesRegex(generator.InvalidInput, "conflicting member signature"):
            generator.generate(self.root)

    def test_cross_category_member_conflict_is_rejected(self):
        original = next(item for item in self.lock["inputs"] if item.get("signature", {}).get("name") == "Find")
        conflicting = copy.deepcopy(original)
        conflicting["path"] = "inputs/category-conflicting.txt"
        conflicting["member_kind"] = "properties"
        conflicting["signature"]["return_type"] = "String"
        (self.root / conflicting["path"]).write_bytes((self.root / original["path"]).read_bytes())
        self.lock["inputs"].append(conflicting)
        self.write_lock()
        with self.assertRaisesRegex(generator.InvalidInput, "conflicting member signature"):
            generator.generate(self.root)

    def test_equal_casefolded_cross_category_members_are_deduplicated(self):
        expected = generator.generate(self.root)[generator.DATA_NAME]
        original = next(item for item in self.lock["inputs"] if item.get("signature", {}).get("name") == "Find")
        duplicate = copy.deepcopy(original)
        duplicate["path"] = "inputs/equal-case-category.txt"
        duplicate["receiver"] = "Excel.range"
        duplicate["member_kind"] = "properties"
        (self.root / duplicate["path"]).write_bytes((self.root / original["path"]).read_bytes())
        self.lock["inputs"].append(duplicate)
        self.write_lock()
        self.assertEqual(generator.generate(self.root)[generator.DATA_NAME], expected)

    def test_invalid_bundle_never_touches_previous_outputs(self):
        output = Path(self.temporary.name) / "output"
        output.mkdir()
        originals = {generator.DATA_NAME: b"previous data", generator.PROVENANCE_NAME: b"previous manifest"}
        for name, body in originals.items():
            (output / name).write_bytes(body)
        self.change_input(0, lambda text: text.replace("|0|", "|unrecognized|", 1))
        with patch.object(generator.sys, "argv", ["generate.py", "generate", "--inputs", str(self.root), "--output", str(output)]):
            with self.assertRaises(SystemExit) as result:
                generator.main()
            self.assertEqual(result.exception.code, 1)
        self.assertEqual({name: (output / name).read_bytes() for name in originals}, originals)

    def test_fetch_rejects_upstream_tampering_without_publishing_inputs(self):
        with patch.object(generator.urllib.request, "urlopen") as request:
            request.return_value.__enter__.return_value.read.return_value = b"not the pinned source"
            before = {p: p.read_bytes() for p in (self.root / "inputs").iterdir()}
            with self.assertRaisesRegex(generator.InvalidInput, "upstream digest"):
                generator.fetch(self.root)
        self.assertEqual({p: p.read_bytes() for p in before}, before)


if __name__ == "__main__":
    unittest.main()
