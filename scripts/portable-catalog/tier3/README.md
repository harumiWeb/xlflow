# Reviewed VBIDE CodeModule slice

This bundle provides eight documentation-derived CodeModule members for existing
unscoped editor compatibility. It does **not** add a portable VBIDE reference
profile or complete Office-free early binding. Configured reference scopes do
not receive this library unless the caller supplies matching local metadata.

Microsoft Corporation and contributors, Office VBA documentation, is licensed
under [CC BY 4.0](https://creativecommons.org/licenses/by/4.0/). The immutable
[VBA-Docs revision](https://github.com/MicrosoftDocs/VBA-Docs/tree/98410e36dbec545ad507cbca370a13c1b948b881)
and all raw/selected hashes are in `sources.lock.json`. Original documentation
license, code license and third-party notices are retained in `inputs`.
Selections and metadata projections are modifications; no endorsement implied.

Only `fetch` accesses the network. Generate and check use the bundled selected
inputs, validate every input/fact before publishing either output, and retain
curated partial confidence. Each output replacement is atomic; the pair is not
a filesystem transaction. Startup-observed generator hashes detect later file
replacement, not tampering before Python loads the modules.

```sh
python scripts/portable-catalog/tier3/generate.py check
python scripts/portable-catalog/tier3/test_generate.py -v
python scripts/portable-catalog/tier3/generate.py generate
# Maintenance only; retrieves and verifies immutable public sources:
python scripts/portable-catalog/tier3/generate.py fetch
```

The explicit allowlist contains CountOfDeclarationLines, CountOfLines, Lines,
AddFromFile, CreateEventProc, DeleteLines, InsertLines and ReplaceLine. Existing
DeleteLines/InsertLines stubs gain parameter signatures. AddFromString remains
unchanged because its pinned syntax omits the parameter. Procedure-kind and
out-parameter signatures, enums, defaults and collections await separate review.
Lines has no access assertion; only the two count properties are documented
read-only. DeleteLines count is optional, without an encoded default value.

VBIDE identity/version/LCID qualification, ADODB expansion and eligible MSXML
inputs remain open in [Issue #1045](https://github.com/harumiWeb/xlflow/issues/1045).
Documentation dates and wrapper product versions are not COM applicability
evidence. No private capture, registry probe, runtime network lookup or Office
execution is used. See the [contract](../../../docs/specs/portable-tier3-catalog.md).
