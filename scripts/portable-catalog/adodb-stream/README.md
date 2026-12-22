# Bounded ADODB.Stream catalog

This independent A1 bundle provides historical unscoped partial positives: one
class, twelve reviewed members, eight constants and the ADODB.Stream ProgID.
It uses the existing runtime schema and reference adapter. It does not add an
ADODB reference profile or infer identity/version/LCID, references, defaults,
collection behavior or a complete namespace. A configured NoRef/unknown profile
must not gain these symbols. Explicit local metadata remains its own authority.

```powershell
rtk python scripts/portable-catalog/adodb-stream/generate.py generate
rtk python scripts/portable-catalog/adodb-stream/generate.py check
rtk python scripts/portable-catalog/adodb-stream/test_generate.py -v
# Maintenance only, with network explicitly available:
rtk python scripts/portable-catalog/adodb-stream/generate.py fetch
```

Python 3.12+ generates the checked-in JSON offline. Runtime and Go tests consume
JSON without Python, Office, network or native metadata capture. Validation
finishes before either output is replaced. Each replacement is atomic; this is
not a two-file transaction or runtime publication protocol. Commit both outputs.
Use `--inputs`/`--output` for isolated sentinel and reproducibility checks.

## Sources, redistribution and transformations

All thirty selected inputs and their upstream/selected SHA256 are in
`sources.lock.json`. The source repositories and revisions are:

- [MicrosoftDocs/VBA-Docs](https://github.com/MicrosoftDocs/VBA-Docs/tree/98410e36dbec545ad507cbca370a13c1b948b881):
  Stream C++ declarations and the dedicated Stream.Size page. Documentation is
  [CC BY 4.0](https://creativecommons.org/licenses/by/4.0/); code is MIT.
- [MicrosoftDocs/office-developer-client-docs](https://github.com/MicrosoftDocs/office-developer-client-docs/tree/eedbd61ca40689e7cfed5e1cfd9440a9dc3ab7a5):
  Stream ownership, parameter/return/access descriptions and four enum tables.
  Documentation is CC BY 4.0; code is MIT.
- [NetOfficeFw/NetOffice](https://github.com/NetOfficeFw/NetOffice/tree/193ef43d3185c93a82a197e9f773b1f130e3d53c):
  MIT, Sebastian Lange and Jozef Izso. Only the Stream default-constructor line
  and ad-prefixed numeric declarations from four enums are selected. Wrapper
  methods, overloads and stWrite aliases are not imported.

Seven complete original license/code-license/ThirdPartyNotices texts are retained
as `inputs/license-0.txt` through `license-6.txt`, with their exact repository/path
identities and original hashes in the lock. License text uses the established
`license-v1` whitespace normalization (BOM/CRLF/trailing whitespace only).
Documentation selections use the
existing `reference-v1`: normalize BOM/CRLF/trailing whitespace and stop before
examples/See also. These selections and the identifier/signature projections are
modifications; Microsoft Corporation and contributors and the NetOffice authors
retain attribution. No endorsement is implied. Explanatory text, runtime state
conditions and examples do not become executable code or diagnostics.

`fetch` permits only these fixed repository/revision/path/selection profiles,
checks complete upstream bytes and selected hashes, and stages all downloads
before replacing an input. Replacements are still per-file. Review source and
license changes; never refresh hashes merely to make validation pass.

## Source and consumer limits

The strict table reader accepts one balanced three-column HTML table and its
reviewed tags/attributes. Unknown structure, duplicate identifiers, expressions
and conflicting values fail closed. C++ return/get/put declarations and the
VBA-oriented parameter tables establish the limited signatures and optionality;
literal evidence and exact ownership are required. Native calling conventions,
ByRef/ByVal, default argument values and dispatch identity are not inferred.
The four real enum group names use the existing enum-group metadata; the runtime
also exposes its existing curated enum types. No namespace completeness follows.

ReadText's BSTR/String declaration does not promise a non-null runtime result.
Size is Long and may truncate large streams. Type, Position and Charset get/put
metadata does not prove writeability for all runtime states. EOS, Size and State
have reviewed read-only declarations. Open, SaveToFile and CopyTo signatures,
Mode, stWrite aliases, extra members and MSXML remain omitted/Incomplete.

The documentation's Access 2013/2016 and Office 2013 applicability and NetOffice
ADODB support attributes are not independent TypeLib version/LCID evidence.
There is no new portable ADODB profile. Configured NoRef, unsupported/mismatched
version/LCID and broken references remain incomplete; embedded facts do not
supplement a scoped explicit metadata manifest. Partial misses never prove
absence or justify stronger diagnostics.

The generator hashes its file after Python loads it, checks that snapshot before
and after building outputs, and hashes the exact lock bytes parsed. This detects
later checkout drift, not pre-load replacement, loader/cache differences or drift
after the final check. It is not complete code self-authentication. The shared
generator is also snapshot-checked. Keep the checkout stable while generating.

Prior Tier1/2/CodeModule files and legacy provenance remain unchanged. See
[the consumer contract](../../../docs/specs/portable-adodb-stream-catalog.md)
and [Issue1045](https://github.com/harumiWeb/xlflow/issues/1045) for remaining work.
