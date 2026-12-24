# Third Party Licences

This document lists third-party Go modules in the runtime and build dependency closure of `./cmd/xlflow`.

The list is cross-checked against `go list -deps ./cmd/xlflow` and `go-licenses report ./cmd/xlflow`. Direct dependencies are modules explicitly required by xlflow. Indirect dependencies are transitive dependencies reached by the `./cmd/xlflow` package dependency graph.

This file is provided for attribution and licence review. It is not a substitute for the original licence files distributed by each upstream project.

## Direct dependencies

| Module                                  |   Version | Licence           | Licence file                                                         |
| --------------------------------------- | --------: | ----------------- | -------------------------------------------------------------------- |
| `github.com/BurntSushi/toml`            |  `v1.6.0` | MIT               | `https://github.com/BurntSushi/toml/blob/v1.6.0/COPYING`             |
| `github.com/bmatcuk/doublestar/v4`      | `v4.10.0` | MIT               | `https://github.com/bmatcuk/doublestar/blob/v4.10.0/LICENSE`         |
| `github.com/charmbracelet/bubbletea`    | `v1.3.10` | MIT               | `https://github.com/charmbracelet/bubbletea/blob/v1.3.10/LICENSE`    |
| `github.com/charmbracelet/lipgloss`     |  `v1.1.0` | MIT               | `https://github.com/charmbracelet/lipgloss/blob/v1.1.0/LICENSE`      |
| `github.com/harumiWeb/tree-sitter-vba`  | `v0.18.0` | MIT               | `https://github.com/harumiWeb/tree-sitter-vba/blob/v0.18.0/LICENSE`  |
| `github.com/sourcegraph/jsonrpc2`       |  `v0.2.0` | MIT               | `https://github.com/sourcegraph/jsonrpc2/blob/v0.2.0/LICENSE`        |
| `github.com/spf13/cobra`                | `v1.10.2` | Apache-2.0        | `https://github.com/spf13/cobra/blob/v1.10.2/LICENSE.txt`            |
| `github.com/tliron/glsp`                |  `v0.2.2` | Apache-2.0        | `https://github.com/tliron/glsp/blob/v0.2.2/LICENSE`                 |
| `github.com/tree-sitter/go-tree-sitter` | `v0.25.0` | MIT               | `https://github.com/tree-sitter/go-tree-sitter/blob/v0.25.0/LICENSE` |
| `gopkg.in/yaml.v3`                      |  `v3.0.1` | MIT OR Apache-2.0 | `https://github.com/go-yaml/yaml/blob/v3.0.1/LICENSE`                |
| `github.com/xuri/excelize/v2`           | `v2.11.1` | BSD-3-Clause      | `https://github.com/xuri/excelize/blob/v2.11.1/LICENSE`              |

## Indirect dependencies

| Module                                  |                                 Version | Licence      | Licence file                                                              |
| --------------------------------------- | --------------------------------------: | ------------ | ------------------------------------------------------------------------- |
| `github.com/aymanbagabas/go-osc52/v2`   |                                `v2.0.1` | MIT          | `https://github.com/aymanbagabas/go-osc52/blob/v2.0.1/LICENSE`            |
| `github.com/charmbracelet/colorprofile` |  `v0.2.3-0.20250311203215-f60798e515dc` | MIT          | `https://github.com/charmbracelet/colorprofile/blob/f60798e515dc/LICENSE` |
| `github.com/charmbracelet/x/ansi`       |                               `v0.10.1` | MIT          | `https://github.com/charmbracelet/x/blob/ansi/v0.10.1/ansi/LICENSE`       |
| `github.com/charmbracelet/x/cellbuf`    | `v0.0.13-0.20250311204145-2c3ea96c31dd` | MIT          | `https://github.com/charmbracelet/x/blob/2c3ea96c31dd/cellbuf/LICENSE`    |
| `github.com/charmbracelet/x/term`       |                                `v0.2.1` | MIT          | `https://github.com/charmbracelet/x/blob/term/v0.2.1/term/LICENSE`        |
| `github.com/erikgeiser/coninput`        |    `v0.0.0-20211004153227-1c3628e74d0f` | MIT          | `https://github.com/erikgeiser/coninput/blob/1c3628e74d0f/LICENSE`        |
| `github.com/inconshreveable/mousetrap`  |                                `v1.1.0` | Apache-2.0   | `https://github.com/inconshreveable/mousetrap/blob/v1.1.0/LICENSE`        |
| `github.com/lucasb-eyer/go-colorful`    |                                `v1.2.0` | MIT          | `https://github.com/lucasb-eyer/go-colorful/blob/v1.2.0/LICENSE`          |
| `github.com/Microsoft/go-winio`         |                                `v0.6.2` | MIT          | `https://github.com/Microsoft/go-winio/blob/v0.6.2/LICENSE`               |
| `github.com/mattn/go-isatty`            |                               `v0.0.20` | MIT          | `https://github.com/mattn/go-isatty/blob/v0.0.20/LICENSE`                 |
| `github.com/mattn/go-localereader`      |                                `v0.0.1` | MIT          | `https://github.com/mattn/go-localereader/blob/v0.0.1/LICENSE`            |
| `github.com/mattn/go-pointer`           |                                `v0.0.1` | MIT          | `https://github.com/mattn/go-pointer/blob/v0.0.1/LICENSE`                 |
| `github.com/mattn/go-runewidth`         |                               `v0.0.16` | MIT          | `https://github.com/mattn/go-runewidth/blob/v0.0.16`                      |
| `github.com/muesli/ansi`                |    `v0.0.0-20230316100256-276c6243b2f6` | MIT          | `https://github.com/muesli/ansi/blob/276c6243b2f6/LICENSE`                |
| `github.com/muesli/cancelreader`        |                                `v0.2.2` | MIT          | `https://github.com/muesli/cancelreader/blob/v0.2.2/LICENSE`              |
| `github.com/muesli/termenv`             |                               `v0.16.0` | MIT          | `https://github.com/muesli/termenv/blob/v0.16.0/LICENSE`                  |
| `github.com/richardlehane/mscfb`        |                                `v1.0.9` | Apache-2.0   | `https://github.com/richardlehane/mscfb/blob/v1.0.9/LICENSE.txt`          |
| `github.com/richardlehane/msoleps`      |                                `v1.0.6` | Apache-2.0   | `https://github.com/richardlehane/msoleps/blob/v1.0.6/LICENSE.txt`        |
| `github.com/rivo/uniseg`                |                                `v0.4.7` | MIT          | `https://github.com/rivo/uniseg/blob/v0.4.7/LICENSE.txt`                  |
| `github.com/spf13/pflag`                |                                `v1.0.9` | BSD-3-Clause | `https://github.com/spf13/pflag/blob/v1.0.9/LICENSE`                      |
| `github.com/tiendc/go-deepcopy`         |                                `v1.7.2` | MIT          | `https://github.com/tiendc/go-deepcopy/blob/v1.7.2/LICENSE`               |
| `github.com/xo/terminfo`                |    `v0.0.0-20220910002029-abceb7e1c41e` | MIT          | `https://github.com/xo/terminfo/blob/abceb7e1c41e/LICENSE`                |
| `github.com/xuri/efp`                   |  `v0.0.3-0.20260924042702-217b81952dec` | BSD-3-Clause | `https://github.com/xuri/efp/blob/217b81952dec/LICENSE`                   |
| `github.com/xuri/nfp`                   |  `v0.0.2-0.20250530014748-2ddeb826f9a9` | BSD-3-Clause | `https://github.com/xuri/nfp/blob/2ddeb826f9a9/LICENSE`                   |
| `golang.org/x/crypto`                   |                               `v0.60.0` | BSD-3-Clause | `https://cs.opensource.google/go/x/crypto/+/v0.60.0:LICENSE`              |
| `golang.org/x/net`                      |                               `v0.64.0` | BSD-3-Clause | `https://cs.opensource.google/go/x/net/+/v0.64.0:LICENSE`                 |
| `golang.org/x/sys`                      |                               `v0.50.0` | BSD-3-Clause | `https://cs.opensource.google/go/x/sys/+/v0.50.0:LICENSE`                 |
| `golang.org/x/text`                     |                               `v0.44.0` | BSD-3-Clause | `https://cs.opensource.google/go/x/text/+/v0.44.0:LICENSE`                |

## Scanner output notes

`go-licenses report ./cmd/xlflow` may report packages under `github.com/harumiWeb/xlflow/...` as `Unknown` until xlflow itself has a root `LICENSE` file. That does not indicate a third-party dependency problem; it means the project licence has not been selected yet.

`github.com/mattn/go-localereader` was reported as `Unknown` by `go-licenses` because the scanner could not find a recognized licence file in the module cache. Review this module manually before the first public release. If necessary, keep this dependency notice as `Unknown` or replace/remove the dependency path by upgrading transitive dependencies.

## Static-analysis test corpus

The following projects are vendored under `testdata/static-analysis-corpus` as
parser and static-analysis fixtures. They are independent test data, not Go
runtime dependencies, and are therefore listed separately from the module
inventory above. The corpus is pinned through
`harumiWeb/tree-sitter-vba@2b944e30c7f76dd3e771d02584b80dd6a4733e4d`, as
recorded in `testdata/static-analysis-corpus/manifest.json`; each project retains its
repository-local `SOURCE.md` and any upstream licence file that was available.

| Project                | Licence   | Original repository                                                          | Saved metadata                                                                                                                                                             |
| ---------------------- | --------- | ---------------------------------------------------------------------------- | -------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `access-examples`      | MIT       | [Access-examples](https://github.com/Access-projects/Access-examples)        | `testdata/static-analysis-corpus/projects/third_party/access-examples/LICENSE`; `testdata/static-analysis-corpus/projects/third_party/access-examples/SOURCE.md`           |
| `better-access-charts` | MIT       | [better-access-charts](https://github.com/team-moeller/better-access-charts) | `testdata/static-analysis-corpus/projects/third_party/better-access-charts/LICENSE`; `testdata/static-analysis-corpus/projects/third_party/better-access-charts/SOURCE.md` |
| `iguana-tex`           | CC-BY-3.0 | [IguanaTex](https://github.com/Jonathan-LeRoux/IguanaTex)                    | `testdata/static-analysis-corpus/projects/third_party/iguana-tex/LICENSE.txt`; `testdata/static-analysis-corpus/projects/third_party/iguana-tex/SOURCE.md`                 |
| `json`                 | MIT       | [JSON](https://github.com/vbacollective/json)                                | `testdata/static-analysis-corpus/projects/third_party/json/LICENSE`; `testdata/static-analysis-corpus/projects/third_party/json/SOURCE.md`                                 |
| `ronecone`             | MIT       | [ROneCOne](https://github.com/WilliamSmithEdward/ROneCOne)                   | `testdata/static-analysis-corpus/projects/third_party/ronecone/LICENSE.txt`; `testdata/static-analysis-corpus/projects/third_party/ronecone/SOURCE.md`                     |
| `selenium-vba`         | MIT       | [SeleniumVBA](https://github.com/GCUser99/SeleniumVBA)                       | `testdata/static-analysis-corpus/projects/third_party/selenium-vba/LICENSE.txt`; `testdata/static-analysis-corpus/projects/third_party/selenium-vba/SOURCE.md`             |
| `std-vba`              | MIT       | [stdVBA](https://github.com/sancarn/stdVBA)                                  | `testdata/static-analysis-corpus/projects/third_party/std-vba/LICENSE`; `testdata/static-analysis-corpus/projects/third_party/std-vba/SOURCE.md`                           |
| `vba-cryptography`     | MIT       | [VBA.Cryptography](https://github.com/GustavBrock/VBA.Cryptography)          | `testdata/static-analysis-corpus/projects/third_party/vba-cryptography/LICENSE`; `testdata/static-analysis-corpus/projects/third_party/vba-cryptography/SOURCE.md`         |
| `vba-dictionary`       | MIT       | [VBA-Dictionary](https://github.com/VBA-tools/VBA-Dictionary)                | `testdata/static-analysis-corpus/projects/third_party/vba-dictionary/LICENSE`; `testdata/static-analysis-corpus/projects/third_party/vba-dictionary/SOURCE.md`             |
| `vba-fast-dictionary`  | MIT       | [VBA-FastDictionary](https://github.com/cristianbuse/VBA-FastDictionary)     | `testdata/static-analysis-corpus/projects/third_party/vba-fast-dictionary/LICENSE`; `testdata/static-analysis-corpus/projects/third_party/vba-fast-dictionary/SOURCE.md`   |
| `vba-fast-json`        | MIT       | [VBA-FastJSON](https://github.com/cristianbuse/VBA-FastJSON)                 | `testdata/static-analysis-corpus/projects/third_party/vba-fast-json/LICENSE`; `testdata/static-analysis-corpus/projects/third_party/vba-fast-json/SOURCE.md`               |
| `vba-json`             | MIT       | [VBA-JSON](https://github.com/VBA-tools/VBA-JSON)                            | `testdata/static-analysis-corpus/projects/third_party/vba-json/LICENSE`; `testdata/static-analysis-corpus/projects/third_party/vba-json/SOURCE.md`                         |
| `vba-memory-tools`     | MIT       | [VBA-MemoryTools](https://github.com/cristianbuse/VBA-MemoryTools)           | `testdata/static-analysis-corpus/projects/third_party/vba-memory-tools/LICENSE`; `testdata/static-analysis-corpus/projects/third_party/vba-memory-tools/SOURCE.md`         |
| `vba-web`              | MIT       | [VBA-Web](https://github.com/VBA-tools/VBA-Web)                              | `testdata/static-analysis-corpus/projects/third_party/vba-web/LICENSE`; `testdata/static-analysis-corpus/projects/third_party/vba-web/SOURCE.md`                           |
| `wasabi`               | MIT       | [Wasabi](https://github.com/vbacollective/wasabi)                            | `testdata/static-analysis-corpus/projects/third_party/wasabi/LICENSE`; `testdata/static-analysis-corpus/projects/third_party/wasabi/SOURCE.md`                             |
| `webxcel`              | MIT       | [webxcel](https://github.com/michaelneu/webxcel)                             | `testdata/static-analysis-corpus/projects/third_party/webxcel/LICENSE`; `testdata/static-analysis-corpus/projects/third_party/webxcel/SOURCE.md`                           |

The manifest and provenance files document the source paths, fixture profiles,
and any normalization or file removal performed during import. Refreshes must
preserve these attribution files and are governed by
`docs/specs/static-analysis-corpus.md`.

## VS Code Designer icon assets

The extension bundles Microsoft's Codicons from `@vscode/codicons`
`0.0.46-24` under the Creative Commons Attribution 4.0 International licence.
Source: [microsoft/vscode-codicons](https://github.com/microsoft/vscode-codicons).
The distributed Webview includes the upstream licence as
`dist/userFormDesigner/CODICONS-LICENSE.txt`. Icons are used without changes;
the glyph collection includes a Git logo credited upstream to Jason Long under
CC BY 3.0. Preserve the upstream attribution when packaging the extension.

## Licence notes

### Embedded portable reference metadata

The Tier 3 VBIDE CodeModule documentation bundle uses the same pinned VBA-Docs revision and CC BY 4.0 terms. Original notices are retained in scripts/portable-catalog/tier3/inputs; the source lock and embedded portable-tier3-provenance.json record attribution, transformations and hashes. It adds curated partial positives only to historical unscoped use, with no new COM profile. See the [Tier 3 guide](scripts/portable-catalog/tier3/README.md).

The separate Tier 2 Office/Scripting documentation bundle uses that same pinned
VBA-Docs revision `98410e36dbec545ad507cbca370a13c1b948b881` under CC BY 4.0.
Original notices are retained in `scripts/portable-catalog/tier2/inputs`, with
source paths, original/selected hashes, modifications and attribution in its
source lock and embedded `portable-tier2-provenance.json`. Legacy and Tier 1
provenance are preserved. NetOffice at
`193ef43d3185c93a82a197e9f773b1f130e3d53c` is a separately hashed research
crosscheck under its [MIT notice](https://github.com/NetOfficeFw/NetOffice/blob/193ef43d3185c93a82a197e9f773b1f130e3d53c/LICENSE.txt)
(Sebastian Lange 2011–2018; Jozef Izso 2015–2022); no wrapper code, helpers,
overloads or product-extracted metadata are imported from it. See the
[Tier 2 guide](scripts/portable-catalog/tier2/README.md).

The generated Tier 1 documentation slice and selected source excerpts use
Microsoft Corporation and contributors' VBA-Docs at revision
`98410e36dbec545ad507cbca370a13c1b948b881`, under
[CC BY 4.0](https://creativecommons.org/licenses/by/4.0/). The
[upstream notices](https://github.com/MicrosoftDocs/VBA-Docs/blob/98410e36dbec545ad507cbca370a13c1b948b881/ThirdPartyNotices)
distinguish documentation/content (CC BY 4.0) from code (MIT). Source selections,
identifiers, values and reviewed signatures are transformed into xlflow JSON;
generated metadata omits descriptions/code samples. No Microsoft endorsement is
implied. Original `LICENSE`, `LICENSE-CODE` and `ThirdPartyNotices` are retained
in `scripts/portable-catalog/inputs`; the lock and embedded
`portable-tier1-provenance.json` record revisions, hashes, attribution,
modifications and partial coverage. Existing curated data retains its separate
provenance below. No private Office-extracted payload is redistributed.

Selected identifiers, numeric enum values and FileDialog signatures in the
portable Office/MSForms catalog are transcribed from Microsoft Corporation and
contributors' [VBA-Docs](https://github.com/MicrosoftDocs/VBA-Docs) at revision
`cfee1b35b419270636defdbee0ac96e5ded071bb`, under
[CC BY 4.0](https://creativecommons.org/licenses/by/4.0/) as recorded in the
[upstream LICENSE](https://github.com/MicrosoftDocs/VBA-Docs/blob/cfee1b35b419270636defdbee0ac96e5ded071bb/LICENSE).
The transcription selects facts/signatures into JSON and omits prose and code
samples; it does not include proprietary TypeLib binaries. Source paths,
attribution, modification notice and warranty/license links are preserved in
the embedded `internal/vbadb/builtin/catalog-provenance.json` resource. No
endorsement is implied. See `docs/specs/portable-metadata.md` for coverage and
redistribution limits; the documentation license is not asserted to cover
arbitrary metadata extracted from installed Office products.

The separate ADODB.Stream A1 bundle selects documentation/declarations from
Microsoft Corporation and contributors' VBA-Docs revision
`98410e36dbec545ad507cbca370a13c1b948b881` and
[office-developer-client-docs](https://github.com/MicrosoftDocs/office-developer-client-docs/tree/eedbd61ca40689e7cfed5e1cfd9440a9dc3ab7a5)
revision `eedbd61ca40689e7cfed5e1cfd9440a9dc3ab7a5`. Documentation/content uses
[CC BY 4.0](https://creativecommons.org/licenses/by/4.0/); code uses MIT.
NetOffice revision `193ef43d3185c93a82a197e9f773b1f130e3d53c` contributes only
reviewed constructor and numeric enum snippets under MIT (Sebastian Lange and
Jozef Izso). Selections, whitespace normalization and JSON projections are
modifications; no endorsement is implied. All seven original license and notice
texts are retained with the established whitespace normalization in
`scripts/portable-catalog/adodb-stream/inputs`,
with exact source paths, hashes, attribution and limitations in its lock and
`portable-adodb-stream-provenance.json`. No proprietary Office metadata or wrapper
helpers are imported. See the [A1 source guide](scripts/portable-catalog/adodb-stream/README.md).

The independent VBIDE component collection B1 bundle selects VBA-Docs
`98410e36dbec545ad507cbca370a13c1b948b881` documentation (Microsoft Corporation
and contributors, CC BY 4.0; code MIT) and NetOffice
`193ef43d3185c93a82a197e9f773b1f130e3d53c` declarations/inheritance (Sebastian
Lange and Jozef Izso, MIT). Selection, whitespace normalization and JSON
projection are modifications; no endorsement is implied. Original documentation
LICENSE, LICENSE-CODE, ThirdPartyNotices and NetOffice LICENSE.txt texts are
retained in `scripts/portable-catalog/vbide-components/inputs/license-*.txt`.
Raw/selected hashes, exact source paths, attribution and limitations remain in
the independent lock and `portable-vbide-components-provenance.json`.
See the [B1 source guide](scripts/portable-catalog/vbide-components/README.md).

The independent ADODB.Stream.Mode A2 bundle selects Stream get/put, Mode and
ConnectModeEnum documentation from the same pinned Microsoft VBA-Docs and
office-developer-client-docs revisions above (Microsoft Corporation and
contributors; content CC BY 4.0, code MIT). NetOffice at the same pinned revision
corroborates the property and enum under MIT (Sebastian Lange and Jozef Izso).
All seven original license/notice texts are retained with established whitespace
normalization in `scripts/portable-catalog/adodb-stream-mode/inputs/license-*.txt`.
Selection, normalization and JSON projection are modifications; no endorsement
is implied. Original/selected hashes, exact paths and attribution are retained
in its independent lock and `portable-adodb-stream-mode-provenance.json`.
See the [A2 source guide](scripts/portable-catalog/adodb-stream-mode/README.md).

The independent VBComponent.Type B2 bundle selects the object-specific Type
table from VBA-Docs `98410e36dbec545ad507cbca370a13c1b948b881` (Microsoft
Corporation and contributors; content CC BY 4.0, code MIT), and inherited getter
and enum snippets from NetOffice `193ef43d3185c93a82a197e9f773b1f130e3d53c`
(Sebastian Lange and Jozef Izso, MIT). Original LICENSE, LICENSE-CODE,
ThirdPartyNotices and NetOffice LICENSE.txt texts are retained with established
whitespace normalization in `scripts/portable-catalog/vbide-component-type/inputs`.
Selection, normalization and projection are modifications; no endorsement is
implied. Raw/selected hashes, attribution and applicability remain in its lock
and `portable-vbide-component-type-provenance.json`.
See the [B2 source guide](scripts/portable-catalog/vbide-component-type/README.md).

The independent VBProject.FileName B3 bundle selects project/host-document path
prose from the same VBA-Docs revision and public owner/getter/inheritance
declarations from the same NetOffice revision. Receiver ownership, String and
getter-only facts are attributed to NetOffice; the primary consolidated page
does not enumerate Applies To. These curated facts are not native TypeLib or
identity/version/LCID qualification. Original four license/notice texts,
raw/selected hashes, whitespace-normalization and modification attribution are
retained in `scripts/portable-catalog/vbide-project-filename/inputs` and
`portable-vbide-project-filename-provenance.json`. No endorsement is implied.
See the [B3 source guide](scripts/portable-catalog/vbide-project-filename/README.md).

The independent Scripting.GetFileName C1 bundle retains primary receiver, parts,
Remarks and NOTE from VBA-Docs98410, including its input "path string" wording.
The exact input type remains unspecified and is conservatively represented as
Variant under the existing Tier2 contract; String return has explicit Remarks
evidence. Three original license/notice texts, raw/selected hashes and change
attribution are retained in `scripts/portable-catalog/scripting-getfilename` and
its output provenance. No native/profile qualification or endorsement is implied.
See the [C1 source guide](scripts/portable-catalog/scripting-getfilename/README.md).

### MIT

The MIT Licence is a permissive licence. It generally allows use, copying, modification, distribution, and sublicensing, provided that the copyright notice and permission notice are included in copies or substantial portions of the software.

### BSD-3-Clause

The BSD 3-Clause Licence is a permissive licence. It generally allows redistribution and use in source and binary forms, with or without modification, provided that the licence conditions are met. It also includes a non-endorsement clause.

### Apache-2.0

The Apache License 2.0 is a permissive licence. It generally allows use, reproduction, modification, distribution, and sublicensing, subject to its conditions. It also includes an express patent licence and NOTICE-related requirements when applicable.

### CC-BY-3.0

The Creative Commons Attribution 3.0 Unported licence permits sharing and
adaptation with attribution. The IguanaTex source metadata records this
licence; preserve that attribution when redistributing the fixture.

## Review checklist before release

Before publishing a binary release, verify this file against the `./cmd/xlflow` dependency closure or an automated licence scanner.

```bash
go list -deps ./cmd/xlflow
```

For a stricter release check, use a licence scanning tool such as `go-licenses` or an equivalent SBOM/licence scanner and compare the result with this file.

```bash
go install github.com/google/go-licenses@latest
go-licenses report ./cmd/xlflow
```

If dependency versions change, update this file together with `go.mod` and `go.sum`.
