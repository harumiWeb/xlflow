# Saved profile functional acceptance mapping

This maps the approved 28-case plan to ordinary synthetic tests. It is not a
record of full corpus, VBE, performance or production LSP acceptance. A test
method can protect multiple contracts; named subtests are not independent gold
sites. The committed gold ledger and corpus source/snapshots remain unchanged.

| Case | Contract                                                | Owning verification                                                                |
| ---- | ------------------------------------------------------- | ---------------------------------------------------------------------------------- |
| T01  | No opt-in preserves legacy six/contract 2               | Existing bounded tests; Python legacy compatibility                                |
| T02  | Missing explicit manifest/inventory/provenance fails    | `TestSavedProfileRejectsInvalidManifest`                                           |
| T03  | Duplicate/unknown fields, invalid UTF-8 fail            | `TestSavedProfileStrictJSONAndProvenance`                                          |
| T04  | Exact input digests required                            | Manifest/provenance tests; Python scope pairing                                    |
| T05  | Cohort commit blob and selected source agree            | Manifest source-hash/cohort-revision controls                                      |
| T06  | One project, exact document set                         | Foreign project and duplicate-document controls                                    |
| T07  | 32 sites/eight files/256 KiB before parsing             | Existing bounded preselection and `TestSavedProfileSourceBudgetsBeforeParsing`     |
| T08  | Raw projection cannot be edited                         | `TestSavedProfileIncompleteSelectionsAndProjection`                                |
| T09  | Empty inventory is valid incomplete                     | Same incomplete-selection test                                                     |
| T10  | Unsupported groups preserve incomplete                  | Same test plus existing reader fixture tests                                       |
| T11  | Applicable known type is an isolated positive           | `TestSavedProfileCanonicalFactsAndDenominators`                                    |
| T12  | Zero/excluded groups/duplicate GUID rules               | Incomplete-selection test; existing saved reader/semanticrefs tests                |
| T13  | Wrong version/unknown availability stays incomplete     | `TestSavedProfileReferenceOrderAndVersionMismatch`; existing semanticrefs controls |
| T14  | Preserve reference order and identity                   | Same order/mismatch test; Python pairing                                           |
| T15  | Shadowing and unchecked external calls                  | Canonical-fact test and existing collector tests                                   |
| T16  | Missing canonical anchor is a failure                   | Existing `TestBoundedMissingAnchorFailsInsteadOfDroppingDenominator`               |
| T17  | Retain same-range fact multiplicity                     | Canonical-fact rows and Python denominator controls                                |
| T18  | Keep unknown demand cohort when positivity changes      | Python existing aggregation denominator/attribution tests                          |
| T19  | Strict contract-3 fields/completeness                   | `test_saved_profile.py` descriptor/seal/row rejection controls                     |
| T20  | Legacy 1/2/historical evidence unchanged                | Existing Python historical reader fixture and new mixed-version tests              |
| T21  | Reject mixed versions or differing input/cache profiles | Python pairing tests                                                               |
| T22  | Cohort and runtime revisions are separate               | Go cohort blob test; Python before/after source identities                         |
| T23  | Empty/inconclusive gold gate unavailable                | New contract-3 gold rejection and existing FP gate controls                        |
| T24  | Lexical 200 is a separate stream                        | Existing lexical integrity tests; strict `lexical_profile` label                   |
| T25  | Safe descriptor has no raw private data                 | `TestSavedProfilePreflightAndSafeEvidence`; Python extra-field rejection           |
| T26  | Cold/warm functional repeatability and strict pairing   | Canonical-fact cold/warm test; Python cache/version controls                       |
| T27  | Providing inventory does not imply resolution           | Incomplete selections, mismatch and unknown-name controls                          |
| T28  | Partial result directories are not accepted evidence    | Python missing/tampered auxiliary/digest controls                                  |

Future saved-inventory measurement runs require a clean, commit-stamped native
clone. Focused tests can run in the normal worktree. No existing assertion,
timeout or skip is relaxed for this mapping.
