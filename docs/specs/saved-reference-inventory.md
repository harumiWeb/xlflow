# Saved-workbook reference inventory

Issue #1046 adds a bounded, file-only inventory adapter for the Linux-first
workflow tracked by #1023. It uses the existing CFB/OVBA readers, reference
group parser, semantic TOML and exact TypeDB selection. TypeDB payload and
manifest schemas, captured snapshot APIs and Windows acquisition are unchanged.

## Discovery and explicit application

```sh
xlflow inspect references --path build/Book.xlsm --out references.json
# Review the complete protected JSON file; successful stdout is summary-only.
# Explicit sensitive stdout inventory and TOML preview, if desired:
xlflow inspect references --path build/Book.xlsm --json
xlflow type db apply-references --inventory references.json --config xlflow.toml --json
```

These file-writing examples are supported on Windows/Linux. On Darwin, use
`xlflow inspect references --path build/Book.xlsm --json` without `--out` to
review the inventory and TOML preview on stdout. Manage that output privately
and manually edit the existing configuration from the reviewed preview.
Use `--json` for the full inventory, including retained raw bytes and parse
warnings. On successful inspection, reference-summary text emits only fixed
status/counts and guidance, including
when `--out` is selected: no decoded names, identities, library/project paths,
raw bytes, semantic preview or free-form reference warnings are logged. The
summary also omits the distinction between unsupported-only records and a
truly empty span. `--json` / `--format json` deliberately opt into detailed
stdout; protect terminal/CI captures as well as any separate review file.
`--out` retains the complete inventory but does not opt into detailed stdout.
This is not redaction of every command diagnostic. Failure messages and shared
warnings may include workbook, review-output or other filesystem paths. Keep
stdout/stderr diagnostic captures private even without explicit JSON output.
Darwin `--out` and `apply-references` return explicit unsupported errors before
creating review/sibling files or modifying configuration, including ordinary
ACL-free files. Pure Go cannot establish the required ACL protection there;
no C/CGO dependency is added. `--replace-semantic` cannot bypass this boundary.

`inspect references` defaults to the configured workbook when `--path` is
omitted. An explicit path requires no project configuration. It supports text
and JSON output (`--format json` or `--json`); Markdown is rejected. It reads
the conventional `xl/vbaProject.bin` package part and then only `VBA/dir`.
Alternate package relationships/layouts, duplicate parts, missing VBA parts,
malformed CFB/dir structures and project parts larger than 64 MiB fail closed.
The package must have exactly one conventional internal root relationship to
`xl/workbook.xml` and one conventional internal VBA relationship to
`vbaProject.bin`; alternate roots/targets and orphan conventional-named VBA
parts are refused. Each relationship XML part is bounded to 1 MiB.
The selected `xl/workbook.xml` entry must exist exactly once. This checks part
presence, without opening its body or adding a general workbook XML validator.
The existing OVBA decompressor separately bounds decompressed dir data to
64 MiB. It does not parse module sources, protection or Designer streams.

Discovery does not change TOML or acquire metadata. `--out` creates a new
private-mode JSON file and refuses an existing destination, including a link.
The exact serialized bytes, including indentation and trailing newline, must
fit the same 192 MiB limit used by application; oversized output is rejected
before a review file or successful handoff hint is published.
Choose a new filename to refresh evidence. The JSON retains raw path strings
as evidence; treat it as potentially private and review before sharing.

Application takes the separate reviewed JSON, not the CLI envelope. Its
schema/source and projection must match a fresh parse of the retained raw
bytes, including completeness, order, nullable fields and warnings. This
detects inconsistent edits; it does not authenticate the originating workbook
or prevent a user from authoring a different internally consistent raw stream.
It uses the reviewed snapshot, without reopening the workbook or its reference
paths. JSON reads are bounded to 192 MiB. No native importer, bridge, registry,
installed-library probe or network request participates in either command.
Both commands stay local under WSL; use `--wsl=false` for Linux isolation.

Application requires an existing regular `xlflow.toml`, validates the current
configuration and refuses existing authored semantic settings by default.
`--replace-semantic` explicitly replaces the whole semantic selection with the
reviewed candidate. It supports standalone `[semantic]` and
`[[semantic.references]]` tables, including spaces/tabs inside their bare
headers (for example `[ semantic ]`). Quoted/dotted alternate layouts remain
unsupported. Unrelated authored bytes, comments and line
endings remain unchanged; parsed nonsemantic maps and the intended semantic
map are compared before publication. Unsupported alternate layouts fail closed
and require manual editing from the preview. It never rewrites other settings
with the general configuration renderer. An empty usable candidate is refused.

A source-tree lease protects cooperating project mutations. Before admission,
application reads and validates the existing regular configuration and checks
the semantic replacement policy. Missing, invalid or conflicting targets do
not acquire a source-tree key. Under the lease, it revalidates the preflight
identity, bytes and security and checks cancellation before publication.
The lease is released before rendering either success or failure, so queued
`coordination_cleanup_failed` warnings reach that terminal result. A cleanup
warning does not roll back a completed rename or change publication success;
follow the shared-file coordination guide before any offline marker recovery.
The same configuration-parent source-tree key also protects the scalar setting
switch in `form migrate sidecar`. After local preflight, migration acquires
the forms tree and its shared ancestors as well as the configuration
parent and its ancestors before the existing workbook lease. Source requests
never wait. Migration may wait for the workbook while holding these grants.
See the [cross-kind waiting rules](workbook-coordination.md#source-tree-resource-extension).
Both stay held from Designer capture through input revalidation,
generation, the scalar switch and any rollback. Workbook then source admission
are released before rendering either terminal result, including admission
failure warnings. The existing workbook descriptor, wait/recovery policy and
borrowed Runner grants remain in use without a second acquisition.
Both configuration writers use the existing default manager without a local-only
fallback when shared coordination is unsupported. Already-sidecar repair
writes no TOML. It now takes the same forms hierarchy before workbook
admission and holds both through writes and rollback. It does not separately
require the configuration parent. The default manager must support the forms
mapping. This excludes overlapping file pull trees, including external
forms shared across workbooks. External editors and unrecognized aliases
remain outside this guarantee. Migration's tracked
artifact rollback is not a transaction spanning every filesystem write.
The config scalar utility does not reacquire the lease. Cancellation before
generation or the scalar switch rolls back recorded artifacts in reverse order;
after a successful scalar switch, cancellation or cleanup warnings must not
roll back generated artifacts alone. The migration-only configuration switch
requires a regular non-symlink file opened read/write without creating or
initially truncating it. Under the existing grants, frm migration checks that
opening prerequisite before Designer capture and again immediately before
generation; known prerequisite failures leave artifacts untouched. This uses
only non-creating, non-truncating opens and metadata checks, with no trial write,
sync or permission change. Artifact-only sidecar repair does not gain this
configuration-writing prerequisite. The scalar switch retains its own opening,
identity/mode and byte checks: preflight cannot exclude subsequent failures or
external changes. It reads and updates the same verified file handle,
truncates and syncs, verifies identity, mode and resulting bytes, then closes
before reporting commit. For a shorter render, the single write image is padded
with ASCII spaces to the original length, so a completed write does not retain
old TOML suffix bytes before truncation. Write counts and known partial-write
recovery use that same image; final bytes must still equal the unpadded render.
Padding adds temporary memory proportional to the original size when shrinking.
This does not make partial writes, interrupted recovery or the whole operation
crash-atomic, and does not establish durability before sync.
On failure it restores the original bytes only when identity,
mode and contents still match the original or a known result of its own writes.
Close-error recovery reopens only the same verified generation without create
flags. Unknown state is left untouched and reported with the original failure;
restoration failure is also reported. Other scalar writers retain their existing
write policy. This is best-effort in-place recovery, not ABA or ACL-change
attestation or a filesystem transaction.
The operation error is separate from the observed configuration outcome. After
recovery/close, a bounded read-only reopen under the lease checks the original
file identity/mode and the handle/path before and after reading, including the
path after close. Only exact original bytes selecting `frm` authorize artifact
rollback. Exact rendered or padded-image bytes selecting `sidecar` retain all
generated outputs; unknown bytes, generation/mode changes or unreadable state
also retain them. Both cases still fail with `form_migrate_failed` and require
manual comparison of `xlflow.toml` and forms before retrying. A later switch-time
initial open/read failure without verified original state conservatively retains
outputs too, unlike the prerequisite refusal before generation.
This includes overwritten outputs and does not create a new backup. A visible
old/new image is not proof of sync durability or a successful operation; primary
and restoration errors remain observable even if original bytes are readable.
Each artifact's prior contents or new-file
state is registered before attempting its write, so truncation or partial-write
errors participate in reverse rollback; success bookkeeping follows a successful
write. This is still best-effort restoration, not filesystem atomicity:
directories, hard kills and failed rollback retain their existing limits.
Revalidation does not attest
every FRM/FRX/Designer byte or prevent an uncooperative writer or ABA change.
Publication uses
a flushed sibling temporary file and rename. On Windows and Linux it reads
original contents and security from the same handle, creates an empty sibling
with equivalent security, and verifies that security before writing any
configuration data. It rechecks original security before writing, then sibling
contents/security and original identity/contents/security before replacement.
Cancellation or an observed concurrent edit prevents publication.
This is not protection against an uncooperative edit after that final check.
Restart an existing language server after applying reference configuration.

Windows compares owner/group SIDs, non-null DACL ACE bytes in order, DACL
presence/default/protection/inheritance control flags, mandatory label and file
mode. Review output is created with a protected current-user-only DACL and
verified before writing, rather than relying on Unix mode 0600. A wholly
inherited configuration DACL may use normal sibling creation only when the
creation-time security matches exactly. The sole normalization exception is
an otherwise identical protected descriptor whose masked control changed from
0x1404 to 0x1004: the same empty handle restores the same non-null DACL with
SetSecurityInfo and must pass strict recapture before any body is written.
Other differences or failures reject the operation. No source/parent ACL is
modified and no security repair occurs after rename. Encrypted/read-only files
and filesystems without persistent ACLs are refused. This does not claim full
audit SACL, central policy, alternate-stream or encryption preservation. See
[Windows file security](https://learn.microsoft.com/en-us/windows/win32/fileio/file-security-and-access-rights)
and [SetSecurityInfo](https://learn.microsoft.com/en-us/windows/win32/api/aclapi/nf-aclapi-setsecurityinfo).

Linux preserves uid/gid, ordinary mode, POSIX access ACL and observed SELinux/
SMACK labels. Configuration siblings start with requested mode 0600 and must
verify creator ownership and disabled group/other access. Ownership and labels
are prepared while private; changing uid first limits owner permissions to
0000 and verifies that restriction before transferring ownership. If private
preparation cannot be established, the operation fails before copying settings.

An existing access ACL is replaced directly on the same fd after uid/gid/labels
match. This branch never restores the original mode with chmod: when an ACL
mask exists, its group mode bits need not be the owning group's actual rights.
Only the ACL-absent branch removes inherited access ACL metadata while private,
directly confirms absence, then applies the original ordinary mode once. Both
branches require strict final uid/gid/mode/ACL/label equality. There is no chmod
repair after failed ACL restoration. See [Linux acl(5)](https://man7.org/linux/man-pages/man5/acl.5.html),
[xattr(7)](https://man7.org/linux/man-pages/man7/xattr.7.html), and the pinned
[ACL-derived mode update](https://github.com/torvalds/linux/blob/v6.12/fs/posix_acl.c)
and [ext4 ACL setter](https://github.com/torvalds/linux/blob/v6.12/fs/ext4/acl.c).
Single-attribute replacement does not imply a transaction across all syscalls
or identical behavior on every filesystem/LSM.

Attribute listing/reads are bounded to 64 KiB. Access ACL capture probes the
attribute directly, regardless of listing; only ENODATA establishes absence.
Unreadable, empty or indeterminate ACL values fail closed. Unknown security/system
attributes, special mode bits, failed restoration or unequal recapture reject
before confidential data is copied. Arbitrary user xattrs are not preserved;
capability/IMA/EVM metadata is not mechanically copied. A failed operation
leaves the original contents/security unchanged and removes only its owned
sibling. No privilege escalation or parent-directory ACL changes participate.

The creation-time same-handle identity registers sibling cleanup before a later
publication Stat. The later Stat still supplies the final mode/security checks;
the initial Linux identity may precede chmod. Cleanup only attempts removal
when the path still matches the owned identity. An initial identity-read failure
closes the handle before any configuration body is written, but can leave an
empty file: an unproven path is never deleted by name alone. Lstat/Remove errors,
renamed files and uncooperative changes after the identity check are not a
guarantee of residue-free cleanup.

A hard kill bypasses deferred cleanup and may leave a partial or full settings
copy in `.xlflow-references-*.tmp`. On Windows/Linux it retains the supported
security established before writing; later restrictions/deletion of the main
config do not affect that separate copy. After confirming no operation is
active, privately inspect the exact candidate's identity, contents and security
and remove only a confirmed residual file. Its name alone is not ownership
proof; do not bulk-delete unknown files. There is no automatic reclamation or
recovery redesign in this slice.

Darwin has a dedicated compile-time refusal boundary for these two file-writing
operations; read-only stdout discovery remains available. Other platforms
outside Windows/Linux/Darwin retain legacy mode-only behavior, without a claim
of verified ACL preservation or private review-file protection.

Printed follow-up commands quote path arguments for PowerShell on Windows and
POSIX shells elsewhere. Path values remain literal arguments, including spaces,
apostrophes (including PowerShell U+2018/U+2019/U+201A/U+201B quote forms) and
expansion/metacharacter spellings. File new/init and discovery
share this rule. The Linux workflow runner resolves its temporary root before
deriving HOME/cache and subprocess paths, including on Python versions that
return relative `mkdtemp` paths for a relative work directory.

The complete single-quote set is defined by PowerShell's
[CharTraits.IsSingleQuote](https://github.com/PowerShell/PowerShell/blob/v7.6.0/src/System.Management.Automation/engine/parser/CharTraits.cs).
Parser-only AST controls cover each of its five characters and mixed literal
data without invoking a generated command or evaluating supplied path text.

## Wire and uncertainty contract

The primary wire authority is [MS-OVBA LibidReference, section 2.1.1.8](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-ovba/3737ef6e-d819-4186-a5f2-6e258ddf66a5).
GUIDs normalize to uppercase braces. Major and minor are unsigned hexadecimal
words (one to four digits); LCID is an unsigned hexadecimal value (one to eight
digits). LCID `409` means 1033, not decimal 409. Explicit `0` survives as zero;
missing/unobserved identity fields remain null, not zero. The MBCS decoder uses
PROJECTCODEPAGE, including 1252 and 932. Neither paths nor registration names
are used as identity substitutes.

[MS-OVBA Project Reference Information Example, section 3.1.2.2](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-ovba/5552ca88-b611-415f-910a-11d47b5a0737)
and [REFERENCEPROJECT, section 2.3.4.2.2.6](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-ovba/08280eb0-d628-495c-867f-5985ed020142)
establish the separate group shapes. The adapter preserves source order and
group boundaries. Optional REFERENCENAME is not fabricated from display text.
PROJECT retains absolute/relative project identifiers and its unsigned 32/16
bit project versions; it has no registered COM identity. CONTROL retains its
twiddled and extended stored identities, extended name and OriginalTypeLib GUID
separately. A preceding ORIGINAL belongs to that CONTROL group and retains its
own identity. The extended EXD GUID must never replace OriginalTypeLib or be
assumed to identify the original Forms library. All groups have owned raw bytes;
`Project.ReferencesRaw` is unchanged and copied into the inventory losslessly.

Unsupported or malformed reference groups produce an incomplete inventory with
the full raw span and a warning. This slice withholds the entire decoded list
when the strict group parser fails, rather than publishing a misleading valid
prefix. Structural CFB/dir failures are errors, not successful empty evidence.
Saved discovery locates the entire reference span after the documented
[PROJECTINFORMATION](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-ovba/5abef063-3661-46dd-ba80-8cb507afdb1d)
prefix, including optional compatibility/version constants fields. Unknown
leading or unknown-only reference records remain in raw evidence and produce
an unsupported/incomplete inventory. They cannot be absorbed into project
information by the shared parser's intentionally permissive metadata policy.
An indeterminate information boundary is a discovery error. This adapter does
not tighten the general dir parser or validate unrelated module records.

Saved-inventory discovery requires a present PROJECTMODULES boundary that passes
the existing section parser. The shared dir parser exposes boundary-presence
metadata without changing its existing partial-metadata acceptance policy.
A missing boundary (including codepage-only dir input) is a discovery error,
never an empty raw-reference snapshot. Failed discovery publishes no review
JSON. A genuinely empty reference span with a valid PROJECTMODULES section
remains inspectable, and its empty semantic candidate remains ineligible for
application.

Every saved inventory has `complete=false`, nullable `effective` identity and
nullable `broken` status, with explicit reasons. It cannot establish implicit
VBA/Excel references, installed availability, host completeness, VBE binding,
or an effective Office version. In particular, the form-free mismatch recorded
in #1046 (saved stdole 2.0/Office 2.0 versus the separate reopened VBA 4.2,
Excel 1.9, stdole 2.0/Office 2.8 observation) must not be resolved by inserting
catalog references or rewriting 2.0 to 2.8. That observation is not reproduced
by these file-only tests and its cause remains unknown.

## Semantic selection and remaining gates

The preview/apply adapter selects only named REGISTERED groups with an exact
nonzero GUID, positive captured major version, explicit minor and explicit LCID
representable by the existing configuration's integer fields. Captured major
zero remains excluded with a warning; manually authored major zero remains
supported by the existing TOML contract. PROJECT, CONTROL and ORIGINAL/CONTROL
are displayed but excluded with reasons in this slice. A duplicate selected
GUID is a validation error, not silently deduplicated or reordered.

Unknown installed availability is not labeled broken. Selected `broken=false`
is the existing semantic matching input, not proof of installation. Exact
identity/version/locale selection and partial namespace coverage still govern
positive resolution. `references_complete=false` always disables external
absence proofs, even with exhaustive synthetic namespace metadata. Office wire
2.0 cannot select portable Office 2.8; omitted VBA/Excel stay omitted.

Native file `new` and `init` point to review of the actual written/copied saved
workbook. The same explicit discovery works after `pack --blank`, generated
Forms additions, and template-based `pack`: it sees only references actually
serialized by the existing writer or retained from that template. No inventory
is inferred from source spelling, FormSpec, host names or catalog membership.
Source edits after discovery require a fresh pack/push and new discovery before
updating scope; config is not automatically synchronized.

Automatic new/init/template-profile application, CONTROL-to-original semantic
mapping, live effective identity/availability, complete host inventories and
all original acceptance criteria remain separate gates. #1046 and #1023 stay
open. Windows/COM acquisition keeps all #1037 trust, supervision and publication
boundaries. No VBE semantic diagnostic or severity change is made here.

## Deterministic verification and provenance

New tests author synthetic byte streams and generated blank projects using the
existing writers. No Office extraction, private workbook or external fixture is
copied/distributed. Microsoft specifications above are cited as wire authorities;
the tests do not redistribute their prose, code examples or binary documents.

Positive/negative controls cover hexadecimal words/locale, unsigned extremes,
explicit zeros versus absent fields, optional names, 1252/932, reordered groups,
PROJECT/CONTROL/ORIGINAL, distinct original and EXD GUIDs, every nonempty
truncation of synthetic PROJECT/CONTROL groups, malformed embedded lengths,
unsupported records, raw ownership, JSON tampering, duplicate/missing/oversized
package parts, exact positive metadata, incomplete misses, TOML conflicts and
concurrent/canceled config publication. Generated form-free and Forms-reference
readback verifies stored identities without claiming a live VBE observation.

`scripts/dev/test-saved-reference-workflows.py` exercises an actual Linux CLI
in a disposable directory, with a fresh HOME/cache and blocked network in the
caller container. It checks plain/default new, init, blank and template pack,
review/apply, conflict refusal, malformed review refusal and empty TypeDB cache.
Build dependencies may be mounted read-only separately; they are not runtime
TypeDB evidence. No COM, registry, bridge, TypeLib acquisition, production LSP,
large corpus or 1199-procedure benchmark is part of this verification.

Existing macOS native acceptance runs focused ordinary-file and restrictive
ACL fixture controls before its complete suite. Both require stdout discovery
success, unsupported apply/export, no review/sibling output, and unchanged
original contents, identity, owner/group, mode and ACL. Only the disposable
fixture file receives a deny-execute ACE; no parent/user ACL or privilege is
changed. The focused JSONL is hashed in acceptance evidence and missing, skipped
or failed controls are rejected. PR amd64 native execution and arm64 Apple-SDK
cross-build remain distinct; cross-compilation does not prove native execution.
