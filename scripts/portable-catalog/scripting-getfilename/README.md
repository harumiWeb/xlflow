# Scripting.GetFileName partial source bundle

Run `python -B scripts/portable-catalog/scripting-getfilename/generate.py check`
or `generate` offline. This independent C1 bundle adds one GetFileName method
to the existing Scripting.FileSystemObject type, with no new types/constants.

Pinned VBA-Docs98410 establishes the receiver and required pathspec. The full
reviewed Remarks explicitly supports String return, and the NOTE calls the
input a "provided path string". That text is retained rather than hidden.
The part table does not declare the exact COM parameter type; Variant follows
the existing Tier2 rule for unspecified precise Scripting types. It is not
independent VT_VARIANT proof or a String-only input restriction. No optional,
default, passing-mode, readonly/property or runtime filesystem fact is inferred.

The original three license/notice texts, raw/selected hashes and modification
attribution are preserved. Closed snapshots reject missing, duplicate, unknown
prose/markup or source/license drift before either output changes. Individual
atomic replacements do not form a two-file transaction. Producer and lock
changed together are outside source authentication; startup/end snapshot checks
do not prove loader bytecode self-attestation.

Historical unscoped curated same-arity correction/fill remains intentional;
more expressive generated ParamArray contracts remain protected. Scoped matching
local full fields/omissions remain authoritative and portable-only ignores
caches. No Scripting profile/LCID is newly qualified; unsupported, omitted or
broken references stay Incomplete. Partial misses never prove absence.

The bounded WebShared267 API query is separate from canonical project binding,
VBE compilation and semantic gold. File-existence/path resolution, other API
gaps, #1047 form binding, full gold/inventory/oracle and performance remain open.
