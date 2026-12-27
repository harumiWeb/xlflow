# Ordinary UserForm workflow fixture

Artificial project authored for xlflow's MIT-licensed tests. It uses the normal
default sidecar layout and canonical Designer source, without Excel, generated
metadata, a pair manifest or hash assertions. The ComboBox property and constant
are existing portable metadata positives. Replace `fmShowDropButtonWhenAlways`
with `fmShowDropButtonAlways` for the original #1022 pair: the typo remains
incomplete, not a confirmed VB029, because form/external absence is unproven.

These tests do not establish VBE compilation or real-project FP/FN accuracy.
