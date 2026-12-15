# Native capability evidence

`capabilities-darwin-448.json` preserves the capability envelope from the arm64
archive's actual `capabilities --json` execution in native run
[49317916175](https://github.com/harumiWeb/xlflow/actions/runs/49317916175), job 151752878314. Source merge: `7f2350e3a947e7750936efb938bfcf23e948b5df`;
PR head: `448a19297a95fb4e23982d4165fc00b09eff1fb1`; binary SHA-256:
`187073a2c2462abb1a48263f51e832b829a99f31a665804833c4547edc92990f`.
The envelope is extracted from the retained `workflows.json` without changing
its fields; whitespace is normalized for readability.

This historical envelope deliberately retains the old malformed doctor
descriptor. It reproduces automatic local session refresh using real service
and session classes. The separate `portableSession.test.cjs --cli PATH` contract
uses the current executable's actual JSON and requires every command, including
doctor, to survive the same parser. Editor CI builds that executable from the
current revision and runs the contract; the normal editor suite also exercises
the preserved native envelope without requiring a separately installed CLI.
