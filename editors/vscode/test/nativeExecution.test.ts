import * as assert from "node:assert/strict";
import {
  legacyRequiresExcel,
  parseExecutionSupport,
  requiresExcelExecution,
} from "../src/nativeExecution";
import type { XlflowCapabilityOperation } from "../src/capabilities";

assert.equal(parseExecutionSupport(undefined), undefined);
assert.equal(parseExecutionSupport({ execution: {} }), undefined);
assert.equal(parseExecutionSupport({ execution: { native_excel_available: false } }), false);
assert.equal(parseExecutionSupport({ execution: { native_excel_available: true } }), true);
assert.equal(
  parseExecutionSupport({
    execution: {
      native_excel_available: false,
      windows_delegation_supported: true,
      wsl_requested: false,
    },
  }),
  false,
);
assert.equal(
  parseExecutionSupport({
    execution: {
      native_excel_available: false,
      windows_delegation_supported: true,
      wsl_requested: true,
    },
  }),
  true,
);
const push = {
  commandID: "push",
  capability: {
    requires_excel: true,
    default_backend: "file",
    cli_paths: ["push"],
    resource_scope: "workbook",
    operation_kind: "mutate",
    parallel_safe: false,
    retryable_when_busy: true,
    default_wait_policy: "fail",
    recovery_behavior: "block",
    backends: { file: { requires_excel: false }, excel: { requires_excel: true } },
  },
} as XlflowCapabilityOperation;
assert.equal(requiresExcelExecution(push, ["push"]), false);
assert.equal(
  requiresExcelExecution(push, ["push", "--backend", "file", "--backend= EXCEL "]),
  true,
);
assert.equal(requiresExcelExecution(push, ["push", "--session=true"]), true);
assert.equal(requiresExcelExecution(push, ["push", "--session", "--session=false"]), false);
assert.equal(requiresExcelExecution(push, ["push", "--", "--session"]), false);
assert.equal(legacyRequiresExcel(["--json", "run", "Main.Run"]), true);
assert.equal(legacyRequiresExcel(["new"]), true);
assert.equal(legacyRequiresExcel(["init", "Book.xlsm"]), true);
assert.equal(legacyRequiresExcel(["form", "build", "Entry.yaml"]), true);
assert.equal(legacyRequiresExcel(["form", "new", "Entry"]), false);
assert.equal(legacyRequiresExcel(["test", "list"]), false);
assert.equal(legacyRequiresExcel(["lint", "test"]), false);
assert.equal(legacyRequiresExcel(["pull"]), true);
assert.equal(legacyRequiresExcel(["push"]), true);
assert.equal(legacyRequiresExcel(["pull", "--backend", "file"]), false);
assert.equal(legacyRequiresExcel(["module", "install", "--push"]), true);
assert.equal(legacyRequiresExcel(["module", "install"]), false);
assert.equal(legacyRequiresExcel(["inspect", "form", "EntryForm"]), true);
assert.equal(legacyRequiresExcel(["list", "forms"]), true);
assert.equal(legacyRequiresExcel(["build", "--dry-run"]), false);
console.log("native execution capability checks passed");
