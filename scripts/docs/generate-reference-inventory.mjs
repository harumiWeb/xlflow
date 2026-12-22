import fs from "node:fs";
import path from "node:path";

const repo = path.resolve(".");
const check = process.argv.includes("--check");
const registryPath = path.join(repo, "internal/staticanalysis/rules/registry.json");

if (!fs.existsSync(registryPath)) {
  console.error(
    "canonical diagnostic registry is missing: internal/staticanalysis/rules/registry.json",
  );
  process.exit(1);
}

const registryDocument = JSON.parse(fs.readFileSync(registryPath, "utf8"));
if (
  typeof registryDocument !== "object" ||
  registryDocument === null ||
  Array.isArray(registryDocument) ||
  registryDocument.schema_version !== 2 ||
  !Array.isArray(registryDocument.items)
) {
  throw new Error("diagnostic registry must use schema_version 2 with an items array");
}
const registryRules = registryDocument.items;

const requiredRuleFields = [
  "id",
  "title",
  "description",
  "family",
  "category",
  "evidence_class",
  "compile_equivalent",
  "default_severity",
  "supported_severities",
  "surfaces",
  "default_enabled",
  "scope",
  "realtime",
  "precision",
  "fix_available",
  "documentation_url",
  "configurable",
  "configuration_key",
  "inline_suppressible",
  "preflight_blocking",
];
const booleanRuleFields = new Set([
  "default_enabled",
  "compile_equivalent",
  "realtime",
  "fix_available",
  "configurable",
  "inline_suppressible",
  "preflight_blocking",
]);
const arrayRuleFields = new Set(["supported_severities", "surfaces"]);
for (const [index, rule] of registryRules.entries()) {
  if (typeof rule !== "object" || rule === null || Array.isArray(rule)) {
    throw new Error(`diagnostic registry item ${index} must be an object`);
  }
  const missing = requiredRuleFields.filter((field) => !(field in rule));
  if (missing.length > 0) {
    throw new Error(`diagnostic ${rule.id ?? "<unknown>"} is missing: ${missing.join(", ")}`);
  }
  for (const field of requiredRuleFields) {
    const expected = booleanRuleFields.has(field) ? "boolean" : "string";
    const validType = arrayRuleFields.has(field)
      ? Array.isArray(rule[field]) && rule[field].every((value) => typeof value === "string")
      : typeof rule[field] === expected;
    if (!validType) {
      const diagnostic = typeof rule.id === "string" ? rule.id : `<item ${index}>`;
      throw new Error(`diagnostic ${diagnostic} has invalid ${field}: expected ${expected}`);
    }
  }
}
const rules = registryRules.map((rule) => ({ ...rule })).sort((a, b) => a.id.localeCompare(b.id));
const duplicateIDs = rules
  .filter((rule, index) => index > 0 && rule.id === rules[index - 1].id)
  .map((rule) => rule.id);
if (duplicateIDs.length > 0) {
  throw new Error(`diagnostic registry contains duplicate IDs: ${duplicateIDs.join(", ")}`);
}

const sourceFiles = [];
function walk(dir) {
  if (path.resolve(dir) === path.resolve(repo, "internal/staticanalysis/rules")) return;
  for (const entry of fs.readdirSync(dir, { withFileTypes: true })) {
    if (entry.name === "vendor" || entry.name === ".git") continue;
    const full = path.join(dir, entry.name);
    if (entry.isDirectory()) walk(full);
    else if (entry.name.endsWith(".go")) sourceFiles.push(full);
  }
}
walk(path.join(repo, "internal"));

const source = sourceFiles.map((file) => fs.readFileSync(file, "utf8")).join("\n");
// Some structured metadata keys and developer-only telemetry counters use the
// same snake_case shape as error-code literals but are not user-facing errors
// and do not belong in this inventory.
const excludedErrorInventoryLiterals = new Set([
  "references_raw", // Saved-reference review metadata, not error codes.
  "registration_name",
  "semantic_toml",
  "unknown_reasons",
  "external_value_references", // Analysis capability values, not warning codes.
  "implicit_value_references",
  "global_namespace", // TypeLib metadata fields.
  "legacy_getter_delta", // Catalog provenance field in a developer test, not an emitted error.
  "source_error",
  "references_complete", // Configuration key.
  "predeclared_instance", // Symbol kind.
  "value_name_guards", // TypeLib metadata field, not a user-facing error.
  "reference_capture", // Capture result metadata, not user-facing errors.
  "reference_inventory_path",
  "reference_inventory", // Manifest field, not an error.
  "reference_inventory_sha256", // Capture receipt digest field.
  "source_unavailable", // Reference inventory availability flag.
  "type_db_generation_changed", // Clean sentinel text; public envelope uses type_db_clean_failed.
  "type_db_directory", // Coordination resource scope, not an error code.
  "output_digest_invalid", // TypeDB freshness reason, not an operation error code.
  "output_unreadable", // TypeDB freshness reason, not an operation error code.
  "analysis_outcome", // Standalone analyze JSON field and outcome value.
  "blocking_findings",
  "control_tip_text", // UserForm inspection metadata wire key, not an error.
  "userform_topology",
  "binding_status",
  "counter_snapshot",
  "rule_codes",
  "binding_note",
  "new_text", // Diagnostic-fix output metadata, not errors.
  "source_sha256",
  "source_lock_sha256", // Portable catalog provenance fields, not error codes.
  "generator_sha256",
  "shared_generator_sha256", // Tier 2 producer provenance, not an error code.
  "retained_constants",
  "result_sha256",
  "changed_file_count", // Multi-file diagnostic-fix summary, not errors.
  "edit_count",
  "not_applied", // Source-edit batch state and recovery metadata, not errors.
  "recovery_path",
  "dependency_edges_updated",
  "dependency_nodes_updated",
  "allowed_occurrence_evidence",
  "reviewed_count",
  "license_file",
  "regression_exception",
  "role_data_table",
  "role_data_row",
  "role_immutable",
  "role_list",
  "third_party",
  "background_permit_waits",
  "canonical_resolver_builds",
  "fast_diagnostic_runs",
  "full_diagnostic_runs",
  "full_resolver_views",
  "interactive_permit_waits",
  "procedure_fingerprint_builds",
  "procedure_fingerprint_reuses",
  "procedure_resolver_views",
  "procedures_revisited",
  "project_cache_hits",
  "project_cache_misses",
  "project_cache_rebuilds",
  "project_cache_reused_entries",
  "project_dependency_invalidations",
  "project_snapshot_builds",
  "resolution_materializations",
  "resolution_overlay_builds",
  "resolution_resolver_builds",
  "resolution_view_builds",
  "workspace_declaration_builds",
  "workspace_files_discovered",
  "workspace_semantic_builds",
]);
const includedTelemetryInventoryLiterals = new Set([
  "http_dataflow_cfg_walks",
  "http_dataflow_kernel_runs",
]);
const errors = [
  ...new Set([...source.matchAll(/"([a-z][a-z0-9]*(?:_[a-z0-9]+)+)"/g)].map((m) => m[1])),
]
  .filter(
    (code) =>
      code.length < 80 &&
      !code.startsWith("go_") &&
      (!code.startsWith("http_") || includedTelemetryInventoryLiterals.has(code)) &&
      code !== "default_enabled" &&
      code !== "default_severity" &&
      !excludedErrorInventoryLiterals.has(code),
  )
  .sort();

const markdown = (value) =>
  String(value ?? "")
    .replaceAll("|", "\\|")
    .replaceAll("\n", " ");
const yesNo = (value) => (value ? "yes" : "no");
const setting = (rule) =>
  rule.configurable ? `\`${markdown(rule.configuration_key)}\`` : "not configurable";
const formatTable = (rows) => {
  const widths = rows[0].map((_, column) => Math.max(...rows.map((row) => row[column].length)));
  const formatRow = (row) =>
    `| ${row.map((cell, column) => cell.padEnd(widths[column])).join(" | ")} |`;
  return [
    formatRow(rows[0]),
    formatRow(widths.map((width) => "-".repeat(width))),
    ...rows.slice(1).map(formatRow),
  ].join("\n");
};

const summaryRows = formatTable([
  ["ID", "Family", "Severity", "Scope", "Default", "Title"],
  ...rules.map((rule) => [
    `[\`${rule.id}\`](#${rule.id.toLowerCase()})`,
    markdown(rule.family),
    markdown(rule.default_severity),
    markdown(rule.scope),
    yesNo(rule.default_enabled),
    markdown(rule.title),
  ]),
]);
const details = rules
  .map((rule) => {
    const properties = formatTable([
      ["Property", "Value"],
      ["Family", `\`${markdown(rule.family)}\``],
      ["Category", `\`${markdown(rule.category)}\``],
      ["Evidence class", `\`${markdown(rule.evidence_class)}\``],
      ["Compile-equivalent", yesNo(rule.compile_equivalent)],
      ["Default severity", `\`${markdown(rule.default_severity)}\``],
      [
        "Supported severities",
        rule.supported_severities.map((value) => `\`${markdown(value)}\``).join(", "),
      ],
      ["Surfaces", rule.surfaces.map((value) => `\`${markdown(value)}\``).join(", ")],
      ["Scope", `\`${markdown(rule.scope)}\``],
      ["Precision", `\`${markdown(rule.precision)}\``],
      ["Enabled by default", yesNo(rule.default_enabled)],
      ["Configuration", setting(rule)],
      ["Inline suppression", yesNo(rule.inline_suppressible)],
      ["Blocks source preflight", yesNo(rule.preflight_blocking)],
      ["Real-time editor diagnostic", yesNo(rule.realtime)],
      ["Fix available", yesNo(rule.fix_available)],
    ]);
    return `## ${rule.id}

**${markdown(rule.title)}.** ${markdown(rule.description)}

${properties}
`;
  })
  .join("\n");

const diagnosticPage = `# Static-analysis diagnostic catalog

Generated from the canonical rule registry at \`internal/staticanalysis/rules/registry.json\`. Run \`pnpm docs:generate-reference\` after changing rule metadata. Do not edit this page by hand.

Use [\`xlflow rules\`](../commands/rules) to inspect the same metadata from an installed xlflow binary. \`VBA000\` is a synthetic analysis-failure diagnostic and is intentionally outside the registry; UserForm \`FRM...\` and \`UFY...\` diagnostics are outside this catalog.

\`Blocks source preflight\` describes the registry default. A project may list a blocking diagnostic in \`[preflight].allowed_diagnostics\` to let workbook automation proceed without disabling the diagnostic or changing its severity; applied waivers are reported as command warnings.

${summaryRows}

${details}`;
const errorPage = `# Error-code inventory

Generated from structured error-code literals in \`internal/\`. Descriptions and recovery guidance remain curated in [Error Codes](./error-codes) and [Troubleshooting](../help/troubleshooting).

${errors.map((code) => `- \`${code}\``).join("\n")}
`;

const outputs = new Map([
  [path.join(repo, "vitepress/reference/diagnostics.md"), diagnosticPage],
  [path.join(repo, "vitepress/reference/error-code-inventory.md"), errorPage],
]);
let failed = false;
for (const [file, content] of outputs) {
  if (check) {
    if (!fs.existsSync(file) || fs.readFileSync(file, "utf8") !== content) {
      console.error(`generated reference is stale: ${path.relative(repo, file)}`);
      failed = true;
    }
  } else {
    fs.writeFileSync(file, content);
  }
}
if (failed) process.exitCode = 1;
