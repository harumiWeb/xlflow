import type { XlflowConfig } from "./config";

export function lspPolicyArgs(config: Pick<XlflowConfig, "lspPortableOnly">): string[] {
  return config.lspPortableOnly ? ["--portable-only"] : [];
}

export function lspCheckArgs(config: Pick<XlflowConfig, "lspPortableOnly">): string[] {
  return ["lsp", "--check", ...lspPolicyArgs(config)];
}

export const portableLspFailure =
  "Portable-only LSP startup failed. Update xlflow if --portable-only is unsupported; the extension will not retry without this protection.";
