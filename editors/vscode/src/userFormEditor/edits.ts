import * as vscode from "vscode";
import type { DesignerError, EditResult, SemanticOperation, SourceTextEdit } from "./protocol";

export interface EditClient {
  requestUserFormEdit(
    document: vscode.TextDocument,
    version: number,
    text: string,
    operations: SemanticOperation[],
  ): Promise<EditResult>;
}
// Shared across panels: no concurrent edit generation/application for one URI.
export class DocumentEditQueue {
  private pending = new Map<string, Promise<unknown>>();
  hasPending(uri: vscode.Uri): boolean {
    return this.pending.has(uri.toString());
  }
  async exclusive<T>(uri: vscode.Uri, action: () => Promise<T>): Promise<T> {
    const key = uri.toString();
    const previous = this.pending.get(key) ?? Promise.resolve();
    const job = previous.catch(() => {}).then(action);
    this.pending.set(key, job);
    try {
      return await job;
    } finally {
      if (this.pending.get(key) === job) this.pending.delete(key);
    }
  }
  async capture<T>(
    document: vscode.TextDocument,
    version: number,
    current: () => boolean,
    read: (text: string) => Promise<T>,
  ): Promise<{ value?: T; error?: DesignerError }> {
    const key = document.uri.toString();
    const previous = this.pending.get(key) ?? Promise.resolve();
    const job = previous
      .catch(() => {})
      .then(async () => {
        const text = document.getText();
        const stale = () =>
          !current() ||
          document.isClosed ||
          document.version !== version ||
          document.getText() !== text;
        const error: DesignerError = {
          code: "staleDocument",
          message: vscode.l10n.t("The document changed. Retry the operation on the updated form."),
        };
        if (stale()) return { error };
        try {
          const value = await read(text);
          return stale() ? { error } : { value };
        } catch (cause) {
          return { error: { code: "copyUnavailable", message: String(cause) } };
        }
      });
    this.pending.set(key, job);
    try {
      return await job;
    } finally {
      if (this.pending.get(key) === job) this.pending.delete(key);
    }
  }
  async run(
    document: vscode.TextDocument,
    version: number,
    operations: SemanticOperation[],
    client: EditClient,
    current: () => boolean,
    prepare?: () => Promise<DesignerError | undefined>,
    apply?: (edits: SourceTextEdit[], label: string) => Promise<void>,
  ): Promise<DesignerError | undefined> {
    const key = document.uri.toString();
    const previous = this.pending.get(key) ?? Promise.resolve();
    const job = previous
      .catch(() => {})
      .then(async () => {
        const text = document.getText();
        const stale = () =>
          !current() ||
          document.isClosed ||
          document.version !== version ||
          document.getText() !== text;
        if (stale())
          return {
            code: "staleDocument",
            message: vscode.l10n.t(
              "The document changed. Retry the operation on the updated form.",
            ),
          };
        try {
          if (prepare) {
            const error = await prepare();
            // Confirmation is part of the URI queue and cannot authorize an
            // edit against a document/connection changed while it was open.
            if (stale())
              return {
                code: "staleDocument",
                message: vscode.l10n.t(
                  "The document changed. Retry the operation on the updated form.",
                ),
              };
            if (error) return error;
          }
          const result = await client.requestUserFormEdit(document, version, text, operations);
          if (stale() || result.version !== version)
            return {
              code: "staleDocument",
              message: vscode.l10n.t(
                "The document changed. Retry the operation on the updated form.",
              ),
            };
          if (result.error) return result.error;
          const edits = result.edits;
          if (!Array.isArray(edits) || !validTextEdits(document, edits))
            return {
              code: "invalidResponse",
              message: vscode.l10n.t("The language server returned invalid edit ranges."),
            };
          if (!edits.length) return undefined;
          const edit = new vscode.WorkspaceEdit();
          const productivityLabels: Record<string, string> = {
            moveControls: vscode.l10n.t("Move controls"),
            alignControls: vscode.l10n.t("Align controls"),
            distributeControls: vscode.l10n.t("Distribute controls"),
            sameSizeControls: vscode.l10n.t("Make controls the same size"),
            removeControls: vscode.l10n.t("Delete controls"),
            pasteControls: vscode.l10n.t("Paste controls"),
            reorderControls: vscode.l10n.t("Reorder controls"),
            setTabOrder: vscode.l10n.t("Set tab order"),
          };
          const label =
            productivityLabels[operations[0].type] ??
            (operations[0].type === "addPage"
              ? vscode.l10n.t("Add Page")
              : operations[0].type === "removePage"
                ? vscode.l10n.t("Delete Page")
                : operations[0].type === "reorderPage"
                  ? vscode.l10n.t("Reorder Pages")
                  : ["addTab", "removeTab", "reorderTab", "setTabProperty"].includes(
                        operations[0].type,
                      )
                    ? vscode.l10n.t("Edit tabs")
                    : operations[0].type === "addControl"
                      ? vscode.l10n.t("Add control")
                      : operations[0].type === "removeControl"
                        ? vscode.l10n.t("Delete control")
                        : operations[0].type === "setParent"
                          ? vscode.l10n.t("Reparent control")
                          : operations.some(
                                (op) =>
                                  op.type === "setFormProperty" || op.type === "setControlProperty",
                              )
                            ? vscode.l10n.t("Edit UserForm property")
                            : operations.some((op) => op.type === "resizeControl")
                              ? vscode.l10n.t("Resize control")
                              : vscode.l10n.t("Move control"));
          if (apply) {
            await apply(edits, label);
            return undefined;
          }
          edit.set(
            document.uri,
            edits.map((e): [vscode.TextEdit, vscode.WorkspaceEditEntryMetadata] => [
              new vscode.TextEdit(
                new vscode.Range(
                  e.range.start.line,
                  e.range.start.character,
                  e.range.end.line,
                  e.range.end.character,
                ),
                e.newText,
              ),
              { label, needsConfirmation: false },
            ]),
          );
          if (!(await vscode.workspace.applyEdit(edit)))
            return {
              code: "editRejected",
              message: vscode.l10n.t("VS Code could not apply the UserForm edit."),
            };
          return undefined;
        } catch (error) {
          return { code: "editUnavailable", message: String(error) };
        }
      });
    this.pending.set(key, job);
    try {
      return await job;
    } finally {
      if (this.pending.get(key) === job) this.pending.delete(key);
    }
  }
}
function validTextEdits(document: vscode.TextDocument, edits: SourceTextEdit[]): boolean {
  let previousEnd = -1;
  for (const edit of edits) {
    if (!edit || typeof edit.newText !== "string" || !edit.range) return false;
    const validPosition = (position: { line: number; character: number }) =>
      position &&
      Number.isSafeInteger(position.line) &&
      Number.isSafeInteger(position.character) &&
      position.line >= 0 &&
      position.line < document.lineCount &&
      position.character >= 0 &&
      position.character <= document.lineAt(position.line).text.length;
    if (!validPosition(edit.range.start) || !validPosition(edit.range.end)) return false;
    const start = document.offsetAt(
      new vscode.Position(edit.range.start.line, edit.range.start.character),
    );
    const end = document.offsetAt(
      new vscode.Position(edit.range.end.line, edit.range.end.character),
    );
    const boundary = (offset: number) =>
      !(
        offset > 0 &&
        /[\uD800-\uDBFF]/.test(document.getText()[offset - 1]) &&
        /[\uDC00-\uDFFF]/.test(document.getText()[offset] ?? "")
      );
    if (start < previousEnd || end < start || !boundary(start) || !boundary(end)) return false;
    previousEnd = end;
  }
  return true;
}
