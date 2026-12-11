import * as assert from "assert";
import { promises as fs } from "fs";
import * as path from "path";
import * as vscode from "vscode";
import { ModulesTreeProvider, moduleGroups } from "../../src/sidebar";
import { XlflowProjectStateService } from "../../src/projectState";
import { createChannels } from "../../src/logging";
import { CdpClient, getCdpTargets } from "./designerNativeMouse";

const library = `Attribute VB_Name = "ModTools"
Option Explicit
Public Const PUBLIC_VALUE As Long = 7
Private Const SECRET_VALUE As Long = 8
Public Enum PublicMode
    ModeOne = 1
    ModeTwo = 2
End Enum
Public Type PublicRecord
    Value As Long
End Type
Public Sub RunTask()
End Sub
Public Function GetValue() As Long
End Function
Const IMPLICIT_SECRET As Long = 9
Public Const Label As String = "日本", Other As Long = 2
`;

export function runModuleDeclarationAssertions(): void {
  const folder = { uri: vscode.Uri.file(path.resolve("completion-tree")), name: "test", index: 0 };
  const module = moduleGroups(folder, {
    inspect: {
      files: [
        {
          path: "ModTools.bas",
          moduleName: "ModTools",
          moduleKind: "standard",
          symbols: [
            { name: "VALUE", kind: "const", startLine: 2, startColumn: 14 },
            { name: "Mode", kind: "enum", startLine: 3 },
            { name: "One", kind: "enum_member", parent: "Mode", startLine: 4, startColumn: 5 },
            { name: "Record", kind: "type", startLine: 6 },
            { name: "Run", kind: "sub", startLine: 9 },
          ],
        },
      ],
    },
  })[0].children[0];
  assert.deepStrictEqual(
    module.children.map((node) => node.name),
    ["VALUE", "Mode", "Record", "Run"],
  );
  const enumeration = module.children[1];
  assert.strictEqual(enumeration.kind, "declaration");
  if (enumeration.kind === "declaration")
    assert.deepStrictEqual(
      enumeration.children.map((node) => node.name),
      ["One"],
    );
}

export async function run(): Promise<void> {
  runModuleDeclarationAssertions();
  assert.ok(process.env.XLFLOW_VSCODE_DEBUG_PATH, "set a freshly built xlflow binary");
  const folder = vscode.workspace.workspaceFolders?.[0];
  assert.ok(folder);
  const root = vscode.Uri.joinPath(folder.uri, "src", "modules");
  await vscode.workspace.fs.createDirectory(root);
  const libURI = vscode.Uri.joinPath(root, "ModTools.bas");
  const uri = vscode.Uri.joinPath(root, "Consumer.bas");
  await vscode.workspace.fs.writeFile(libURI, Buffer.from(library));
  await vscode.workspace.fs.writeFile(
    uri,
    Buffer.from("Option Explicit\nSub Probe()\n    \nEnd Sub\n"),
  );
  const extension =
    vscode.extensions.getExtension("harumiweb.xlflow-vscode") ??
    vscode.extensions.getExtension("ed2c27e6-6563-6407-a650-31eef08e0f25.xlflow-vscode");
  assert.ok(extension);
  await extension.activate();
  // Activation may precede fixture creation when this extension auto-starts.
  // Restart after writing the files so initial discovery sees both modules.
  await vscode.commands.executeCommand("xlflow.restartLanguageServer");
  const document = await vscode.workspace.openTextDocument(uri);
  assert.strictEqual(document.languageId, "vba");
  const editor = await vscode.window.showTextDocument(document);
  const evidence: unknown[] = [];
  async function line(text: string): Promise<void> {
    assert.ok(await editor.edit((edit) => edit.replace(document.lineAt(2).range, "    " + text)));
    const position = document.lineAt(2).range.end;
    editor.selection = new vscode.Selection(position, position);
    await vscode.commands.executeCommand("hideSuggestWidget");
  }
  async function completion(name: string, want: string[], absent: string[] = []): Promise<void> {
    let result: vscode.CompletionList | undefined;
    await waitFor(async () => {
      result = await vscode.commands.executeCommand<vscode.CompletionList>(
        "vscode.executeCompletionItemProvider",
        uri,
        editor.selection.active,
      );
      return (
        want.every((label) => result?.items.some((item) => completionLabel(item) === label)) &&
        (result?.items.length ?? 0) > 0
      );
    }, name);
    const labels = result!.items.map(completionLabel);
    for (const label of absent) assert.ok(!labels.includes(label), `${name}: unexpected ${label}`);
    evidence.push({ surface: "Extension Host provider", case: name, labels });
    console.log(`[completion] ${name}: ${labels.join(", ")}`);
  }
  try {
    await line("Mo");
    await completion("generic prefix", ["ModTools"]);
    for (const ch of "dTools") {
      await vscode.commands.executeCommand("default:type", { text: ch });
      await completion(`typing ${document.lineAt(2).text.trim()}`, ["ModTools"]);
    }
    await vscode.commands.executeCommand("default:type", { text: "." });
    await completion(
      "module dot",
      ["PUBLIC_VALUE", "PublicMode", "ModeOne", "RunTask"],
      ["PublicRecord", "SECRET_VALUE"],
    );
    await vscode.commands.executeCommand("deleteLeft");
    await completion("dot backspace", ["ModTools"]);
    for (const [text, want, absent] of [
      ["Call Mo", ["ModTools"], []],
      ["x = Mo", ["ModTools"], []],
      ["x = PublicM", ["PublicMode"], []],
      [
        "x = ModTools.",
        ["PUBLIC_VALUE", "ModeOne", "GetValue"],
        ["RunTask", "PublicRecord", "SECRET_VALUE", "IMPLICIT_SECRET"],
      ],
      ["Call ModTools.", ["RunTask", "GetValue"], ["PUBLIC_VALUE", "PublicMode"]],
      ["Dim rec As ModTools.", ["PublicRecord"], ["PublicMode", "RunTask"]],
      ["x = PublicMode.", ["ModeOne", "ModeTwo"], []],
      ["x = ModTools.PublicMode.", ["ModeOne", "ModeTwo"], []],
      ["Application.", ["Workbooks"], []],
    ] as const) {
      await line(text);
      await completion(text, [...want], [...absent]);
    }
    // Check a rendered automatic suggestion widget separately from the
    // executeCompletionItemProvider protocol/provider assertions above.
    const port = Number(process.env.XLFLOW_VSCODE_TEST_CDP_PORT);
    const targets = await getCdpTargets(port);
    let workbench: CdpClient | undefined;
    for (const target of targets) {
      if (target.type !== "page" || !target.webSocketDebuggerUrl) continue;
      const client = await CdpClient.connect(target.webSocketDebuggerUrl);
      const result = await client.send<{ result?: { value?: boolean } }>("Runtime.evaluate", {
        expression: "!!document.querySelector('.monaco-workbench')",
        returnByValue: true,
      });
      if (result.result?.value) {
        workbench = client;
        break;
      }
      client.close();
    }
    assert.ok(workbench, "the VS Code workbench CDP target should exist");
    try {
      await line("");
      await vscode.commands.executeCommand("default:type", { text: "M" });
      await vscode.commands.executeCommand("default:type", { text: "o" });
      let widget = "";
      await waitFor(async () => {
        const result = await workbench!.send<{ result?: { value?: string } }>("Runtime.evaluate", {
          expression:
            "Array.from(document.querySelectorAll('.suggest-widget.visible .monaco-list-row .label-name')).map(e => e.textContent).join('|')",
          returnByValue: true,
        });
        widget = result.result?.value ?? "";
        return widget.includes("ModTools");
      }, "automatic widget contains ModTools");
      evidence.push({
        surface: "rendered automatic suggestion widget",
        prefix: "Mo",
        text: widget,
      });
      console.log("[completion] rendered automatic widget contains ModTools after typing Mo");
      const directory = process.env.XLFLOW_COMPLETION_EVIDENCE_DIR;
      async function screenshot(name: string): Promise<void> {
        if (!directory) return;
        await fs.mkdir(directory, { recursive: true });
        const result = await workbench!.send<{ data: string }>("Page.captureScreenshot", {
          format: "png",
        });
        await fs.writeFile(path.join(directory, name), Buffer.from(result.data, "base64"));
      }
      await screenshot("automatic-suggestions.png");
      await vscode.commands.executeCommand("hideSuggestWidget");
      await vscode.commands.executeCommand("xlflow.refreshModules");
      await vscode.commands.executeCommand("xlflow.modules.focus");
      async function clickTreeLabel(name: string, twistie: boolean): Promise<void> {
        let point: { x: number; y: number } | undefined;
        await waitFor(async () => {
          const result = await workbench!.send<{ result?: { value?: { x: number; y: number } } }>(
            "Runtime.evaluate",
            {
              expression: `(() => {
              const row = Array.from(document.querySelectorAll('.monaco-list-row')).find(row => row.getBoundingClientRect().height > 0 && row.querySelector('.label-name')?.textContent === ${JSON.stringify(name)});
              const target = row?.querySelector(${JSON.stringify(twistie ? ".monaco-tl-twistie" : ".label-name")});
              if (!target) return;
              const rect = target.getBoundingClientRect();
              return {x: rect.x + rect.width / 2, y: rect.y + rect.height / 2};
            })()`,
              returnByValue: true,
            },
          );
          point = result.result?.value;
          return point !== undefined;
        }, `rendered Modules row ${name}`);
        await workbench!.send("Input.dispatchMouseEvent", {
          type: "mousePressed",
          ...point,
          button: "left",
          clickCount: 1,
        });
        await workbench!.send("Input.dispatchMouseEvent", {
          type: "mouseReleased",
          ...point,
          button: "left",
          clickCount: 1,
        });
      }
      await clickTreeLabel("ModTools", true);
      await clickTreeLabel("PublicMode", true);
      await clickTreeLabel("ModeOne", false);
      await waitFor(
        async () =>
          vscode.window.activeTextEditor?.document.uri.toString() === libURI.toString() &&
          vscode.window.activeTextEditor.selection.active.line === 5,
        "native tree click navigates to Enum member",
      );
      assert.strictEqual(vscode.window.activeTextEditor?.selection.active.character, 4);
      await screenshot("modules-enum-navigation.png");
      evidence.push({
        surface: "rendered Modules tree native click",
        path: "ModTools/PublicMode/ModeOne",
        line: 6,
        column: 5,
      });
      console.log("[completion] rendered Modules tree native click navigated to ModeOne");
    } finally {
      workbench.close();
    }

    const state = new XlflowProjectStateService();
    const channels = createChannels();
    try {
      await state.refresh();
      const provider = new ModulesTreeProvider(state, channels);
      await provider.refresh();
      const groups = provider.getChildren();
      const modules = groups.flatMap((group) => provider.getChildren(group));
      const module = modules.find((node) => node.kind === "module" && node.name === "ModTools");
      assert.ok(module);
      const children = provider.getChildren(module);
      for (const name of ["PUBLIC_VALUE", "PublicMode", "PublicRecord", "Other"]) {
        const declaration = children.find(
          (node) => node.kind === "declaration" && node.name === name,
        );
        assert.ok(declaration && declaration.kind === "declaration");
        const item = await provider.getTreeItem(declaration);
        assert.strictEqual(item.contextValue, "xlflow.declaration");
        assert.strictEqual(item.command?.command, "vscode.open");
        await vscode.commands.executeCommand(item.command!.command, ...item.command!.arguments!);
        assert.strictEqual(
          vscode.window.activeTextEditor?.document.uri.toString(),
          libURI.toString(),
        );
        assert.strictEqual(
          vscode.window.activeTextEditor?.selection.active.line,
          declaration.line - 1,
        );
        assert.strictEqual(
          vscode.window.activeTextEditor?.selection.active.character,
          name === "Other"
            ? vscode.window
                .activeTextEditor!.document.lineAt(declaration.line - 1)
                .text.indexOf("Other")
            : declaration.column - 1,
        );
        evidence.push({
          surface: "declaration navigation",
          name,
          cliByteColumn: declaration.column,
          editorLine: vscode.window.activeTextEditor!.selection.active.line,
          editorCharacter: vscode.window.activeTextEditor!.selection.active.character,
        });
        if (name === "PublicMode") {
          const members = provider.getChildren(declaration);
          assert.deepStrictEqual(
            members.map((node) => (node.kind === "declaration" ? node.name : "")),
            ["ModeOne", "ModeTwo"],
          );
          const member = members[0];
          const item = await provider.getTreeItem(member);
          await vscode.commands.executeCommand(item.command!.command, ...item.command!.arguments!);
          assert.strictEqual(vscode.window.activeTextEditor?.selection.active.line, 5);
          assert.strictEqual(vscode.window.activeTextEditor?.selection.active.character, 4);
        }
      }
      assert.ok(
        !children.some(
          (node) =>
            node.kind === "declaration" && ["SECRET_VALUE", "IMPLICIT_SECRET"].includes(node.name),
        ),
      );
      evidence.push({
        surface: "Extension Host tree provider and navigation",
        declarations: ["PUBLIC_VALUE", "PublicMode", "PublicRecord"],
        enumMembers: ["ModeOne", "ModeTwo"],
        runTestContext: false,
      });
      console.log(
        "[completion] real inspect tree declarations, Enum children and editor navigation passed",
      );
    } finally {
      state.dispose();
      channels.output.dispose();
      channels.trace.dispose();
    }
  } finally {
    const directory = process.env.XLFLOW_COMPLETION_EVIDENCE_DIR;
    if (directory) {
      await fs.mkdir(directory, { recursive: true });
      await fs.writeFile(
        path.join(directory, "extension-host.json"),
        JSON.stringify(evidence, null, 2),
      );
      try {
        const log = await fs.readFile(path.join(folder.uri.fsPath, ".xlflow", "lsp.log"), "utf8");
        await fs.writeFile(path.join(directory, "extension-host-lsp.log"), log);
        console.log("[completion] LSP log tail:", log.slice(-1500));
      } catch (error) {
        console.log("[completion] LSP log unavailable:", String(error));
      }
    }
    await vscode.commands.executeCommand("workbench.action.revertAndCloseActiveEditor");
  }
}

function completionLabel(item: vscode.CompletionItem): string {
  return typeof item.label === "string" ? item.label : item.label.label;
}

async function waitFor(check: () => Promise<boolean>, name: string): Promise<void> {
  const deadline = Date.now() + 30_000;
  while (Date.now() < deadline) {
    if (await check()) return;
    await new Promise((resolve) => setTimeout(resolve, 100));
  }
  throw new Error(`Timed out: ${name}`);
}
