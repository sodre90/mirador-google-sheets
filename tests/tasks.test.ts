import { afterEach, describe, expect, test } from "bun:test";
import { writeFileSync } from "node:fs";
import { join } from "node:path";
import type { AppAuthor, AppTaskContext } from "../mirador/api.ts";
import { pull, push, signInTask } from "../host/tasks.ts";
import { newDocument, type GoogleSheet } from "../shared/document.ts";
import { applyOperation } from "../shared/operations.ts";
import { fakeGcloud, fakeSheets, type FakeSheets } from "./fake-sheets.ts";
import { sampleGoogleResponse } from "./sheet.test.ts";

const agent: AppAuthor = { kind: "agent", conversationId: "c1", turnSeq: 1 };
const you: AppAuthor = { kind: "you" };

let activeFake: FakeSheets | null = null;
const origEnv = {
  api: process.env.GOOGLE_SHEETS_API_URL,
  gcloud: process.env.GOOGLE_SHEETS_GCLOUD,
};

afterEach(() => {
  activeFake?.stop();
  activeFake = null;
  if (origEnv.api === undefined) delete process.env.GOOGLE_SHEETS_API_URL;
  else process.env.GOOGLE_SHEETS_API_URL = origEnv.api;
  if (origEnv.gcloud === undefined) delete process.env.GOOGLE_SHEETS_GCLOUD;
  else process.env.GOOGLE_SHEETS_GCLOUD = origEnv.gcloud;
});

function runContext(initial: GoogleSheet, author: AppAuthor): { ctx: AppTaskContext<GoogleSheet>; getDoc(): GoogleSheet } {
  let current = initial;
  let seq = 1;
  const ctx: AppTaskContext<GoogleSheet> = {
    get document() {
      return current;
    },
    file: (p) => p,
    documentFolder: "/tmp",
    workspaceFolder: "/tmp",
    pluginFolder: "/tmp",
    author,
    async apply(op) {
      const res = applyOperation(current, op, author);
      current = res.document;
      return { seq: seq++, author, summary: res.summary, touched: res.touched ?? [], at: Date.now() };
    },
    progress() {},
    signal: new AbortController().signal,
  };
  return { ctx, getDoc: () => current };
}

describe("host tasks (pull, push, sign-in)", () => {
  test("pull tries accounts until one can read and skips expired tokens", async () => {
    const gc = fakeGcloud(["expired@example.com", "denied@example.com", "ana@example.com"]);
    writeFileSync(join(gc.folder, "expired"), "expired@example.com\n");
    activeFake = fakeSheets(sampleGoogleResponse(), ["ana@example.com"]);
    process.env.GOOGLE_SHEETS_API_URL = activeFake.url;
    process.env.GOOGLE_SHEETS_GCLOUD = gc.program;

    let doc = newDocument();
    doc = applyOperation(doc, { op: "link", url: "https://docs.google.com/spreadsheets/d/1testSpreadsheetIdForMiradorSheets/edit" }, agent).document;
    const { ctx, getDoc } = runContext(doc, agent);
    const summary = await pull.run(ctx);
    expect(summary).toContain("Q4 Budget");
    expect(summary).toContain("ana@example.com");
    expect(getDoc().snapshot?.account).toBe("ana@example.com");
    expect(getDoc().snapshot?.cells["B4"]?.formatted).toBe("$30.75");
  });

  test("push rejects agent, sends safe changes, and keeps conflicted ones pending", async () => {
    const gc = fakeGcloud(["ana@example.com"]);
    const resp = sampleGoogleResponse();
    activeFake = fakeSheets(resp, ["ana@example.com"]);
    process.env.GOOGLE_SHEETS_API_URL = activeFake.url;
    process.env.GOOGLE_SHEETS_GCLOUD = gc.program;

    let doc = newDocument();
    doc = applyOperation(doc, { op: "link", url: "https://docs.google.com/spreadsheets/d/1testSpreadsheetIdForMiradorSheets/edit" }, agent).document;
    const pulled = runContext(doc, agent);
    await pull.run(pulled.ctx);
    doc = pulled.getDoc();

    // Propose two changes and approve both.
    doc = applyOperation(doc, { op: "set", cell: "B2", value: 99 }, agent).document;
    doc = applyOperation(doc, { op: "set", cell: "B3", value: 55 }, agent).document;
    doc = applyOperation(doc, { op: "approveAll" }, you).document;

    // Agent cannot push!
    await expect(push.run(runContext(doc, agent).ctx)).rejects.toThrow(/Only the user/);

    // Collaborator edits B2 on the server before user clicks Send.
    const edited = structuredClone(resp);
    edited.sheets![0]!.data![0]!.rowData![1]!.values![1]!.userEnteredValue = { numberValue: 12 };
    edited.sheets![0]!.data![0]!.rowData![1]!.values![1]!.formattedValue = "$12.00";
    activeFake.spreadsheet = edited;

    const pushed = runContext(doc, you);
    const summary = await push.run(pushed.ctx);
    expect(summary).toContain("Sent 1 change");
    expect(summary).toContain("1 conflicted");
    expect(activeFake.batches).toHaveLength(1);
    expect(activeFake.batches[0]!.requests).toHaveLength(1);

    const after = pushed.getDoc();
    expect(after.changes).toHaveLength(1);
    expect(after.changes[0]!.id).toBe("c1");
    expect(after.changes[0]!.approved).toBe(false);
    expect(after.changes[0]!.problem).toContain("B2 changed in Google Sheets");
  });

  test("sign-in task runs gcloud auth login and reports signed-in account", async () => {
    const gc = fakeGcloud([]);
    writeFileSync(join(gc.folder, "next-sign-in"), "ana@example.com\n");
    process.env.GOOGLE_SHEETS_GCLOUD = gc.program;

    const { ctx } = runContext(newDocument(), you);
    const summary = await signInTask.run(ctx);
    expect(summary).toContain("ana@example.com");
  });
});
