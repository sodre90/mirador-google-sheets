import { afterEach, describe, expect, test } from "bun:test";
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import type { AppAuthor, AppTaskContext } from "../mirador/api.ts";
import { clearTaskCaches, pull, push, signInTask, switchTab, undoSend } from "../host/tasks.ts";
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
  clearTaskCaches();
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

  test("undo-send is owner-only, restores unchanged cells, and refuses when all cells changed", async () => {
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

    doc = applyOperation(doc, { op: "set", cell: "B2", value: 99 }, agent).document;
    doc = applyOperation(doc, { op: "approveAll" }, you).document;

    const pushed = runContext(doc, you);
    await push.run(pushed.ctx);
    doc = pushed.getDoc();
    expect(doc.lastSend).not.toBeNull();

    // Agent cannot undo.
    await expect(undoSend.run(runContext(doc, agent).ctx)).rejects.toThrow(/Only the user/);

    // Simulate collaborator changing B2 to 777 -> undo refuses without sending a batch!
    const changed = structuredClone(resp);
    changed.sheets![0]!.data![0]!.rowData![1]!.values![1]!.userEnteredValue = { numberValue: 777 };
    activeFake.spreadsheet = changed;
    await expect(undoSend.run(runContext(doc, you).ctx)).rejects.toThrow(/changed in Google Sheets/);
    expect(activeFake.batches).toHaveLength(1); // only the original push

    // Now sheet matches what we sent (99) -> undo succeeds and restores 10.5!
    const matching = structuredClone(resp);
    matching.sheets![0]!.data![0]!.rowData![1]!.values![1]!.userEnteredValue = { numberValue: 99 };
    activeFake.spreadsheet = matching;
    const undone = runContext(doc, you);
    const summary = await undoSend.run(undone.ctx);
    expect(summary).toContain("Undid the last send");
    expect(undone.getDoc().lastSend).toBeNull();
    expect(activeFake.batches).toHaveLength(2);
    expect(JSON.stringify(activeFake.batches[1]!.requests)).toContain('"numberValue":10.5');
  });

  test("switchTab reuses cached auth/metadata on first visit, hits snapshot cache on revisit, and refreshes on 401 or pull", async () => {
    const gc = fakeGcloud(["ana@example.com"]);
    const resp = sampleGoogleResponse();
    resp.sheets!.push({
      properties: { sheetId: 99, title: "Summary", gridProperties: { rowCount: 50, columnCount: 10 } },
      data: [
        {
          startRow: 0,
          startColumn: 0,
          rowData: [{ values: [{ userEnteredValue: { stringValue: "Q4 Summary" }, formattedValue: "Q4 Summary" }] }],
        },
      ],
    });
    activeFake = fakeSheets(resp, ["ana@example.com"]);
    process.env.GOOGLE_SHEETS_API_URL = activeFake.url;
    process.env.GOOGLE_SHEETS_GCLOUD = gc.program;

    const gcloudCalls = () =>
      readFileSync(join(gc.folder, "calls.log"), "utf8")
        .split("\n")
        .filter(Boolean);

    let doc = newDocument();
    doc = applyOperation(
      doc,
      { op: "link", url: "https://docs.google.com/spreadsheets/d/1testSpreadsheetIdForMiradorSheets/edit", range: "A1:Z100" },
      agent,
    ).document;
    const p1 = runContext(doc, agent);
    await pull.run(p1.ctx);
    doc = p1.getDoc();
    expect(doc.snapshot?.tab).toBe("Budget");
    const callsAfterPull = gcloudCalls().length;
    const reqsAfterPull = activeFake.requests.length;
    expect(reqsAfterPull).toBe(2); // metadata + grid

    // Switch to Summary for the first time: 0 gcloud spawns, 1 HTTP request (grid only, reusing cached metadata & token).
    doc = applyOperation(doc, { op: "window", tab: "Summary", range: "A1:J50" }, you).document;
    const s1 = runContext(doc, you);
    await switchTab.run(s1.ctx);
    doc = s1.getDoc();
    expect(doc.snapshot?.tab).toBe("Summary");
    expect(doc.snapshot?.cells["A1"]?.formatted).toBe("Q4 Summary");
    expect(gcloudCalls().length).toBe(callsAfterPull);
    expect(activeFake.requests.length).toBe(reqsAfterPull + 1);

    // Switch back to Budget: 0 gcloud spawns AND 0 HTTP requests (served from tab snapshot cache!).
    doc = applyOperation(doc, { op: "window", tab: "Budget", range: "A1:Z100" }, you).document;
    const s2 = runContext(doc, you);
    await switchTab.run(s2.ctx);
    doc = s2.getDoc();
    expect(doc.snapshot?.tab).toBe("Budget");
    expect(doc.snapshot?.cells["A2"]?.formatted).toBe("Apples");
    expect(gcloudCalls().length).toBe(callsAfterPull);
    expect(activeFake.requests.length).toBe(reqsAfterPull + 1);

    // Explicit pull (Read again) invalidates cached tabs and fetches fresh data.
    const edited = structuredClone(resp);
    edited.sheets![1]!.data![0]!.rowData![0]!.values![0]!.formattedValue = "Updated Summary";
    activeFake.spreadsheet = edited;
    const p2 = runContext(doc, you);
    await pull.run(p2.ctx);
    doc = p2.getDoc();

    // Switching to Summary after explicit pull must fetch the updated Summary (cache was cleared by pull),
    // and recovers automatically if the cached access token triggers HTTP 401.
    activeFake.expireNextToken = "token-for-ana@example.com";
    const callsBefore401 = gcloudCalls().length;
    doc = applyOperation(doc, { op: "window", tab: "Summary", range: "A1:J50" }, you).document;
    const s3 = runContext(doc, you);
    await switchTab.run(s3.ctx);
    doc = s3.getDoc();
    expect(doc.snapshot?.cells["A1"]?.formatted).toBe("Updated Summary");
    // Refreshing after 401 should spawn print-access-token once.
    expect(gcloudCalls().slice(callsBefore401)).toEqual(["auth print-access-token ana@example.com"]);
  });

  test("push invalidates tab snapshot cache for sent tabs", async () => {
    const gc = fakeGcloud(["ana@example.com"]);
    const resp = sampleGoogleResponse();
    activeFake = fakeSheets(resp, ["ana@example.com"]);
    process.env.GOOGLE_SHEETS_API_URL = activeFake.url;
    process.env.GOOGLE_SHEETS_GCLOUD = gc.program;

    let doc = newDocument();
    doc = applyOperation(
      doc,
      { op: "link", url: "https://docs.google.com/spreadsheets/d/1testSpreadsheetIdForMiradorSheets/edit", range: "A1:Z100" },
      agent,
    ).document;
    const p1 = runContext(doc, agent);
    await pull.run(p1.ctx);
    doc = p1.getDoc();

    doc = applyOperation(doc, { op: "set", cell: "B2", value: 99 }, agent).document;
    doc = applyOperation(doc, { op: "approveAll" }, you).document;

    // Simulate Google Sheets applying the update on the server.
    const pushed = runContext(doc, you);
    await push.run(pushed.ctx);
    expect(activeFake.batches).toHaveLength(1);
    const reqsAfterPush = activeFake.requests.length;

    // Verify follow-up read refreshed the cache and did not keep pre-push snapshot stale.
    const s = runContext(pushed.getDoc(), you);
    await switchTab.run(s.ctx);
    expect(activeFake.requests.length).toBe(reqsAfterPush);
  });
});
