import { mkdirSync, symlinkSync, writeFileSync } from "node:fs";
import { createServer, type Server } from "node:http";
import type { AddressInfo } from "node:net";
import { join } from "node:path";
import { expect, test, type FrameLocator, type Page } from "@playwright/test";
import type { GoogleSpreadsheetResponse } from "../shared/convert.ts";
import { fakeGcloud } from "../tests/fake-sheets.ts";

test.skip(process.env.MIRADOR_SCREENSHOTS !== "1", "Screenshots are taken only with MIRADOR_SCREENSHOTS=1");
test.use({ viewport: { width: 1440, height: 900 }, deviceScaleFactor: 1, colorScheme: "light" });

const miradorDir = process.env.MIRADOR_DIR ?? join(import.meta.dirname, "..", "..", "visualized-claude-sessions");
const pluginDir = process.env.GOOGLE_SHEETS_PLUGIN_DIR ?? join(import.meta.dirname, "..");
const screenshotsDir = process.env.SCREENSHOTS_DIR ?? join(import.meta.dirname, "..", "screenshots");
const profileName = "sheets";
const account = "ana@example.com";
const sheetUrl = "https://docs.google.com/spreadsheets/d/1launchBudgetSpreadsheetIdForScreenshots/edit";

type Helpers = typeof import("../../visualized-claude-sessions/e2e/helpers.ts");
type TestHostModule = typeof import("../../visualized-claude-sessions/e2e/test-host.ts");
let mirador: Helpers;
let host: InstanceType<TestHostModule["TestHost"]>;
let googleServer: Server;

function budgetSpreadsheet(): GoogleSpreadsheetResponse {
  const headerFmt = {
    backgroundColorStyle: { rgbColor: { red: 0.11, green: 0.18, blue: 0.31 } },
    textFormat: { bold: true, foregroundColorStyle: { rgbColor: { red: 1, green: 1, blue: 1 } } },
    verticalAlignment: "MIDDLE",
  };
  const onTrackFmt = {
    backgroundColorStyle: { rgbColor: { red: 0.85, green: 0.94, blue: 0.86 } },
    textFormat: { bold: true, foregroundColorStyle: { rgbColor: { red: 0.08, green: 0.44, blue: 0.18 } } },
  };
  const atRiskFmt = {
    backgroundColorStyle: { rgbColor: { red: 0.99, green: 0.92, blue: 0.78 } },
    textFormat: { bold: true, foregroundColorStyle: { rgbColor: { red: 0.65, green: 0.34, blue: 0.02 } } },
  };
  const currencyFmt = { numberFormat: { type: "CURRENCY", pattern: "$#,##0" } };
  const totalFmt = {
    backgroundColorStyle: { rgbColor: { red: 0.94, green: 0.96, blue: 0.99 } },
    textFormat: { bold: true },
  };

  return {
    spreadsheetId: "1launchBudgetSpreadsheetIdForScreenshots",
    properties: { title: "Q4 Launch Budget", locale: "en_US" },
    sheets: [
      {
        properties: {
          sheetId: 42,
          title: "Budget",
          gridProperties: { rowCount: 14, columnCount: 6, frozenRowCount: 1 },
        },
        commentAnchors: [
          { anchorId: "a.cloud", range: { sheetId: 42, startRowIndex: 2, endRowIndex: 3, startColumnIndex: 3, endColumnIndex: 4 } },
          { anchorId: "a.launch", range: { sheetId: 42, startRowIndex: 4, endRowIndex: 5, startColumnIndex: 4, endColumnIndex: 5 } },
        ],
        data: [
          {
            startRow: 0,
            startColumn: 0,
            columnMetadata: [
              { pixelSize: 168 },
              { pixelSize: 78 },
              { pixelSize: 94 },
              { pixelSize: 108 },
              { pixelSize: 96 },
              { pixelSize: 215 },
            ],
            rowMetadata: [{ pixelSize: 32 }],
            rowData: [
              {
                values: [
                  { userEnteredValue: { stringValue: "Workstream" }, formattedValue: "Workstream", effectiveFormat: headerFmt },
                  { userEnteredValue: { stringValue: "Owner" }, formattedValue: "Owner", effectiveFormat: headerFmt },
                  { userEnteredValue: { stringValue: "Planned" }, formattedValue: "Planned", effectiveFormat: headerFmt },
                  { userEnteredValue: { stringValue: "Forecast" }, formattedValue: "Forecast", effectiveFormat: headerFmt },
                  { userEnteredValue: { stringValue: "Status" }, formattedValue: "Status", effectiveFormat: headerFmt },
                  { userEnteredValue: { stringValue: "Notes" }, formattedValue: "Notes", effectiveFormat: headerFmt },
                ],
              },
              {
                values: [
                  { userEnteredValue: { stringValue: "Design & brand refresh" }, formattedValue: "Design & brand refresh" },
                  { userEnteredValue: { stringValue: "Maya" }, formattedValue: "Maya" },
                  { userEnteredValue: { numberValue: 18000 }, formattedValue: "$18,000", userEnteredFormat: currencyFmt },
                  { userEnteredValue: { numberValue: 17500 }, formattedValue: "$17,500", userEnteredFormat: currencyFmt },
                  {
                    userEnteredValue: { stringValue: "On track" },
                    formattedValue: "On track",
                    effectiveFormat: onTrackFmt,
                    dataValidation: { condition: { type: "ONE_OF_LIST" } },
                  },
                  { userEnteredValue: { stringValue: "Agency sign-off complete" }, formattedValue: "Agency sign-off complete" },
                ],
              },
              {
                values: [
                  { userEnteredValue: { stringValue: "Cloud & load testing" }, formattedValue: "Cloud & load testing" },
                  { userEnteredValue: { stringValue: "Sam" }, formattedValue: "Sam" },
                  { userEnteredValue: { numberValue: 12000 }, formattedValue: "$12,000", userEnteredFormat: currencyFmt },
                  { userEnteredValue: { numberValue: 14500 }, formattedValue: "$14,500", userEnteredFormat: currencyFmt },
                  {
                    userEnteredValue: { stringValue: "At risk" },
                    formattedValue: "At risk",
                    effectiveFormat: atRiskFmt,
                    dataValidation: { condition: { type: "ONE_OF_LIST" } },
                  },
                  { userEnteredValue: { stringValue: "Extra staging cluster for peak test" }, formattedValue: "Extra staging cluster for peak test" },
                ],
              },
              {
                values: [
                  { userEnteredValue: { stringValue: "Security review" }, formattedValue: "Security review" },
                  { userEnteredValue: { stringValue: "Lina" }, formattedValue: "Lina" },
                  { userEnteredValue: { numberValue: 9500 }, formattedValue: "$9,500", userEnteredFormat: currencyFmt },
                  { userEnteredValue: { numberValue: 9500 }, formattedValue: "$9,500", userEnteredFormat: currencyFmt },
                  {
                    userEnteredValue: { stringValue: "On track" },
                    formattedValue: "On track",
                    effectiveFormat: onTrackFmt,
                    dataValidation: { condition: { type: "ONE_OF_LIST" } },
                  },
                  { userEnteredValue: { stringValue: "External audit booked Nov 12" }, formattedValue: "External audit booked Nov 12" },
                ],
              },
              {
                values: [
                  { userEnteredValue: { stringValue: "Launch event & video" }, formattedValue: "Launch event & video" },
                  { userEnteredValue: { stringValue: "David" }, formattedValue: "David" },
                  { userEnteredValue: { numberValue: 15000 }, formattedValue: "$15,000", userEnteredFormat: currencyFmt },
                  { userEnteredValue: { numberValue: 16200 }, formattedValue: "$16,200", userEnteredFormat: currencyFmt },
                  {
                    userEnteredValue: { stringValue: "At risk" },
                    formattedValue: "At risk",
                    effectiveFormat: atRiskFmt,
                    dataValidation: { condition: { type: "ONE_OF_LIST" } },
                  },
                  { userEnteredValue: { stringValue: "Waiting on venue quote" }, formattedValue: "Waiting on venue quote" },
                ],
              },
              {
                values: [
                  { userEnteredValue: { stringValue: "Customer docs & guides" }, formattedValue: "Customer docs & guides" },
                  { userEnteredValue: { stringValue: "Priya" }, formattedValue: "Priya" },
                  { userEnteredValue: { numberValue: 6000 }, formattedValue: "$6,000", userEnteredFormat: currencyFmt },
                  { userEnteredValue: { numberValue: 5800 }, formattedValue: "$5,800", userEnteredFormat: currencyFmt },
                  {
                    userEnteredValue: { stringValue: "On track" },
                    formattedValue: "On track",
                    effectiveFormat: onTrackFmt,
                    dataValidation: { condition: { type: "ONE_OF_LIST" } },
                  },
                  { userEnteredValue: { stringValue: "Drafts in review" }, formattedValue: "Drafts in review" },
                ],
              },
              {
                values: [
                  { userEnteredValue: { stringValue: "Total" }, formattedValue: "Total", effectiveFormat: totalFmt },
                  { effectiveFormat: totalFmt },
                  {
                    userEnteredValue: { formulaValue: "=SUM(C2:C6)" },
                    effectiveValue: { numberValue: 60500 },
                    formattedValue: "$60,500",
                    userEnteredFormat: currencyFmt,
                    effectiveFormat: totalFmt,
                  },
                  {
                    userEnteredValue: { formulaValue: "=SUM(D2:D6)" },
                    effectiveValue: { numberValue: 63500 },
                    formattedValue: "$63,500",
                    note: "Includes updated staging estimate",
                    userEnteredFormat: currencyFmt,
                    effectiveFormat: totalFmt,
                  },
                  { effectiveFormat: totalFmt },
                  { effectiveFormat: totalFmt },
                ],
              },
            ],
          },
        ],
      },
      {
        properties: { sheetId: 43, title: "Headcount", gridProperties: { rowCount: 30, columnCount: 8 } },
        data: [],
      },
      {
        properties: { sheetId: 44, title: "Timeline", gridProperties: { rowCount: 30, columnCount: 8 } },
        data: [],
      },
    ],
    comments: [
      {
        commentId: "doco.cloud",
        anchorId: "a.cloud",
        status: "OPEN",
        headPost: {
          postId: "p.cloud.0",
          content: "Can we trim the staging cluster down to 48 hours so this stays near $13k?",
          author: { displayName: "Maya" },
          createTime: "2026-11-18T09:15:00Z",
        },
        replies: [
          {
            postId: "p.cloud.1",
            content: "Yes — running load tests over two days brings forecast to $13,200.",
            author: { displayName: "Sam" },
            createTime: "2026-11-18T10:02:00Z",
          },
        ],
      },
      {
        commentId: "doco.launch",
        anchorId: "a.launch",
        status: "OPEN",
        headPost: {
          postId: "p.launch.0",
          content: "Should we mark this On track once the venue confirms the discount?",
          author: { displayName: "David" },
          createTime: "2026-11-18T11:30:00Z",
        },
        replies: [],
      },
    ],
  };
}

function startGoogle(): Promise<string> {
  googleServer = createServer((request, response) => {
    request.resume();
    request.on("end", () => {
      response.setHeader("Content-Type", "application/json");
      if (request.headers.authorization !== `Bearer token-for-${account}`) {
        response.statusCode = 403;
        response.end(JSON.stringify({ error: { message: "The caller does not have permission" } }));
      } else if (request.method === "POST") {
        response.end(JSON.stringify({ spreadsheetId: "1launchBudgetSpreadsheetIdForScreenshots", replies: [] }));
      } else {
        response.end(JSON.stringify(budgetSpreadsheet()));
      }
    });
  });
  return new Promise((resolve) =>
    googleServer.listen(0, "127.0.0.1", () => resolve(`http://127.0.0.1:${(googleServer.address() as AddressInfo).port}`)),
  );
}

const view = (page: Page): FrameLocator => page.frameLocator(".canvas-panel:visible .canvas-frame.app iframe");
const tool = (conversation: string, name: string, args: Record<string, unknown>) => mirador.callCanvasTool(host, conversation, name, args);
const shot = (page: Page, name: string) => page.locator(".canvas-panel:visible").screenshot({ path: join(screenshotsDir, `${name}.png`) });

test.beforeAll(async () => {
  if (process.env.MIRADOR_SCREENSHOTS !== "1") return;
  mkdirSync(screenshotsDir, { recursive: true });
  const { TestHost, writeBunProgram } = (await import(join(miradorDir, "e2e", "test-host.ts"))) as TestHostModule;
  mirador = (await import(join(miradorDir, "e2e", "helpers.ts"))) as Helpers;
  const apiUrl = await startGoogle();
  const gcloud = fakeGcloud([account]);
  host = new TestHost({
    fakePrograms: true,
    environment: { GOOGLE_SHEETS_API_URL: apiUrl, GOOGLE_SHEETS_GCLOUD: gcloud.program },
  });
  writeBunProgram(host.fakeProgramsDir, "opencode", join(miradorDir, "e2e", "fake-acp-agent.ts"), {
    FAKE_ACP_PROMPTS: join(host.root, "prompts"),
  });
  writeFileSync(join(host.root, "prompts"), "");
  mkdirSync(join(host.dataDir, "plugins"), { recursive: true });
  symlinkSync(pluginDir, join(host.dataDir, "plugins", "google-sheets"));
  await host.start();
});

test.afterAll(async () => {
  await host?.stop();
  await host?.cleanUp();
  googleServer?.close();
});

test("screenshots of the agent proposing edits to a launch budget sheet", async ({ page }) => {
  await mirador.signIn(page, host);
  await mirador.addWorkspace(page, host.projectDir);
  const profiles = await mirador.createProfile(page, profileName, "", "", "opencode");
  await profiles.getByRole("button", { name: "Close" }).click();
  await page.getByLabel("Agent", { exact: true }).selectOption({ label: `${profileName} · opencode` });
  const previousUrl = page.url();
  await page.getByRole("button", { name: "+ New conversation" }).click();
  await expect(page).not.toHaveURL(previousUrl);
  const conversation = page.url().match(/#\/c\/(.+)$/)![1]!;
  await mirador.sendMessage(page, "Start");
  await expect(page.locator(".chat-header:visible .badge")).toHaveText("idle", { timeout: 60_000 });

  await tool(conversation, "app_open", { app: "google-sheets", file: "launch-budget.gsheet" });
  await tool(conversation, "apply", { op: { op: "link", url: sheetUrl, range: "A1:F14" } });
  await tool(conversation, "app_run", { task: "pull" });

  const frame = view(page);
  await expect(frame.locator("h2")).toHaveText("Q4 Launch Budget");
  await page.getByRole("button", { name: "Fullscreen canvas" }).click();
  await mirador.untilFramePainted(page, page.locator(".canvas-panel:visible .canvas-frame.app iframe"));

  // Dismiss status banner for a clean viewport.
  await frame.getByRole("button", { name: "Dismiss status" }).click();
  await expect(frame.locator(".task.done")).toHaveCount(0);

  // Agent proposes cell updates, a new row, formatting, and a comment reply.
  await tool(conversation, "apply", { op: { op: "set", cell: "D3", value: 13200 } });
  await tool(conversation, "apply", { op: { op: "set", cell: "F3", value: "Trimmed staging window to 48h" } });
  await tool(conversation, "apply", { op: { op: "insertRows", atRow: 7, count: 1 } });
  await tool(conversation, "apply", {
    op: { op: "set", range: "A7:F7", values: [["Localization (DE/ES)", "Priya", 4500, 4500, "On track", "Added for EU launch"]] },
  });
  await tool(conversation, "apply", {
    op: { op: "reply", commentId: "doco.cloud", content: "Updated D3 to $13,200 based on the 48h staging window." },
  });

  await expect(frame.locator(".change-card")).toHaveCount(5);
  await frame.locator('[data-change-id="c1"]').getByRole("button", { name: "Approve" }).click();
  await frame.locator('[data-change-id="c2"]').getByRole("button", { name: "Approve" }).click();
  await frame.locator('[data-change-id="c1"]').click();
  await expect(frame.locator('[data-cell="D3"]')).toHaveClass(/highlighted/);
  await shot(page, "proposed-changes");

  // 2. Comments tab showing cell-pinned comment threads and pending reply.
  await frame.getByRole("tab", { name: /^Comments/ }).click();
  await expect(frame.locator(".comment-card")).toHaveCount(2);
  await shot(page, "comment-thread");

  // 3. Drag-select a range and open Ask agent popover.
  await frame.getByRole("tab", { name: /^To send/ }).click();
  const c3Box = (await frame.locator('[data-cell="C3"]').boundingBox())!;
  const d5Box = (await frame.locator('[data-cell="D5"]').boundingBox())!;
  await page.mouse.move(c3Box.x + c3Box.width / 2, c3Box.y + c3Box.height / 2);
  await page.mouse.down();
  await page.mouse.move(d5Box.x + d5Box.width / 2, d5Box.y + d5Box.height / 2, { steps: 4 });
  await page.mouse.up();
  await expect(frame.getByTestId("selected-cell")).toHaveText("C3:D5");
  await frame.getByRole("button", { name: "Ask agent" }).click();
  await frame.getByLabel(/Ask the agent about C3:D5/).fill("Check whether the total formulas in row 8 cover the new localization row too.");
  await shot(page, "ask-the-agent");
});
