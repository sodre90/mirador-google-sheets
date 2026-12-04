import { chmodSync, mkdtempSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import type { GoogleSpreadsheetResponse } from "../shared/convert.ts";

export interface FakeSheets {
  url: string;
  batches: { requests: unknown[] }[];
  tokens: string[];
  readers: Set<string>;
  spreadsheet: GoogleSpreadsheetResponse;
  readsLeft: number | null;
  stop(): void;
}

/** A fake Google Sheets v4 server serving one spreadsheet to accounts in `readers`, recording every batchUpdate. */
export function fakeSheets(spreadsheet: GoogleSpreadsheetResponse, readers: string[]): FakeSheets {
  const fake: FakeSheets = {
    url: "",
    batches: [],
    tokens: [],
    readers: new Set(readers),
    spreadsheet,
    readsLeft: null,
    stop: () => server.stop(true),
  };

  const server = Bun.serve({
    port: 0,
    async fetch(request) {
      const token = request.headers.get("authorization")?.replace(/^Bearer /, "") ?? "";
      fake.tokens.push(token);
      const account = token.replace(/^token-for-/, "");
      if (!fake.readers.has(account)) {
        return Response.json({ error: { message: "The caller does not have permission" } }, { status: 403 });
      }
      const url = new URL(request.url);
      if (request.method === "GET" && url.pathname.startsWith("/v4/spreadsheets/")) {
        if (fake.readsLeft !== null && fake.readsLeft-- <= 0) {
          return Response.json({ error: { message: "Backend Error" } }, { status: 500 });
        }
        return Response.json(fake.spreadsheet);
      }
      if (request.method === "POST" && url.pathname.endsWith(":batchUpdate")) {
        const body = (await request.json()) as { requests: unknown[] };
        fake.batches.push(body);
        return Response.json({ spreadsheetId: fake.spreadsheet.spreadsheetId, replies: [] });
      }
      return new Response("not found", { status: 404 });
    },
  });

  fake.url = `http://127.0.0.1:${server.port}`;
  return fake;
}

/** Fake gcloud CLI supporting auth list, print-access-token, expired accounts, and auth login. */
export function fakeGcloud(accounts: string[]) {
  const folder = mkdtempSync(join(tmpdir(), "fake-gcloud-sheets-"));
  writeFileSync(join(folder, "accounts"), accounts.map((a) => `${a}\n`).join(""));
  writeFileSync(join(folder, "expired"), "");
  writeFileSync(join(folder, "next-sign-in"), "");
  const program = join(folder, "gcloud");
  writeFileSync(
    program,
    `#!/bin/sh
dir='${folder}'
case "$1 $2" in
  "auth list") cat "$dir/accounts" ;;
  "auth print-access-token")
    if grep -qx "$3" "$dir/expired"; then echo "ERROR: (gcloud.auth.print-access-token) Reauthentication failed. cannot prompt during non-interactive execution." >&2; exit 1; fi
    if ! grep -qx "$3" "$dir/accounts"; then echo "ERROR: no credentials for $3" >&2; exit 1; fi
    echo "token-for-$3" ;;
  "auth login") cat "$dir/next-sign-in" >> "$dir/accounts" ;;
  *) echo "unexpected: $*" >&2; exit 2 ;;
esac
`,
  );
  chmodSync(program, 0o755);
  return { folder, program };
}
