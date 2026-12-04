import { homedir } from "node:os";
import { join } from "node:path";
import { GRID_FIELDS, METADATA_FIELDS, type GoogleSpreadsheetResponse } from "../shared/convert.ts";

/**
 * Reuses the Google Docs plugin's gcloud config folder (~/.mirador/google-docs/gcloud) so one Google sign-in
 * works for both Docs and Sheets. gcloud's client project has Sheets v4 enabled and accepts the drive scope.
 */
const gcloudProgram = () => process.env.GOOGLE_SHEETS_GCLOUD ?? "gcloud";
export const gcloudConfig = () => process.env.GOOGLE_SHEETS_GCLOUD_CONFIG ?? join(homedir(), ".mirador", "google-docs", "gcloud");
const sheetsApi = () => process.env.GOOGLE_SHEETS_API_URL ?? "https://sheets.googleapis.com";

export class SignInNeeded extends Error {}

async function gcloud(args: string[], signal?: AbortSignal) {
  let child;
  try {
    child = Bun.spawn([gcloudProgram(), ...args], {
      env: { ...process.env, CLOUDSDK_CONFIG: gcloudConfig(), CLOUDSDK_CORE_DISABLE_PROMPTS: "1" },
      stdout: "pipe",
      stderr: "pipe",
      signal,
    });
  } catch {
    throw new SignInNeeded("gcloud, which this app signs in to Google with, isn't installed or isn't on the PATH: install the Google Cloud CLI.");
  }
  const [stdout, stderr, code] = await Promise.all([new Response(child.stdout).text(), new Response(child.stderr).text(), child.exited]);
  return { code, stdout, stderr };
}

const reasonOf = (stderr: string) =>
  stderr
    .split("\n")
    .map((line) => line.trim())
    .filter((line) => line && !/^(To |\$ |gcloud )/.test(line))
    .slice(0, 2)
    .join(" ");

export async function signedInAccounts(): Promise<string[]> {
  const { code, stdout, stderr } = await gcloud(["auth", "list", "--format=value(account)"]);
  if (code !== 0) throw new Error(`gcloud couldn't list the signed-in accounts: ${reasonOf(stderr)}`);
  return stdout
    .split("\n")
    .map((line) => line.trim())
    .filter(Boolean);
}

export async function tokenFor(account: string): Promise<string> {
  const { code, stdout, stderr } = await gcloud(["auth", "print-access-token", account]);
  if (code !== 0) {
    throw new SignInNeeded(
      `${account}'s Google sign-in has ended or needs confirming (${reasonOf(stderr) || `gcloud exited with ${code}`}): sign it in again.`,
    );
  }
  return stdout.trim();
}

/** Opens the browser on Google's sign-in and stores the credentials in the shared gcloud folder. */
export async function signIn(signal: AbortSignal): Promise<void> {
  const { code, stderr } = await gcloud(["auth", "login", "--enable-gdrive-access", "--no-activate", "--force", "--brief"], signal);
  if (signal.aborted) throw new Error("Stopped before the sign-in ended.");
  if (code !== 0) throw new Error(`The sign-in didn't finish: ${reasonOf(stderr) || `gcloud exited with ${code}`}`);
}

export class GoogleError extends Error {
  constructor(
    readonly status: number,
    message: string,
  ) {
    super(message);
  }
}

async function call<Reply>(
  token: string,
  path: string,
  init: { method?: string; body?: unknown; signal?: AbortSignal } = {},
): Promise<Reply> {
  const response = await fetch(`${sheetsApi()}${path}`, {
    method: init.method ?? "GET",
    headers: {
      Authorization: `Bearer ${token}`,
      ...(init.body !== undefined && { "Content-Type": "application/json" }),
    },
    body: init.body === undefined ? undefined : JSON.stringify(init.body),
    signal: init.signal,
  });
  const reply = (await response.json().catch(() => ({}))) as Reply & { error?: { message?: string } };
  if (!response.ok) {
    throw new GoogleError(response.status, `Google Sheets said ${response.status}: ${reply.error?.message ?? response.statusText}`);
  }
  return reply;
}

export const getMetadata = (token: string, spreadsheetId: string, signal?: AbortSignal) =>
  call<GoogleSpreadsheetResponse>(
    token,
    `/v4/spreadsheets/${encodeURIComponent(spreadsheetId)}?fields=${encodeURIComponent(METADATA_FIELDS)}`,
    { signal },
  );

export const getSpreadsheetRange = (token: string, spreadsheetId: string, qualifiedRange: string, signal?: AbortSignal) =>
  call<GoogleSpreadsheetResponse>(
    token,
    `/v4/spreadsheets/${encodeURIComponent(spreadsheetId)}?ranges=${encodeURIComponent(qualifiedRange)}&includeGridData=true&commentsViewMode=COMMENTS_VIEW_MODE_INCLUDED&fields=${encodeURIComponent(GRID_FIELDS)}`,
    { signal },
  );

export const batchUpdate = (token: string, spreadsheetId: string, requests: unknown[], signal?: AbortSignal) =>
  call<{ spreadsheetId?: string; replies?: unknown[] }>(
    token,
    `/v4/spreadsheets/${encodeURIComponent(spreadsheetId)}:batchUpdate`,
    { method: "POST", body: { requests }, signal },
  );
