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

const ACCOUNTS_TTL_MS = 5 * 60 * 1000;
const TOKEN_TTL_MS = 45 * 60 * 1000;

let cachedAccounts: { key: string; accounts: string[]; at: number } | null = null;
const cachedTokens = new Map<string, { token: string; at: number }>();

const envKey = () => `${gcloudProgram()}\0${gcloudConfig()}`;

export function invalidateToken(account: string) {
  cachedTokens.delete(`${envKey()}\0${account}`);
}

export function clearAuthCache() {
  cachedAccounts = null;
  cachedTokens.clear();
}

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

export async function signedInAccounts(forceFresh = false): Promise<string[]> {
  const key = envKey();
  const now = Date.now();
  if (!forceFresh && cachedAccounts && cachedAccounts.key === key && now - cachedAccounts.at < ACCOUNTS_TTL_MS) {
    return cachedAccounts.accounts;
  }
  const { code, stdout, stderr } = await gcloud(["auth", "list", "--format=value(account)"]);
  if (code !== 0) throw new Error(`gcloud couldn't list the signed-in accounts: ${reasonOf(stderr)}`);
  const accounts = stdout
    .split("\n")
    .map((line) => line.trim())
    .filter(Boolean);
  cachedAccounts = { key, accounts, at: now };
  return accounts;
}

export async function tokenFor(account: string, forceFresh = false): Promise<string> {
  const key = `${envKey()}\0${account}`;
  const now = Date.now();
  const hit = cachedTokens.get(key);
  if (!forceFresh && hit && now - hit.at < TOKEN_TTL_MS) {
    return hit.token;
  }
  const { code, stdout, stderr } = await gcloud(["auth", "print-access-token", account]);
  if (code !== 0) {
    cachedTokens.delete(key);
    throw new SignInNeeded(
      `${account}'s Google sign-in has ended or needs confirming (${reasonOf(stderr) || `gcloud exited with ${code}`}): sign it in again.`,
    );
  }
  const token = stdout.trim();
  cachedTokens.set(key, { token, at: now });
  return token;
}

/** Opens the browser on Google's sign-in and stores the credentials in the shared gcloud folder. */
export async function signIn(signal: AbortSignal): Promise<void> {
  clearAuthCache();
  const { code, stderr } = await gcloud(["auth", "login", "--enable-gdrive-access", "--no-activate", "--force", "--brief"], signal);
  if (signal.aborted) throw new Error("Stopped before the sign-in ended.");
  if (code !== 0) throw new Error(`The sign-in didn't finish: ${reasonOf(stderr) || `gcloud exited with ${code}`}`);
  clearAuthCache();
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
