import type { AppTask, AppTaskContext } from "../mirador/api.ts";
import { formatQualifiedRange, formatRect } from "../shared/a1.ts";
import { snapshotOf } from "../shared/convert.ts";
import type { GoogleSheet, Snapshot } from "../shared/document.ts";
import { planPush, planUndoSend } from "../shared/push.ts";
import { SIGN_IN } from "../shared/sign-in.ts";
import {
  batchUpdate,
  getMetadata,
  getSpreadsheetRange,
  GoogleError,
  signedInAccounts,
  signIn,
  SignInNeeded,
  tokenFor,
} from "./google.ts";
import { applyBatchToXlsx, readXlsxSnapshot } from "./xlsx.ts";

const NOBODY_SIGNED_IN = `No Google account is signed in yet: sign in with ${SIGN_IN} in the view.`;

async function read(
  document: GoogleSheet,
  signal: AbortSignal,
  tabOverride?: string | null,
): Promise<{ snapshot: Snapshot; token: string }> {
  if (!document.spreadsheetId) {
    throw new Error('No sheet is linked yet: apply { "op": "link", "url": "<the sheet\'s address>" } first.');
  }
  const accounts = await signedInAccounts();
  if (!accounts.length) throw new SignInNeeded(NOBODY_SIGNED_IN);
  const last = document.snapshot?.account;
  const ordered = last && accounts.includes(last) ? [last, ...accounts.filter((a) => a !== last)] : accounts;
  const refusals: string[] = [];
  const targetTab = tabOverride !== undefined ? tabOverride : document.window.tab;
  const qualifiedRange = formatQualifiedRange(targetTab, document.window.range);

  for (const account of ordered) {
    let token: string;
    try {
      token = await tokenFor(account);
    } catch (error) {
      refusals.push((error as Error).message);
      continue;
    }
    try {
      const [meta, grid] = await Promise.all([
        getMetadata(token, document.spreadsheetId, signal),
        getSpreadsheetRange(token, document.spreadsheetId, qualifiedRange, signal),
      ]);
      const snapshot = snapshotOf(grid, meta, document.window.range, account, Date.now());
      return { snapshot, token };
    } catch (error) {
      if (!(error instanceof GoogleError) || ![401, 403, 404].includes(error.status)) throw error;
      refusals.push(`${account} can't open it (${error.status}).`);
    }
  }
  throw new SignInNeeded(
    `None of the signed-in accounts could read ${document.url ?? document.spreadsheetId}: ${refusals.join(" ")} Sign in an account that can open it with ${SIGN_IN}.`,
  );
}

export const pull: AppTask<GoogleSheet> = {
  title: "Read the sheet from Google Sheets or local .xlsx",
  async run({ document, file, apply, progress, signal }: AppTaskContext<GoogleSheet>) {
    progress(null, document.localFile ? `Reading ${document.localFile}` : "Reading the sheet");
    const snapshot = document.localFile
      ? await readXlsxSnapshot(file(document.localFile), document.window, Date.now())
      : (await read(document, signal)).snapshot;
    await apply({ op: "pulled", snapshot });
    const count = Object.keys(snapshot.cells).length;
    const commentCount = (snapshot.comments ?? []).filter((c) => c.status === "OPEN").length;
    const commentPart = commentCount > 0 ? `, ${commentCount} open comment${commentCount === 1 ? "" : "s"}` : "";
    return `Read “${snapshot.title}” (${snapshot.tab} · ${formatRect(snapshot.range)}) as ${snapshot.account}: ${count} cell${count === 1 ? "" : "s"}${commentPart}.`;
  },
};

export const push: AppTask<GoogleSheet> = {
  title: "Send the approved changes to Google Sheets or save to local .xlsx",
  async run({ document, author, file, apply, progress, signal }: AppTaskContext<GoogleSheet>) {
    const dest = document.localFile ? document.localFile : "Google Sheets";
    if (author.kind !== "you") {
      throw new Error(`Only the user sends changes to ${dest}, with Send/Save in the view. Ask them to review and approve the pending changes.`);
    }
    if (!document.changes.some((c) => c.approved)) {
      throw new Error("Nothing is approved yet: approve the changes to send first.");
    }
    if (!document.snapshot) {
      throw new Error("Read the sheet before sending changes.");
    }

    progress(null, `Checking ${dest} for conflicts`);
    let fresh: Snapshot;
    let token: string | null = null;
    if (document.localFile) {
      fresh = await readXlsxSnapshot(file(document.localFile), document.window, Date.now(), document.snapshot.tab);
    } else {
      const res = await read(document, signal);
      fresh = res.snapshot;
      token = res.token;
    }

    const plan = planPush(document, fresh);

    let latest = fresh;
    if (plan.requests.length > 0) {
      progress(null, `${document.localFile ? "Saving" : "Sending"} ${plan.sent.length} change${plan.sent.length === 1 ? "" : "s"}`);
      if (document.localFile) {
        await applyBatchToXlsx(file(document.localFile), fresh.tab, plan.requests);
        progress(null, `Reading updated ${document.localFile}`);
        latest = await readXlsxSnapshot(file(document.localFile), document.window, Date.now(), fresh.tab);
      } else {
        await batchUpdate(token!, document.spreadsheetId!, plan.requests, signal);
        progress(null, "Reading the updated sheet");
        try {
          ({ snapshot: latest } = await read(document, signal));
        } catch {
          // The batchUpdate succeeded even if the follow-up read failed; keep the last known snapshot.
        }
      }
    }

    await apply({ op: "pushed", snapshot: latest, sent: plan.sent, problems: plan.problems, lastSend: plan.lastSend });

    const verb = document.localFile ? "Saved" : "Sent";
    const problemCount = Object.keys(plan.problems).length;
    if (plan.sent.length === 0 && problemCount > 0) {
      return `Nothing ${verb.toLowerCase()}: ${problemCount} change${problemCount === 1 ? "" : "s"} conflicted with newer edits in ${dest} and stayed pending.`;
    }
    if (problemCount > 0) {
      return `${verb} ${plan.sent.length} change${plan.sent.length === 1 ? "" : "s"}; ${problemCount} conflicted and stayed pending.`;
    }
    return `${verb} ${plan.sent.length} change${plan.sent.length === 1 ? "" : "s"} to ${dest}.`;
  },
};

export const undoSend: AppTask<GoogleSheet> = {
  title: "Undo the last send to Google Sheets or local .xlsx",
  async run({ document, author, file, apply, progress, signal }: AppTaskContext<GoogleSheet>) {
    const dest = document.localFile ? document.localFile : "Google Sheets";
    if (author.kind !== "you") {
      throw new Error(`Only the user can undo the last send to ${dest}.`);
    }
    const lastSend = document.lastSend;
    if (!lastSend) {
      throw new Error("There is no recent send to undo.");
    }

    progress(null, "Checking whether those cells changed since the send");
    let fresh: Snapshot;
    let token: string | null = null;
    if (document.localFile) {
      fresh = await readXlsxSnapshot(file(document.localFile), document.window, Date.now(), lastSend.tab);
    } else {
      const res = await read(document, signal, lastSend.tab);
      fresh = res.snapshot;
      token = res.token;
    }
    const plan = planUndoSend(lastSend, fresh);

    if (plan.requests.length === 0) {
      throw new Error(`Couldn't undo the last send because those cells changed in ${dest}: ${plan.skipped.join("; ")}.`);
    }

    progress(null, "Restoring previous values, notes and formats");
    let latest = fresh;
    if (document.localFile) {
      await applyBatchToXlsx(file(document.localFile), lastSend.tab, plan.requests);
      progress(null, `Reading restored ${document.localFile}`);
      latest = await readXlsxSnapshot(file(document.localFile), document.window, Date.now(), lastSend.tab);
    } else {
      await batchUpdate(token!, document.spreadsheetId!, plan.requests, signal);
      progress(null, "Reading the restored sheet");
      try {
        ({ snapshot: latest } = await read(document, signal, lastSend.tab));
      } catch {
        // Undo batchUpdate succeeded even if the follow-up read failed.
      }
    }

    await apply({ op: "undoneSend", snapshot: latest });

    const parts: string[] = [];
    if (plan.restoredCells > 0) parts.push(`${plan.restoredCells} cell${plan.restoredCells === 1 ? "" : "s"}`);
    if (plan.restoredRowOps > 0) parts.push(`${plan.restoredRowOps} row change${plan.restoredRowOps === 1 ? "" : "s"}`);
    if (plan.restoredColOps > 0) parts.push(`${plan.restoredColOps} column change${plan.restoredColOps === 1 ? "" : "s"}`);
    const base = `Undid the last send (${parts.join(", ") || "restored"}).`;
    return plan.skipped.length > 0 ? `${base} Skipped: ${plan.skipped.join("; ")}.` : base;
  },
};

export const signInTask: AppTask<GoogleSheet> = {
  title: SIGN_IN,
  async run({ progress, signal }: AppTaskContext<GoogleSheet>) {
    progress(null, "Finish signing in in the browser");
    await signIn(signal);
    const accounts = await signedInAccounts();
    return accounts.length
      ? `Signed in (${accounts.join(", ")}). Click Read the sheet to load it.`
      : "Signed in to Google.";
  },
};
