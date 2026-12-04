import { useState } from "react";
import { EMPTY_VALUE, formatCellValue, type Change, type CommentThread, type LastSend } from "../shared/document.ts";
import { changeSummary } from "../shared/grid.ts";

interface SidebarProps {
  changes: Change[];
  comments: CommentThread[];
  activeTabName: string;
  lastSend: LastSend | null;
  isLocalFile: boolean;
  activeChangeId: string | null;
  busy: boolean;
  narrow: boolean;
  sheetOpen: boolean;
  onToggleSheet(open: boolean): void;
  onSelectChange(change: Change): void;
  onJumpCell(cell: string): void;
  onApprove(id: string, approved: boolean): void;
  onApproveAll(): void;
  onDrop(id: string): void;
  onSend(): void;
  onUndoSend(): void;
  onReplyComment(commentId: string, content: string): void;
  onResolveComment(commentId: string, resolved: boolean): void;
}

function changeDetail(c: Change): string | null {
  switch (c.kind) {
    case "set": {
      const cells = Object.entries(c.before);
      if (cells.length === 1) {
        const [addr, oldVal] = cells[0]!;
        const oldStr = formatCellValue(oldVal) || "(empty)";
        const newStr = formatCellValue(c.values[0]?.[0] ?? EMPTY_VALUE) || "(empty)";
        return `${addr}: ${oldStr} → ${newStr}`;
      }
      return `${cells.length} cells in ${c.range}`;
    }
    case "clear": {
      const nonEmpty = Object.entries(c.before).filter(([, v]) => v.kind !== "empty");
      return nonEmpty.length ? `Clears ${nonEmpty.length} populated cell${nonEmpty.length === 1 ? "" : "s"}` : null;
    }
    case "note":
      if (c.note === null) return c.before ? `Was: “${c.before}”` : null;
      return `“${c.note}”`;
    case "format":
      return null;
    case "insertRows":
      return `Shifts existing pending edits below row ${c.atRow}`;
    case "deleteRows": {
      const count = Object.keys(c.before).length;
      return count ? `Contains ${count} populated cell${count === 1 ? "" : "s"}` : "Empty row(s)";
    }
    case "insertCols":
      return `Shifts existing pending edits at/right of column ${c.atCol}`;
    case "deleteCols": {
      const count = Object.keys(c.before).length;
      return count ? `Contains ${count} populated cell${count === 1 ? "" : "s"}` : "Empty column(s)";
    }
    case "comment":
      return `“${c.content}”${c.assignee ? ` (assigned to ${c.assignee})` : ""}`;
    case "reply":
      return `“${c.content}”`;
    case "resolveComment":
      return c.commentId;
  }
}

export function Sidebar({
  changes,
  comments,
  activeTabName,
  lastSend,
  isLocalFile,
  activeChangeId,
  busy,
  narrow,
  sheetOpen,
  onToggleSheet,
  onSelectChange,
  onJumpCell,
  onApprove,
  onApproveAll,
  onDrop,
  onSend,
  onUndoSend,
  onReplyComment,
  onResolveComment,
}: SidebarProps) {
  const [tab, setTab] = useState<"changes" | "comments">("changes");
  const [showResolved, setShowResolved] = useState(false);
  const [replyDrafts, setReplyDrafts] = useState<Record<string, string>>({});

  const approvedCount = changes.filter((c) => c.approved).length;
  const allApproved = changes.length > 0 && approvedCount === changes.length;
  const openComments = comments.filter((t) => t.status === "OPEN");
  const resolvedComments = comments.filter((t) => t.status === "RESOLVED");
  const activeTab = isLocalFile ? "changes" : tab;
  const folded = narrow && !sheetOpen;

  const sendLabel = isLocalFile ? "Save to .xlsx" : "Send to Google Sheets";
  const shortSendLabel = isLocalFile ? "Save" : "Send";
  const undoLabel = isLocalFile ? "Undo last save" : "Undo last send";

  if (folded) {
    return (
      <aside className="sidebar narrow folded" aria-label="To send">
        <div className="slim-bar">
          <div className="row">
            <button
              type="button"
              className="slim-count"
              aria-expanded="false"
              onClick={() => {
                setTab("changes");
                onToggleSheet(true);
              }}
            >
              <span>To send</span>
              <span className="count-badge">{changes.length}</span>
              {approvedCount > 0 && <span className="approved-mini">{approvedCount} approved</span>}
            </button>
            {!isLocalFile && openComments.length > 0 && (
              <button
                type="button"
                className="slim-count"
                aria-expanded="false"
                onClick={() => {
                  setTab("comments");
                  onToggleSheet(true);
                }}
              >
                <span>Comments</span>
                <span className="count-badge">{openComments.length}</span>
              </button>
            )}
          </div>
          <div className="row slim-actions">
            {lastSend && approvedCount === 0 && (
              <button type="button" disabled={busy} title={`Undo ${lastSend.summary}`} onClick={onUndoSend}>
                {undoLabel}
              </button>
            )}
            <button type="button" className="primary" disabled={approvedCount === 0 || busy} onClick={onSend}>
              {shortSendLabel}
              {approvedCount > 0 ? ` (${approvedCount})` : ""}
            </button>
          </div>
        </div>
      </aside>
    );
  }

  return (
    <aside className={`sidebar ${narrow ? "narrow sheet-open" : ""}`} aria-label="To send">
      {narrow && (
        <button
          type="button"
          className="sheet-handle"
          aria-label="Fold To send sheet"
          aria-expanded="true"
          onClick={() => onToggleSheet(false)}
        >
          <span className="handle-bar" />
        </button>
      )}

      {!isLocalFile && (
        <div className="sidebar-tabs" role="tablist">
          <button
            type="button"
            role="tab"
            aria-selected={activeTab === "changes"}
            className={activeTab === "changes" ? "active" : ""}
            onClick={() => setTab("changes")}
          >
            To send <span className="count-badge">{changes.length}</span>
          </button>
          <button
            type="button"
            role="tab"
            aria-selected={activeTab === "comments"}
            className={activeTab === "comments" ? "active" : ""}
            onClick={() => setTab("comments")}
          >
            Comments <span className="count-badge">{openComments.length}</span>
          </button>
        </div>
      )}

      {activeTab === "changes" ? (
        <>
          <div className="sidebar-head">
            {isLocalFile && (
              <div className="row">
                <h3>To send</h3>
                <span className="count-badge">{changes.length}</span>
              </div>
            )}
            <div className="row">
              <button type="button" disabled={changes.length === 0 || allApproved || busy} onClick={onApproveAll}>
                Approve all
              </button>
              <button type="button" className="primary" disabled={approvedCount === 0 || busy} onClick={onSend}>
                {sendLabel}
                {approvedCount > 0 ? ` (${approvedCount})` : ""}
              </button>
              {lastSend && (
                <button
                  type="button"
                  className="undo-send-btn"
                  disabled={busy}
                  title={`Undo ${lastSend.summary}`}
                  onClick={onUndoSend}
                >
                  {undoLabel}
                </button>
              )}
            </div>
          </div>

          {changes.length === 0 ? (
            <p className="quiet sidebar-empty">
              No pending changes yet. Ask the agent to propose edits, or double-click any cell to type directly.
            </p>
          ) : (
            <ul className="change-list">
              {changes.map((c) => {
                const detail = changeDetail(c);
                const active = activeChangeId === c.id;
                return (
                  <li
                    key={c.id}
                    data-change-id={c.id}
                    className={`change-card ${active ? "active" : ""} ${c.approved ? "approved" : ""} ${c.problem ? "conflicted" : ""}`}
                    onClick={() => {
                      onSelectChange(c);
                      if (narrow) onToggleSheet(false);
                    }}
                  >
                    <div className="card-top">
                      <span className={`author-chip ${c.author}`}>{c.author === "you" ? "You" : "Agent"}</span>
                      <span className="change-id quiet">{c.id}</span>
                      {c.tab !== activeTabName && <span className="tab-chip">{c.tab}</span>}
                      {c.approved && <span className="approved-tag">Approved</span>}
                    </div>
                    <div className="card-title">{changeSummary(c)}</div>
                    {detail && <div className="card-detail quiet">{detail}</div>}
                    {c.problem && <div className="card-problem">{c.problem}</div>}
                    <div className="card-actions row" onClick={(e) => e.stopPropagation()}>
                      <button
                        type="button"
                        className={c.approved ? "approved-btn" : "primary"}
                        disabled={busy}
                        onClick={() => {
                          onSelectChange(c);
                          onApprove(c.id, !c.approved);
                        }}
                      >
                        {c.approved ? "Approved ✓" : "Approve"}
                      </button>
                      <button type="button" disabled={busy} onClick={() => onDrop(c.id)}>
                        Drop
                      </button>
                    </div>
                  </li>
                );
              })}
            </ul>
          )}
        </>
      ) : (
        <div className="comments-panel">
          {openComments.length === 0 && resolvedComments.length === 0 ? (
            <p className="quiet sidebar-empty">
              No comments on this tab yet. Select a cell and click Comment, or ask the agent to add one.
            </p>
          ) : (
            <ul className="change-list">
              {openComments.map((thread) => {
                const draft = replyDrafts[thread.commentId] ?? "";
                return (
                  <li
                    key={thread.commentId}
                    data-comment-id={thread.commentId}
                    className="change-card comment-card"
                    onClick={() => {
                      if (thread.cell) {
                        onJumpCell(thread.cell);
                        if (narrow) onToggleSheet(false);
                      }
                    }}
                  >
                    <div className="card-top">
                      {thread.cell && <span className="cell-chip">{thread.cell}</span>}
                      <strong>{thread.author}</strong>
                    </div>
                    <div className="card-title">{thread.content}</div>
                    {thread.replies.length > 0 && (
                      <ul className="reply-list">
                        {thread.replies.map((r) => (
                          <li key={r.postId}>
                            <strong>{r.author}:</strong> {r.content}
                          </li>
                        ))}
                      </ul>
                    )}
                    <div className="reply-row" onClick={(e) => e.stopPropagation()}>
                      <input
                        aria-label={`Reply to ${thread.cell ?? "comment"}`}
                        placeholder="Reply…"
                        value={draft}
                        onChange={(e) => setReplyDrafts((prev) => ({ ...prev, [thread.commentId]: e.target.value }))}
                        onKeyDown={(e) => {
                          if (e.key === "Enter" && draft.trim()) {
                            e.preventDefault();
                            onReplyComment(thread.commentId, draft.trim());
                            setReplyDrafts((prev) => ({ ...prev, [thread.commentId]: "" }));
                          }
                        }}
                      />
                      <button
                        type="button"
                        disabled={!draft.trim() || busy}
                        onClick={() => {
                          onReplyComment(thread.commentId, draft.trim());
                          setReplyDrafts((prev) => ({ ...prev, [thread.commentId]: "" }));
                        }}
                      >
                        Reply
                      </button>
                      <button type="button" disabled={busy} onClick={() => onResolveComment(thread.commentId, true)}>
                        Resolve
                      </button>
                    </div>
                  </li>
                );
              })}

              {resolvedComments.length > 0 && (
                <li>
                  <button
                    type="button"
                    className="resolved-toggle"
                    onClick={() => setShowResolved((v) => !v)}
                  >
                    {showResolved ? "Hide" : "Show"} {resolvedComments.length} resolved comment
                    {resolvedComments.length === 1 ? "" : "s"}
                  </button>
                </li>
              )}

              {showResolved &&
                resolvedComments.map((thread) => (
                  <li key={thread.commentId} data-comment-id={thread.commentId} className="change-card comment-card resolved">
                    <div className="card-top">
                      {thread.cell && <span className="cell-chip">{thread.cell}</span>}
                      <span className="quiet">{thread.author} · Resolved</span>
                    </div>
                    <div className="card-title quiet">{thread.content}</div>
                    <div className="card-actions row">
                      <button type="button" disabled={busy} onClick={() => onResolveComment(thread.commentId, false)}>
                        Reopen
                      </button>
                    </div>
                  </li>
                ))}
            </ul>
          )}
        </div>
      )}
    </aside>
  );
}
