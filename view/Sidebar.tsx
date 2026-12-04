import { EMPTY_VALUE, formatCellValue, type Change, type LastSend } from "../shared/document.ts";
import { changeSummary } from "../shared/grid.ts";

interface SidebarProps {
  changes: Change[];
  lastSend: LastSend | null;
  activeChangeId: string | null;
  busy: boolean;
  narrow: boolean;
  sheetOpen: boolean;
  onToggleSheet(open: boolean): void;
  onSelectChange(change: Change): void;
  onApprove(id: string, approved: boolean): void;
  onApproveAll(): void;
  onDrop(id: string): void;
  onSend(): void;
  onUndoSend(): void;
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
  }
}

export function Sidebar({
  changes,
  lastSend,
  activeChangeId,
  busy,
  narrow,
  sheetOpen,
  onToggleSheet,
  onSelectChange,
  onApprove,
  onApproveAll,
  onDrop,
  onSend,
  onUndoSend,
}: SidebarProps) {
  const approvedCount = changes.filter((c) => c.approved).length;
  const allApproved = changes.length > 0 && approvedCount === changes.length;
  const folded = narrow && !sheetOpen;

  if (folded) {
    return (
      <aside className="sidebar narrow folded" aria-label="To send">
        <div className="slim-bar">
          <button
            type="button"
            className="slim-count"
            aria-expanded="false"
            onClick={() => onToggleSheet(true)}
          >
            <span>To send</span>
            <span className="count-badge">{changes.length}</span>
            {approvedCount > 0 && <span className="approved-mini">{approvedCount} approved</span>}
          </button>
          <div className="row slim-actions">
            {lastSend && approvedCount === 0 && (
              <button type="button" disabled={busy} title={`Undo ${lastSend.summary}`} onClick={onUndoSend}>
                Undo last send
              </button>
            )}
            <button type="button" className="primary" disabled={approvedCount === 0 || busy} onClick={onSend}>
              Send{approvedCount > 0 ? ` (${approvedCount})` : ""}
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

      <div className="sidebar-head">
        <div className="row">
          <h3>To send</h3>
          <span className="count-badge">{changes.length}</span>
        </div>
        <div className="row">
          <button type="button" disabled={changes.length === 0 || allApproved || busy} onClick={onApproveAll}>
            Approve all
          </button>
          <button type="button" className="primary" disabled={approvedCount === 0 || busy} onClick={onSend}>
            Send to Google Sheets{approvedCount > 0 ? ` (${approvedCount})` : ""}
          </button>
          {lastSend && (
            <button
              type="button"
              className="undo-send-btn"
              disabled={busy}
              title={`Undo ${lastSend.summary}`}
              onClick={onUndoSend}
            >
              Undo last send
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
                    onClick={() => onApprove(c.id, !c.approved)}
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
    </aside>
  );
}
