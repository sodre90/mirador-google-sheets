import { formatCell, formatRect, parseA1Range, parseCell } from "./a1.ts";
import { formatCellValue, type CellFormat, type GoogleSheet } from "./document.ts";
import { cellOverlayAt, changeSummary, projectGrid } from "./grid.ts";

function formatTags(fmt?: CellFormat): string[] {
  if (!fmt) return [];
  const tags: string[] = [];
  if (fmt.bold) tags.push("bold");
  if (fmt.italic) tags.push("italic");
  if (fmt.numberFormat) tags.push(`fmt:${fmt.numberFormat.pattern ?? fmt.numberFormat.type}`);
  if (fmt.fill) tags.push(`fill:${fmt.fill}`);
  return tags;
}

export function describeDocument(doc: GoogleSheet): string {
  const lines: string[] = [];

  if (!doc.spreadsheetId && !doc.localFile) {
    lines.push("No Google Sheet or local .xlsx workbook is linked yet.");
    lines.push('Apply { "op": "link", "url": "https://docs.google.com/spreadsheets/d/<id>/edit", "tab": "<optional tab>", "range": "A1:Z100" } (or { "op": "link", "file": "budget.xlsx" }), then run the task "pull".');
    return lines.join("\n");
  }

  if (!doc.snapshot) {
    const target = doc.localFile ? `local workbook ${doc.localFile}` : (doc.url ?? doc.spreadsheetId);
    lines.push(`Linked to ${target} (window: ${doc.window.tab ?? "first tab"} · ${doc.window.range}).`);
    lines.push('Run the task "pull" to read the sheet.');
    return lines.join("\n");
  }

  const snap = doc.snapshot;
  const grid = projectGrid(snap, doc.changes);

  lines.push(`# ${snap.title}`);
  lines.push(doc.localFile ? `Local file: ${doc.localFile}` : `URL: ${doc.url ?? snap.title}`);
  lines.push(`Account: ${snap.account}${snap.locale ? ` · Locale: ${snap.locale}` : ""}`);
  lines.push(`Active window: ${snap.tab} · ${doc.window.range}${formatRect(snap.range) !== doc.window.range ? ` (loaded: ${formatRect(snap.range)})` : ""}`);
  if (snap.tabs.length > 0) {
    lines.push(`Tabs: ${snap.tabs.map((t) => `${t.title} (${t.rowCount}×${t.columnCount})`).join(", ")}`);
  }

  const windowRect = parseA1Range(doc.window.range);
  const inWindow = (row: number, col: number) =>
    row >= windowRect.startRow && row < windowRect.endRow && col >= windowRect.startCol && col < windowRect.endCol;

  // Gather all populated/noted/formatted active cells within the agent's active window.
  const cellRows = new Set<number>();
  const cellCols = new Map<number, Set<number>>();
  const addCoord = (row: number, col: number) => {
    if (!inWindow(row, col)) return;
    cellRows.add(row);
    let cols = cellCols.get(row);
    if (!cols) {
      cols = new Set();
      cellCols.set(row, cols);
    }
    cols.add(col);
  };

  // Map base snapshot cells to their current active virtual row and column.
  const baseToVirtualRow = new Map<number, number>();
  grid.activeRows.forEach((origin, vRow) => {
    if (origin.kind === "base") baseToVirtualRow.set(origin.baseRow, vRow);
  });
  const baseToVirtualCol = new Map<number, number>();
  grid.activeCols.forEach((origin, vCol) => {
    if (origin.kind === "base") baseToVirtualCol.set(origin.baseCol, vCol);
  });
  for (const addr of Object.keys(snap.cells)) {
    const p = parseCell(addr);
    const vRow = baseToVirtualRow.get(p.row);
    const vCol = baseToVirtualCol.get(p.col);
    if (vRow !== undefined && vCol !== undefined) addCoord(vRow, vCol);
  }
  for (const c of doc.changes) {
    if (c.tab !== snap.tab) continue;
    if (c.kind === "note") {
      const p = parseCell(c.cell);
      addCoord(p.row, p.col);
    } else if (c.kind === "set" || c.kind === "clear" || c.kind === "format") {
      const [start, end] = c.range.split(":");
      const a = parseCell(start!);
      const b = end ? parseCell(end) : a;
      for (let r = a.row; r <= b.row; r++) {
        for (let col = a.col; col <= b.col; col++) addCoord(r, col);
      }
    }
  }

  lines.push("");
  lines.push(`## Cells (${snap.tab})`);
  const sortedRows = [...cellRows].sort((a, b) => a - b);
  if (sortedRows.length === 0) {
    lines.push("(empty window)");
  } else {
    for (const r of sortedRows) {
      const cols = [...(cellCols.get(r) ?? [])].sort((a, b) => a - b);
      const entries: string[] = [];
      for (const col of cols) {
        const ov = cellOverlayAt(snap, grid, doc.changes, r, col);
        const tags = formatTags(ov.format);
        if (ov.value.kind === "empty" && !ov.note && tags.length === 0 && !ov.valueChange) continue;
        const addr = formatCell(r, col);
        let desc: string;
        if (ov.value.kind === "formula") {
          desc = ov.formatted && ov.formatted !== ov.value.formula ? `${JSON.stringify(ov.formatted)} [formula: ${ov.value.formula}]` : `[formula: ${ov.value.formula}]`;
        } else if (ov.value.kind === "empty") {
          desc = "(empty)";
        } else {
          const shown = ov.formatted || formatCellValue(ov.value);
          desc = ov.value.kind === "number" ? `${shown} (${ov.value.value})` : JSON.stringify(shown);
        }
        const extras: string[] = [...tags];
        if (ov.note) extras.push(`note:${JSON.stringify(ov.note)}`);
        if (ov.valueChange || ov.noteChange || ov.formatChange) extras.push("pending");
        entries.push(`${addr}: ${desc}${extras.length ? ` {${extras.join(", ")}}` : ""}`);
      }
      if (entries.length) lines.push(`Row ${r + 1}: ${entries.join(" | ")}`);
    }
  }

  const allComments = snap.comments ?? [];
  const openComments = allComments.filter((t) => t.status === "OPEN");
  const resolvedCount = allComments.length - openComments.length;
  if (allComments.length > 0) {
    lines.push("");
    lines.push(`## Comments (${openComments.length} open${resolvedCount > 0 ? `, ${resolvedCount} resolved` : ""})`);
    for (const t of openComments) {
      const where = t.cell ? `${t.cell}` : "sheet";
      const replyInfo = t.replies.length > 0 ? ` (${t.replies.length} repl${t.replies.length === 1 ? "y" : "ies"})` : "";
      lines.push(`- ${t.commentId} [${where}] ${t.author}: ${JSON.stringify(t.content)}${replyInfo}`);
      for (const r of t.replies) {
        lines.push(`  - ${r.author}: ${JSON.stringify(r.content)}`);
      }
    }
  }

  lines.push("");
  if (doc.changes.length === 0) {
    lines.push("## Pending changes\nNone.");
  } else {
    const approvedCount = doc.changes.filter((c) => c.approved).length;
    lines.push(`## Pending changes (${doc.changes.length}, ${approvedCount} approved)`);
    for (const c of doc.changes) {
      const status = c.approved ? "approved" : "pending";
      const problem = c.problem ? ` — CONFLICT: ${c.problem}` : "";
      lines.push(`- ${c.id} [${status}, ${c.author}]: ${changeSummary(c)}${problem}`);
    }
  }

  if (doc.lastSend) {
    lines.push(`Last send: ${doc.lastSend.summary} (user can undo if unchanged in Google Sheets).`);
  }

  lines.push("");
  lines.push("Operations (one per apply call):");
  lines.push('- { "op": "set", "cell": "B2", "value": 42 } or { "op": "set", "range": "A2:B3", "values": [["Apples", 10.5], ["Total", "=SUM(B2:B2)"]] }');
  lines.push('- { "op": "clear", "range": "B2:B4" }');
  lines.push('- { "op": "note", "cell": "B4", "note": "Auto-summed" } (or null to remove)');
  if (!doc.localFile) {
    lines.push('- { "op": "comment", "cell": "B2", "content": "Check this figure" } | { "op": "reply", "commentId": "doco.…", "content": "Looks right" } | { "op": "resolveComment", "commentId": "doco.…" }');
  }
  lines.push('- { "op": "format", "range": "A1:B1", "bold": true, "italic": false, "numberFormat": { "type": "CURRENCY", "pattern": "$#,##0.00" }, "fill": "#e8f0fe" }');
  lines.push('- { "op": "insertRows", "atRow": 3, "count": 1 } | { "op": "deleteRows", "startRow": 3, "count": 1 }');
  lines.push('- { "op": "insertCols", "atCol": "B", "count": 1 } | { "op": "deleteCols", "startCol": "B", "count": 1 }');
  lines.push('- { "op": "window", "tab": "Sheet2", "range": "A1:Z100" } (then run task "pull")');
  lines.push('- { "op": "drop", "id": "c1" }');
  lines.push("Only the user can approve changes and send them to Google Sheets.");

  return lines.join("\n");
}
