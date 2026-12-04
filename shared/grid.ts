import { formatCell, parseA1Range, parseCell, rectCells, type GridRect } from "./a1.ts";
import {
  EMPTY_VALUE,
  formatCellValue,
  type CellFormat,
  type CellSnapshot,
  type CellValue,
  type Change,
  type CommentChange,
  type CommentThread,
  type DeleteRowsChange,
  type FormatChange,
  type GoogleSheet,
  type InsertRowsChange,
  type NoteChange,
  type Snapshot,
} from "./document.ts";

export type RowOrigin =
  | { kind: "base"; baseRow: number }
  | { kind: "inserted"; byChangeId: string; offset: number };

export interface DisplayRow {
  /** 0-based active virtual row index, or null for a pending deleted row. */
  virtualRow: number | null;
  origin: RowOrigin;
  /** Change id if this row is pending deletion. */
  deletedBy: string | null;
  /** Change id if this row is pending insertion. */
  insertedBy: string | null;
  /** Non-empty values for deleted rows (keyed by 0-based column index). */
  deletedValues?: Record<number, CellValue>;
}

export interface CellOverlay {
  /** Base snapshot cell (from Google Sheets before pending changes). */
  base: CellSnapshot | null;
  /** Effective value after applying all pending set/clear changes. */
  value: CellValue;
  /** Formatted text to display for the effective value. */
  formatted: string;
  /** Effective note after pending note changes. */
  note: string | null;
  /** Effective format after pending format changes. */
  format: CellFormat;
  /** Pending value/clear change touching this cell, if any (most recent). */
  valueChange: Change | null;
  /** Original value before the pending value change, when changed. */
  beforeValue: CellValue | null;
  /** Pending note change touching this cell, if any. */
  noteChange: NoteChange | null;
  /** Pending format change touching this cell, if any. */
  formatChange: FormatChange | null;
  /** Open comment threads pinned to this cell. */
  comments: CommentThread[];
  /** Pending new comment pinned to this cell, if any. */
  commentChange: CommentChange | null;
}

export interface ProjectedGrid {
  /** Active (non-deleted) rows in 0-based virtual order. */
  activeRows: RowOrigin[];
  /** Rows for rendering in the UI, interleaving pending deleted rows. */
  displayRows: DisplayRow[];
  /** For each insertRows change id, the base row origin it was inserted before (or null if after all base rows). */
  insertAnchors: Map<string, { beforeOrigin: RowOrigin | null; count: number }>;
  /** For each deleteRows change id, the exact base rows being deleted. */
  deleteTargets: Map<string, number[]>;
  /** Total columns to display (at least the window width). */
  colCount: number;
  startCol: number;
  startRow: number;
}

export function rowOriginKey(origin: RowOrigin): string {
  return origin.kind === "base" ? `b:${origin.baseRow}` : `i:${origin.byChangeId}:${origin.offset}`;
}

export function baseCellAt(snapshot: Snapshot, baseRow: number, col: number): CellSnapshot | null {
  return snapshot.cells[formatCell(baseRow, col)] ?? null;
}

function initialRowCount(snapshot: Snapshot, changes: Change[]): number {
  let maxRow = Math.max(snapshot.range.endRow, 20);
  for (const c of changes) {
    if (c.tab !== snapshot.tab) continue;
    if (c.kind === "insertRows") maxRow = Math.max(maxRow, c.atRow + c.count + 5);
    else if (c.kind === "deleteRows") maxRow = Math.max(maxRow, c.startRow + c.count + 5);
    else if (c.kind === "note" || c.kind === "comment") maxRow = Math.max(maxRow, parseCell(c.cell).row + 2);
    else if (c.kind === "reply" || c.kind === "resolveComment") {
      if (c.cell) maxRow = Math.max(maxRow, parseCell(c.cell).row + 2);
    } else maxRow = Math.max(maxRow, parseA1Range(c.range).endRow + 2);
  }
  return maxRow;
}

/**
 * Projects base rows through all pending insertRows and deleteRows on the active tab.
 * Returns both the active virtual rows (for A1 addressing) and interleaved display rows (showing deleted rows).
 */
export function projectGrid(snapshot: Snapshot, changes: Change[]): ProjectedGrid {
  const baseCount = initialRowCount(snapshot, changes);
  const activeRows: RowOrigin[] = [];
  for (let r = 0; r < baseCount; r++) activeRows.push({ kind: "base", baseRow: r });

  // Display list starts identical to activeRows, and deleted rows stay in place marked deletedBy.
  interface WorkDisplayRow {
    origin: RowOrigin;
    deletedBy: string | null;
    insertedBy: string | null;
    deletedValues?: Record<number, CellValue>;
  }
  const workDisplay: WorkDisplayRow[] = activeRows.map((origin) => ({
    origin,
    deletedBy: null,
    insertedBy: null,
  }));

  const insertAnchors = new Map<string, { beforeOrigin: RowOrigin | null; count: number }>();
  const deleteTargets = new Map<string, number[]>();

  const findDisplayIndexForActive = (activeIdx: number): number => {
    let seen = 0;
    for (let i = 0; i < workDisplay.length; i++) {
      if (workDisplay[i]!.deletedBy !== null) continue;
      if (seen === activeIdx) return i;
      seen++;
    }
    return workDisplay.length;
  };

  for (const c of changes) {
    if (c.tab !== snapshot.tab) continue;
    if (c.kind === "insertRows") {
      const idx = Math.max(0, Math.min(c.atRow - 1, activeRows.length));
      const beforeOrigin = idx < activeRows.length ? activeRows[idx]! : null;
      insertAnchors.set(c.id, { beforeOrigin, count: c.count });
      const inserted: RowOrigin[] = [];
      for (let k = 0; k < c.count; k++) inserted.push({ kind: "inserted", byChangeId: c.id, offset: k });
      activeRows.splice(idx, 0, ...inserted);
      const dispIdx = findDisplayIndexForActive(idx);
      workDisplay.splice(
        dispIdx,
        0,
        ...inserted.map((origin) => ({ origin, deletedBy: null, insertedBy: c.id })),
      );
    } else if (c.kind === "deleteRows") {
      const idx = c.startRow - 1;
      const removed = activeRows.splice(idx, c.count);
      const baseRows: number[] = [];
      for (const r of removed) {
        if (r.kind === "base") baseRows.push(r.baseRow);
      }
      deleteTargets.set(c.id, baseRows);
      // Mark the corresponding active display rows as deletedBy.
      let seen = 0;
      let marked = 0;
      for (let i = 0; i < workDisplay.length && marked < c.count; i++) {
        if (workDisplay[i]!.deletedBy !== null) continue;
        if (seen >= idx) {
          workDisplay[i]!.deletedBy = c.id;
          const rowVals: Record<number, CellValue> = {};
          const origin = workDisplay[i]!.origin;
          if (origin.kind === "base") {
            for (const [addr, cell] of Object.entries(snapshot.cells)) {
              const coord = parseCell(addr);
              if (coord.row === origin.baseRow && cell.input.kind !== "empty") {
                rowVals[coord.col] = cell.input;
              }
            }
          }
          workDisplay[i]!.deletedValues = rowVals;
          marked++;
        }
        seen++;
      }
    }
  }

  let activeCounter = 0;
  const displayRows: DisplayRow[] = workDisplay.map((row) => ({
    virtualRow: row.deletedBy === null ? activeCounter++ : null,
    origin: row.origin,
    deletedBy: row.deletedBy,
    insertedBy: row.insertedBy,
    deletedValues: row.deletedValues,
  }));

  const colCount = Math.max(snapshot.range.endCol - snapshot.range.startCol, 8);
  return {
    activeRows,
    displayRows,
    insertAnchors,
    deleteTargets,
    colCount,
    startCol: snapshot.range.startCol,
    startRow: snapshot.range.startRow,
  };
}

/** Computes the effective cell state and pending diff overlay for one active virtual cell (0-based). */
export function cellOverlayAt(
  snapshot: Snapshot,
  grid: ProjectedGrid,
  changes: Change[],
  virtualRow: number,
  col: number,
): CellOverlay {
  const origin = grid.activeRows[virtualRow];
  const base = origin && origin.kind === "base" ? baseCellAt(snapshot, origin.baseRow, col) : null;
  let value: CellValue = base?.input ?? EMPTY_VALUE;
  let formatted = base?.formatted ?? "";
  let note: string | null = base?.note ?? null;
  let format: CellFormat = base?.format ? { ...base.format } : {};
  let valueChange: Change | null = null;
  let beforeValue: CellValue | null = null;
  let noteChange: NoteChange | null = null;
  let formatChange: FormatChange | null = null;
  let commentChange: CommentChange | null = null;

  const baseAddr = origin && origin.kind === "base" ? formatCell(origin.baseRow, col) : null;
  const comments = baseAddr
    ? (snapshot.comments ?? []).filter((t) => t.status === "OPEN" && t.cell === baseAddr)
    : [];

  const addr = formatCell(virtualRow, col);
  for (const c of changes) {
    if (c.tab !== snapshot.tab) continue;
    if (c.kind === "set") {
      const rect = parseA1Range(c.range);
      if (virtualRow >= rect.startRow && virtualRow < rect.endRow && col >= rect.startCol && col < rect.endCol) {
        if (!valueChange) beforeValue = value;
        const next = c.values[virtualRow - rect.startRow]?.[col - rect.startCol] ?? EMPTY_VALUE;
        value = next;
        formatted = formatCellValue(next);
        valueChange = c;
      }
    } else if (c.kind === "clear") {
      const rect = parseA1Range(c.range);
      if (virtualRow >= rect.startRow && virtualRow < rect.endRow && col >= rect.startCol && col < rect.endCol) {
        if (!valueChange) beforeValue = value;
        value = EMPTY_VALUE;
        formatted = "";
        valueChange = c;
      }
    } else if (c.kind === "note") {
      if (c.cell === addr) {
        note = c.note;
        noteChange = c;
      }
    } else if (c.kind === "comment") {
      if (c.cell === addr) commentChange = c;
    } else if (c.kind === "format") {
      const rect = parseA1Range(c.range);
      if (virtualRow >= rect.startRow && virtualRow < rect.endRow && col >= rect.startCol && col < rect.endCol) {
        format = mergeFormat(format, c.format);
        formatChange = c;
      }
    }
  }

  return { base, value, formatted, note, format, valueChange, beforeValue, noteChange, formatChange, comments, commentChange };
}

export function mergeFormat(base: CellFormat, patch: CellFormat): CellFormat {
  const out: CellFormat = { ...base };
  if (patch.bold !== undefined) out.bold = patch.bold;
  if (patch.italic !== undefined) out.italic = patch.italic;
  if (patch.numberFormat !== undefined) out.numberFormat = patch.numberFormat;
  if (patch.fill !== undefined) out.fill = patch.fill;
  return out;
}

/** Collects all active virtual cells touched by a pending change, for UI selection and highlighting. */
export function changeTouchedAddresses(change: Change, sheet: GoogleSheet): string[] {
  switch (change.kind) {
    case "set":
    case "clear":
    case "format":
      return rectCells(parseA1Range(change.range)).map((c) => c.address);
    case "note":
    case "comment":
      return [change.cell];
    case "reply":
    case "resolveComment":
      return change.cell ? [change.cell] : [];
    case "insertRows": {
      const startCol = sheet.snapshot?.range.startCol ?? 0;
      return [formatCell(change.atRow - 1, startCol)];
    }
    case "deleteRows": {
      const startCol = sheet.snapshot?.range.startCol ?? 0;
      return [formatCell(Math.max(0, change.startRow - 1), startCol)];
    }
  }
}

/** Extracts the minimal bounding rect of non-empty/changed cells in the active tab for compact rendering. */
export function visibleGridBounds(snapshot: Snapshot, grid: ProjectedGrid, changes: Change[]): GridRect {
  let maxRow = snapshot.range.startRow;
  let maxCol = snapshot.range.startCol;

  for (const addr of Object.keys(snapshot.cells)) {
    const c = parseCell(addr);
    maxRow = Math.max(maxRow, c.row);
    maxCol = Math.max(maxCol, c.col);
  }
  for (const c of changes) {
    if (c.tab !== snapshot.tab) continue;
    if (c.kind === "set" || c.kind === "clear" || c.kind === "format") {
      const r = parseA1Range(c.range);
      maxRow = Math.max(maxRow, r.endRow - 1);
      maxCol = Math.max(maxCol, r.endCol - 1);
    } else if (c.kind === "note" || c.kind === "comment") {
      const p = parseCell(c.cell);
      maxRow = Math.max(maxRow, p.row);
      maxCol = Math.max(maxCol, p.col);
    } else if (c.kind === "insertRows") {
      maxRow = Math.max(maxRow, c.atRow + c.count - 1);
    } else if (c.kind === "deleteRows") {
      maxRow = Math.max(maxRow, c.startRow + c.count - 1);
    }
  }

  // Show a comfortable margin of blank rows/columns beyond data, capped to window bounds (plus any inserted rows).
  const insertedTotal = changes
    .filter((c): c is InsertRowsChange => c.tab === snapshot.tab && c.kind === "insertRows")
    .reduce((sum, c) => sum + c.count, 0);
  const endRow = Math.min(Math.max(maxRow + 6, snapshot.range.startRow + 15), Math.max(snapshot.range.endRow + insertedTotal, maxRow + 2));
  const endCol = Math.min(Math.max(maxCol + 4, snapshot.range.startCol + 8), Math.max(snapshot.range.endCol, maxCol + 1));

  return {
    startRow: snapshot.range.startRow,
    endRow: Math.min(endRow, grid.activeRows.length),
    startCol: snapshot.range.startCol,
    endCol,
  };
}

export function changeSummary(change: Change): string {
  switch (change.kind) {
    case "set": {
      const rect = parseA1Range(change.range);
      if (rect.endRow - rect.startRow === 1 && rect.endCol - rect.startCol === 1) {
        const val = formatCellValue(change.values[0]?.[0] ?? EMPTY_VALUE);
        return `Set ${change.range} to ${val === "" ? "(empty)" : val}`;
      }
      return `Set ${change.range} (${rect.endRow - rect.startRow}×${rect.endCol - rect.startCol})`;
    }
    case "clear":
      return `Clear ${change.range}`;
    case "note":
      return change.note ? `Note on ${change.cell}` : `Remove note on ${change.cell}`;
    case "format": {
      const parts: string[] = [];
      if (change.format.bold !== undefined) parts.push(change.format.bold ? "bold" : "unbold");
      if (change.format.italic !== undefined) parts.push(change.format.italic ? "italic" : "unitalic");
      if (change.format.numberFormat !== undefined) {
        parts.push(change.format.numberFormat ? `format ${change.format.numberFormat.pattern ?? change.format.numberFormat.type}` : "clear number format");
      }
      if (change.format.fill !== undefined) parts.push(change.format.fill ? `fill ${change.format.fill}` : "clear fill");
      return `Format ${change.range}: ${parts.join(", ")}`;
    }
    case "insertRows":
      return `Insert ${change.count === 1 ? "1 row" : `${change.count} rows`} at row ${change.atRow}`;
    case "deleteRows":
      return `Delete ${change.count === 1 ? `row ${change.startRow}` : `rows ${change.startRow}–${change.startRow + change.count - 1}`}`;
    case "comment":
      return `Comment on ${change.cell}`;
    case "reply":
      return `Reply to comment${change.cell ? ` on ${change.cell}` : ""}`;
    case "resolveComment":
      return `${change.resolved ? "Resolve" : "Reopen"} comment${change.cell ? ` on ${change.cell}` : ""}`;
  }
}

export function isRowChange(change: Change): change is InsertRowsChange | DeleteRowsChange {
  return change.kind === "insertRows" || change.kind === "deleteRows";
}
