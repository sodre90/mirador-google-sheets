import { formatCell, parseA1Range, parseCell, rectCells } from "./a1.ts";
import { hexToRgb, type GoogleExtendedValue } from "./convert.ts";
import {
  EMPTY_VALUE,
  cellValuesEqual,
  formatCellValue,
  numberFormatsEqual,
  type CellFormat,
  type CellSnapshot,
  type CellValue,
  type Change,
  type GoogleSheet,
  type LastSend,
  type SentCellUndo,
  type SentRowUndo,
  type Snapshot,
} from "./document.ts";
import { baseCellAt, projectGrid, rowOriginKey, type RowOrigin } from "./grid.ts";

export interface PushPlan {
  requests: unknown[];
  sent: string[];
  problems: Record<string, string>;
  lastSend: LastSend | null;
}

export interface UndoSendPlan {
  requests: unknown[];
  restoredCells: number;
  restoredRowOps: number;
  skipped: string[];
}

function toExtendedValue(v: CellValue): GoogleExtendedValue {
  switch (v.kind) {
    case "empty":
      return {};
    case "string":
      return { stringValue: v.value };
    case "number":
      return { numberValue: v.value };
    case "bool":
      return { boolValue: v.value };
    case "formula":
      return { formulaValue: v.formula };
  }
}

function formatToUpdateCellsPayload(fmt: CellFormat): { userEnteredFormat: Record<string, unknown>; fields: string[] } {
  const cellFormat: Record<string, unknown> = {};
  const fields: string[] = [];

  const textFormat: Record<string, unknown> = {};
  if (fmt.bold !== undefined) {
    textFormat.bold = fmt.bold;
    fields.push("userEnteredFormat.textFormat.bold");
  }
  if (fmt.italic !== undefined) {
    textFormat.italic = fmt.italic;
    fields.push("userEnteredFormat.textFormat.italic");
  }
  if (Object.keys(textFormat).length > 0) cellFormat.textFormat = textFormat;

  if (fmt.numberFormat !== undefined) {
    if (fmt.numberFormat === null) {
      cellFormat.numberFormat = { type: "NUMBER_FORMAT_TYPE_UNSPECIFIED" };
    } else {
      cellFormat.numberFormat = fmt.numberFormat;
    }
    fields.push("userEnteredFormat.numberFormat");
  }

  if (fmt.fill !== undefined) {
    if (fmt.fill === null) {
      cellFormat.backgroundColorStyle = { rgbColor: { red: 1, green: 1, blue: 1 } };
    } else {
      cellFormat.backgroundColorStyle = { rgbColor: hexToRgb(fmt.fill) };
    }
    fields.push("userEnteredFormat.backgroundColorStyle");
  }

  return { userEnteredFormat: cellFormat, fields };
}

function rowValuesAtBase(snapshot: Snapshot, baseRow: number): Record<string, CellValue> {
  const out: Record<string, CellValue> = {};
  for (const [addr, cell] of Object.entries(snapshot.cells)) {
    const p = parseCell(addr);
    if (p.row === baseRow && cell.input.kind !== "empty") out[addr] = cell.input;
  }
  return out;
}

function rowSnapshotsAtBase(snapshot: Snapshot, baseRow: number): Record<number, CellSnapshot> {
  const out: Record<number, CellSnapshot> = {};
  for (const [addr, cell] of Object.entries(snapshot.cells)) {
    const p = parseCell(addr);
    if (p.row === baseRow) out[p.col] = structuredClone(cell);
  }
  return out;
}

function formatDiffers(expected: CellFormat, actual: CellFormat): string | null {
  if (expected.bold !== undefined && Boolean(actual.bold) !== expected.bold) return "bold formatting changed";
  if (expected.italic !== undefined && Boolean(actual.italic) !== expected.italic) return "italic formatting changed";
  if (expected.numberFormat !== undefined && !numberFormatsEqual(actual.numberFormat, expected.numberFormat)) return "number format changed";
  if (expected.fill !== undefined && (actual.fill ?? null) !== expected.fill) return "fill colour changed";
  return null;
}

/**
 * Verifies every approved change against a freshly pulled snapshot, keeps conflicted changes pending with a note,
 * and compiles all safe approved changes into one ordered `spreadsheets.batchUpdate` request list:
 * row inserts/deletes first, then `updateCells` for values, notes, and formats.
 * Also captures a `LastSend` record so the user can undo the send if nobody changed those cells since.
 */
export function planPush(document: GoogleSheet, fresh: Snapshot): PushPlan {
  const snapshot = document.snapshot;
  if (!snapshot) throw new Error("Cannot plan send without a pulled snapshot.");

  const grid = projectGrid(snapshot, document.changes);
  const approved = document.changes.filter((c) => c.approved && c.tab === fresh.tab);
  const problems: Record<string, string> = {};
  const eligibleRowChanges: Change[] = [];
  const eligibleCellChanges: Change[] = [];

  // Phase 1: check row ops first so cell ops inside inserted rows know whether their insertRows is going through.
  const sendingInsertIds = new Set<string>();
  for (const c of approved) {
    if (c.kind === "insertRows") {
      let conflict: string | null = null;
      if (c.anchorRow !== null) {
        const baseRow = c.anchorRow - 1;
        const freshVals = rowValuesAtBase(fresh, baseRow);
        for (const [addr, expected] of Object.entries(c.anchorBefore)) {
          const actual = freshVals[addr] ?? EMPTY_VALUE;
          if (!cellValuesEqual(expected, actual)) {
            conflict = `Row ${c.anchorRow} changed in Google Sheets (${addr} is now "${formatCellValue(actual)}" instead of "${formatCellValue(expected)}").`;
            break;
          }
        }
      }
      if (conflict) {
        problems[c.id] = conflict;
      } else {
        eligibleRowChanges.push(c);
        sendingInsertIds.add(c.id);
      }
    } else if (c.kind === "deleteRows") {
      const baseRows = grid.deleteTargets.get(c.id) ?? [];
      let conflict: string | null = null;
      const checkedAddrs = new Set<string>();
      for (const [addr, expected] of Object.entries(c.before)) {
        checkedAddrs.add(addr);
        const p = parseCell(addr);
        const actual = baseCellAt(fresh, p.row, p.col)?.input ?? EMPTY_VALUE;
        if (!cellValuesEqual(expected, actual)) {
          conflict = `${addr} changed in Google Sheets (now "${formatCellValue(actual)}" instead of "${formatCellValue(expected)}").`;
          break;
        }
      }
      if (!conflict) {
        for (const baseRow of baseRows) {
          const freshVals = rowValuesAtBase(fresh, baseRow);
          for (const [addr, actual] of Object.entries(freshVals)) {
            if (!checkedAddrs.has(addr) && actual.kind !== "empty") {
              conflict = `Row ${baseRow + 1} gained new content in ${addr} ("${formatCellValue(actual)}") in Google Sheets.`;
              break;
            }
          }
          if (conflict) break;
        }
      }
      if (conflict) problems[c.id] = conflict;
      else eligibleRowChanges.push(c);
    }
  }

  // Phase 2: check cell/note/format changes against `fresh` using their baseRow origin.
  for (const c of approved) {
    if (c.kind === "insertRows" || c.kind === "deleteRows") continue;
    let conflict: string | null = null;

    if (c.kind === "set" || c.kind === "clear") {
      const rect = parseA1Range(c.range);
      for (const { row, col, address } of rectCells(rect)) {
        const origin = grid.activeRows[row];
        if (!origin) {
          conflict = `Cell ${address} is outside the sheet.`;
          break;
        }
        if (origin.kind === "inserted") {
          if (!sendingInsertIds.has(origin.byChangeId)) {
            conflict = `Depends on row insert ${origin.byChangeId}, which isn't being sent.`;
            break;
          }
        } else {
          const expected = c.before[address] ?? EMPTY_VALUE;
          const actual = baseCellAt(fresh, origin.baseRow, col)?.input ?? EMPTY_VALUE;
          if (!cellValuesEqual(expected, actual)) {
            const liveAddr = formatCell(origin.baseRow, col);
            conflict = `${liveAddr} changed in Google Sheets (now "${formatCellValue(actual) || "(empty)"}" instead of "${formatCellValue(expected) || "(empty)"}").`;
            break;
          }
        }
      }
    } else if (c.kind === "note") {
      const p = parseCell(c.cell);
      const origin = grid.activeRows[p.row];
      if (!origin) {
        conflict = `Cell ${c.cell} is outside the sheet.`;
      } else if (origin.kind === "inserted") {
        if (!sendingInsertIds.has(origin.byChangeId)) {
          conflict = `Depends on row insert ${origin.byChangeId}, which isn't being sent.`;
        }
      } else {
        const actualNote = baseCellAt(fresh, origin.baseRow, p.col)?.note ?? null;
        if (actualNote !== c.before) {
          conflict = `Note on ${formatCell(origin.baseRow, p.col)} changed in Google Sheets since you last read it.`;
        }
      }
    } else if (c.kind === "format") {
      const rect = parseA1Range(c.range);
      for (const { row, col, address } of rectCells(rect)) {
        const origin = grid.activeRows[row];
        if (!origin) {
          conflict = `Cell ${address} is outside the sheet.`;
          break;
        }
        if (origin.kind === "inserted") {
          if (!sendingInsertIds.has(origin.byChangeId)) {
            conflict = `Depends on row insert ${origin.byChangeId}, which isn't being sent.`;
            break;
          }
        } else {
          const expectedFmt = c.before[address] ?? {};
          const actualFmt = baseCellAt(fresh, origin.baseRow, col)?.format ?? {};
          const diff = formatDiffers(expectedFmt, actualFmt);
          if (diff) {
            conflict = `${formatCell(origin.baseRow, col)} ${diff} in Google Sheets since you last read it.`;
            break;
          }
        }
      }
    } else if (c.kind === "comment") {
      const p = parseCell(c.cell);
      const origin = grid.activeRows[p.row];
      if (!origin) {
        conflict = `Cell ${c.cell} is outside the sheet.`;
      } else if (origin.kind === "inserted" && !sendingInsertIds.has(origin.byChangeId)) {
        conflict = `Depends on row insert ${origin.byChangeId}, which isn't being sent.`;
      }
    } else if (c.kind === "reply" || c.kind === "resolveComment") {
      const thread = (fresh.comments ?? []).find((t) => t.commentId === c.commentId);
      if (!thread) {
        conflict = `Comment thread ${c.commentId} no longer exists in Google Sheets.`;
      }
    }

    if (conflict) problems[c.id] = conflict;
    else eligibleCellChanges.push(c);
  }

  // Phase 3: simulate the exact subset of row ops being sent so every updateCells uses exact post-row-op coordinates.
  const requests: unknown[] = [];
  const sent: string[] = [];
  const rowOpsUndo: SentRowUndo[] = [];

  const simCount = Math.max(grid.activeRows.length + 10, fresh.range.endRow + 10);
  const liveRows: RowOrigin[] = [];
  for (let r = 0; r < simCount; r++) liveRows.push({ kind: "base", baseRow: r });

  for (const c of eligibleRowChanges) {
    if (c.kind === "insertRows") {
      const anchor = grid.insertAnchors.get(c.id);
      let insertIdx = c.atRow - 1;
      if (anchor?.beforeOrigin) {
        const found = liveRows.findIndex((o) => rowOriginKey(o) === rowOriginKey(anchor.beforeOrigin!));
        if (found !== -1) insertIdx = found;
      }
      insertIdx = Math.max(0, Math.min(insertIdx, liveRows.length));
      const inserted: RowOrigin[] = [];
      for (let k = 0; k < c.count; k++) inserted.push({ kind: "inserted", byChangeId: c.id, offset: k });
      liveRows.splice(insertIdx, 0, ...inserted);
      requests.push({
        insertDimension: {
          range: {
            sheetId: fresh.sheetId,
            dimension: "ROWS",
            startIndex: insertIdx,
            endIndex: insertIdx + c.count,
          },
          inheritFromBefore: insertIdx > 0,
        },
      });
      rowOpsUndo.push({ kind: "insertRows", startIndex: insertIdx, count: c.count });
      sent.push(c.id);
    } else if (c.kind === "deleteRows") {
      const baseRows = grid.deleteTargets.get(c.id) ?? [];
      if (baseRows.length === 0) continue;
      const liveIndices = baseRows
        .map((br) => ({ baseRow: br, liveIdx: liveRows.findIndex((o) => o.kind === "base" && o.baseRow === br) }))
        .filter((x) => x.liveIdx !== -1)
        .sort((a, b) => a.liveIdx - b.liveIdx);

      const runs: Array<{ start: number; end: number; baseRows: number[] }> = [];
      for (const item of liveIndices) {
        const last = runs[runs.length - 1];
        if (last && item.liveIdx === last.end) {
          last.end = item.liveIdx + 1;
          last.baseRows.push(item.baseRow);
        } else {
          runs.push({ start: item.liveIdx, end: item.liveIdx + 1, baseRows: [item.baseRow] });
        }
      }
      for (const run of runs.reverse()) {
        liveRows.splice(run.start, run.end - run.start);
        requests.push({
          deleteDimension: {
            range: {
              sheetId: fresh.sheetId,
              dimension: "ROWS",
              startIndex: run.start,
              endIndex: run.end,
            },
          },
        });
        rowOpsUndo.push({
          kind: "deleteRows",
          startIndex: run.start,
          count: run.end - run.start,
          deletedRows: run.baseRows.map((br) => rowSnapshotsAtBase(fresh, br)),
        });
      }
      sent.push(c.id);
    }
  }

  const finalRowByOrigin = new Map<string, number>();
  liveRows.forEach((origin, idx) => finalRowByOrigin.set(rowOriginKey(origin), idx));

  const targetRowFor = (virtualRow: number): number => {
    const origin = grid.activeRows[virtualRow];
    if (!origin) return virtualRow;
    const mapped = finalRowByOrigin.get(rowOriginKey(origin));
    return mapped !== undefined ? mapped : virtualRow;
  };

  // Track overwritten cell state keyed by "row:col" (post-row-op coordinates) for Undo last send.
  const undoCellMap = new Map<string, SentCellUndo>();
  const undoEntryFor = (postRow: number, col: number): SentCellUndo => {
    const key = `${postRow}:${col}`;
    let entry = undoCellMap.get(key);
    if (!entry) {
      entry = { row: postRow, col };
      undoCellMap.set(key, entry);
    }
    return entry;
  };

  const preSendCellAtVirtual = (virtualRow: number, col: number): CellSnapshot | null => {
    const origin = grid.activeRows[virtualRow];
    if (!origin || origin.kind !== "base") return null;
    return baseCellAt(fresh, origin.baseRow, col);
  };

  for (const c of eligibleCellChanges) {
    if (c.kind === "set") {
      const rect = parseA1Range(c.range);
      for (let r = rect.startRow; r < rect.endRow; r++) {
        const postRow = targetRowFor(r);
        const rowValues = c.values[r - rect.startRow]!.map((v, colOffset) => {
          const col = rect.startCol + colOffset;
          const entry = undoEntryFor(postRow, col);
          if (!entry.value) {
            const pre = preSendCellAtVirtual(r, col)?.input ?? EMPTY_VALUE;
            entry.value = { before: pre, after: v };
          } else {
            entry.value.after = v;
          }
          return { userEnteredValue: toExtendedValue(v) };
        });
        requests.push({
          updateCells: {
            start: { sheetId: fresh.sheetId, rowIndex: postRow, columnIndex: rect.startCol },
            rows: [{ values: rowValues }],
            fields: "userEnteredValue",
          },
        });
      }
      sent.push(c.id);
    } else if (c.kind === "clear") {
      const rect = parseA1Range(c.range);
      const colCount = rect.endCol - rect.startCol;
      for (let r = rect.startRow; r < rect.endRow; r++) {
        const postRow = targetRowFor(r);
        const rowValues = Array.from({ length: colCount }, (_, colOffset) => {
          const col = rect.startCol + colOffset;
          const entry = undoEntryFor(postRow, col);
          if (!entry.value) {
            const pre = preSendCellAtVirtual(r, col)?.input ?? EMPTY_VALUE;
            entry.value = { before: pre, after: EMPTY_VALUE };
          } else {
            entry.value.after = EMPTY_VALUE;
          }
          return { userEnteredValue: {} };
        });
        requests.push({
          updateCells: {
            start: { sheetId: fresh.sheetId, rowIndex: postRow, columnIndex: rect.startCol },
            rows: [{ values: rowValues }],
            fields: "userEnteredValue",
          },
        });
      }
      sent.push(c.id);
    } else if (c.kind === "note") {
      const p = parseCell(c.cell);
      const postRow = targetRowFor(p.row);
      const entry = undoEntryFor(postRow, p.col);
      if (!entry.note) {
        const pre = preSendCellAtVirtual(p.row, p.col)?.note ?? null;
        entry.note = { before: pre, after: c.note };
      } else {
        entry.note.after = c.note;
      }
      requests.push({
        updateCells: {
          start: { sheetId: fresh.sheetId, rowIndex: postRow, columnIndex: p.col },
          rows: [{ values: [{ note: c.note ?? "" }] }],
          fields: "note",
        },
      });
      sent.push(c.id);
    } else if (c.kind === "format") {
      const rect = parseA1Range(c.range);
      const colCount = rect.endCol - rect.startCol;
      const { userEnteredFormat, fields } = formatToUpdateCellsPayload(c.format);

      for (let r = rect.startRow; r < rect.endRow; r++) {
        const postRow = targetRowFor(r);
        for (let colOffset = 0; colOffset < colCount; colOffset++) {
          const col = rect.startCol + colOffset;
          const entry = undoEntryFor(postRow, col);
          const preFmt = preSendCellAtVirtual(r, col)?.format ?? {};
          if (!entry.format) entry.format = { before: {}, after: {} };
          if (c.format.bold !== undefined) {
            if (entry.format.before.bold === undefined) entry.format.before.bold = Boolean(preFmt.bold);
            entry.format.after.bold = c.format.bold;
          }
          if (c.format.italic !== undefined) {
            if (entry.format.before.italic === undefined) entry.format.before.italic = Boolean(preFmt.italic);
            entry.format.after.italic = c.format.italic;
          }
          if (c.format.numberFormat !== undefined) {
            if (entry.format.before.numberFormat === undefined) entry.format.before.numberFormat = preFmt.numberFormat ?? null;
            entry.format.after.numberFormat = c.format.numberFormat;
          }
          if (c.format.fill !== undefined) {
            if (entry.format.before.fill === undefined) entry.format.before.fill = preFmt.fill ?? null;
            entry.format.after.fill = c.format.fill;
          }
        }
        const rowValues = Array.from({ length: colCount }, () => ({ userEnteredFormat }));
        requests.push({
          updateCells: {
            start: { sheetId: fresh.sheetId, rowIndex: postRow, columnIndex: rect.startCol },
            rows: [{ values: rowValues }],
            fields: fields.join(","),
          },
        });
      }
      sent.push(c.id);
    } else if (c.kind === "comment") {
      const p = parseCell(c.cell);
      const postRow = targetRowFor(p.row);
      requests.push({
        insertComment: {
          content: c.content,
          coordinate: { sheetId: fresh.sheetId, rowIndex: postRow, columnIndex: p.col },
          ...(c.assignee ? { assigneeEmailAddress: c.assignee } : {}),
        },
      });
      sent.push(c.id);
    } else if (c.kind === "reply") {
      requests.push({
        addCommentReply: {
          commentId: c.commentId,
          post: { content: c.content },
        },
      });
      sent.push(c.id);
    } else if (c.kind === "resolveComment") {
      requests.push({
        addCommentReply: {
          commentId: c.commentId,
          post: { commentAction: c.resolved ? "RESOLVE" : "REOPEN" },
        },
      });
      sent.push(c.id);
    }
  }

  const hasUndoableData = undoCellMap.size > 0 || rowOpsUndo.length > 0;
  const lastSend: LastSend | null =
    sent.length > 0 && hasUndoableData
      ? {
          sentAt: Date.now(),
          sheetId: fresh.sheetId,
          tab: fresh.tab,
          count: sent.length,
          summary: `${sent.length} change${sent.length === 1 ? "" : "s"} on ${fresh.tab}`,
          cells: [...undoCellMap.values()],
          rowOps: rowOpsUndo,
        }
      : null;

  return { requests, sent, problems, lastSend };
}

/**
 * Builds the `spreadsheets.batchUpdate` requests to undo `lastSend`, checking every touched cell (and any inserted
 * rows) against `fresh` so nothing a collaborator edited since the send is overwritten.
 */
export function planUndoSend(lastSend: LastSend, fresh: Snapshot): UndoSendPlan {
  if (fresh.tab !== lastSend.tab) {
    throw new Error(`Switch back to tab "${lastSend.tab}" before undoing the last send.`);
  }

  const skipped: string[] = [];
  const requests: unknown[] = [];

  // Identify post-send row ranges that were inserted by lastSend (if we delete them back, we first verify nobody else edited them).
  const insertedRowSet = new Set<number>();
  for (const ro of lastSend.rowOps) {
    if (ro.kind === "insertRows") {
      for (let r = ro.startIndex; r < ro.startIndex + ro.count; r++) insertedRowSet.add(r);
    }
  }

  // Verify every cell recorded in lastSend still matches what we sent.
  const safeCells: SentCellUndo[] = [];
  const cellByKey = new Map<string, SentCellUndo>();
  for (const cell of lastSend.cells) {
    cellByKey.set(`${cell.row}:${cell.col}`, cell);
    const addr = formatCell(cell.row, cell.col);
    const actual = baseCellAt(fresh, cell.row, cell.col);
    let conflict: string | null = null;

    if (cell.value) {
      const actualVal = actual?.input ?? EMPTY_VALUE;
      if (!cellValuesEqual(actualVal, cell.value.after)) {
        conflict = `${addr} changed since the send (now "${formatCellValue(actualVal) || "(empty)"}")`;
      }
    }
    if (!conflict && cell.note) {
      const actualNote = actual?.note ?? null;
      if (actualNote !== cell.note.after) {
        conflict = `note on ${addr} changed since the send`;
      }
    }
    if (!conflict && cell.format) {
      const diff = formatDiffers(cell.format.after, actual?.format ?? {});
      if (diff) conflict = `${addr} ${diff} since the send`;
    }

    if (conflict) skipped.push(conflict);
    else safeCells.push(cell);
  }

  // Also check that no collaborator added unexpected content into any newly inserted rows before deleting them back.
  let rowOpsBlocked = false;
  if (lastSend.rowOps.length > 0) {
    if (skipped.length > 0) {
      rowOpsBlocked = true;
    } else {
      for (const r of insertedRowSet) {
        for (const [addr, snap] of Object.entries(fresh.cells)) {
          const p = parseCell(addr);
          if (p.row !== r) continue;
          const recorded = cellByKey.get(`${p.row}:${p.col}`);
          if (!recorded && (snap.input.kind !== "empty" || snap.note)) {
            skipped.push(`inserted row ${r + 1} gained new content in ${addr} since the send`);
            rowOpsBlocked = true;
          }
        }
      }
    }
  }

  // Emit updateCells restoring non-conflicting cells (skip cells inside inserted rows that are about to be deleted).
  let restoredCells = 0;
  for (const cell of safeCells) {
    if (!rowOpsBlocked && insertedRowSet.has(cell.row)) continue;

    const cellData: Record<string, unknown> = {};
    const fields: string[] = [];

    if (cell.value) {
      cellData.userEnteredValue = toExtendedValue(cell.value.before);
      fields.push("userEnteredValue");
    }
    if (cell.note) {
      cellData.note = cell.note.before ?? "";
      fields.push("note");
    }
    if (cell.format) {
      const { userEnteredFormat, fields: fmtFields } = formatToUpdateCellsPayload(cell.format.before);
      if (fmtFields.length > 0) {
        cellData.userEnteredFormat = userEnteredFormat;
        fields.push(...fmtFields);
      }
    }

    if (fields.length > 0) {
      requests.push({
        updateCells: {
          start: { sheetId: lastSend.sheetId, rowIndex: cell.row, columnIndex: cell.col },
          rows: [{ values: [cellData] }],
          fields: fields.join(","),
        },
      });
      restoredCells++;
    }
  }

  // Undo row operations in reverse order when no cell/row conflict blocks them.
  let restoredRowOps = 0;
  if (!rowOpsBlocked) {
    for (const ro of [...lastSend.rowOps].reverse()) {
      if (ro.kind === "insertRows") {
        requests.push({
          deleteDimension: {
            range: {
              sheetId: lastSend.sheetId,
              dimension: "ROWS",
              startIndex: ro.startIndex,
              endIndex: ro.startIndex + ro.count,
            },
          },
        });
        restoredRowOps++;
      } else if (ro.kind === "deleteRows") {
        requests.push({
          insertDimension: {
            range: {
              sheetId: lastSend.sheetId,
              dimension: "ROWS",
              startIndex: ro.startIndex,
              endIndex: ro.startIndex + ro.count,
            },
            inheritFromBefore: ro.startIndex > 0,
          },
        });
        // Restore every saved cell (value, note, format) on the re-inserted rows.
        const savedRows = ro.deletedRows ?? [];
        for (let rOffset = 0; rOffset < savedRows.length; rOffset++) {
          const rowCells = savedRows[rOffset]!;
          for (const [colStr, snap] of Object.entries(rowCells)) {
            const col = Number(colStr);
            const cellData: Record<string, unknown> = {};
            const fields: string[] = [];
            if (snap.input.kind !== "empty") {
              cellData.userEnteredValue = toExtendedValue(snap.input);
              fields.push("userEnteredValue");
            }
            if (snap.note) {
              cellData.note = snap.note;
              fields.push("note");
            }
            if (snap.format) {
              const { userEnteredFormat, fields: fmtFields } = formatToUpdateCellsPayload(snap.format);
              if (fmtFields.length > 0) {
                cellData.userEnteredFormat = userEnteredFormat;
                fields.push(...fmtFields);
              }
            }
            if (fields.length > 0) {
              requests.push({
                updateCells: {
                  start: { sheetId: lastSend.sheetId, rowIndex: ro.startIndex + rOffset, columnIndex: col },
                  rows: [{ values: [cellData] }],
                  fields: fields.join(","),
                },
              });
            }
          }
        }
        restoredRowOps++;
      }
    }
  }

  return { requests, restoredCells, restoredRowOps, skipped };
}
