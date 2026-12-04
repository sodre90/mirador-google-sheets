import { formatCell, parseA1Range, parseCell, rectCells } from "./a1.ts";
import { hexToRgb, type GoogleExtendedValue } from "./convert.ts";
import {
  EMPTY_VALUE,
  cellValuesEqual,
  formatCellValue,
  numberFormatsEqual,
  type CellFormat,
  type CellValue,
  type Change,
  type GoogleSheet,
  type Snapshot,
} from "./document.ts";
import { baseCellAt, projectGrid, rowOriginKey, type RowOrigin } from "./grid.ts";

export interface PushPlan {
  requests: unknown[];
  sent: string[];
  problems: Record<string, string>;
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

function rowValuesAtBase(snapshot: Snapshot, baseRow: number): Record<string, CellValue> {
  const out: Record<string, CellValue> = {};
  for (const [addr, cell] of Object.entries(snapshot.cells)) {
    const p = parseCell(addr);
    if (p.row === baseRow && cell.input.kind !== "empty") out[addr] = cell.input;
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
    }

    if (conflict) problems[c.id] = conflict;
    else eligibleCellChanges.push(c);
  }

  // Phase 3: simulate the exact subset of row ops being sent so every updateCells uses exact post-row-op coordinates.
  const requests: unknown[] = [];
  const sent: string[] = [];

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
      sent.push(c.id);
    } else if (c.kind === "deleteRows") {
      const baseRows = grid.deleteTargets.get(c.id) ?? [];
      if (baseRows.length === 0) continue;
      const liveIndices = baseRows
        .map((br) => liveRows.findIndex((o) => o.kind === "base" && o.baseRow === br))
        .filter((i) => i !== -1)
        .sort((a, b) => a - b);
      // Group contiguous ranges and delete from bottom to top so indices don't shift mid-delete.
      const runs: Array<{ start: number; end: number }> = [];
      for (const idx of liveIndices) {
        const last = runs[runs.length - 1];
        if (last && idx === last.end) last.end = idx + 1;
        else runs.push({ start: idx, end: idx + 1 });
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

  for (const c of eligibleCellChanges) {
    if (c.kind === "set") {
      const rect = parseA1Range(c.range);
      // Emit row-by-row (or merged contiguous rows) using exact post-row-op indices.
      for (let r = rect.startRow; r < rect.endRow; r++) {
        const rowValues = c.values[r - rect.startRow]!.map((v) => ({ userEnteredValue: toExtendedValue(v) }));
        requests.push({
          updateCells: {
            start: { sheetId: fresh.sheetId, rowIndex: targetRowFor(r), columnIndex: rect.startCol },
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
        const rowValues = Array.from({ length: colCount }, () => ({ userEnteredValue: {} }));
        requests.push({
          updateCells: {
            start: { sheetId: fresh.sheetId, rowIndex: targetRowFor(r), columnIndex: rect.startCol },
            rows: [{ values: rowValues }],
            fields: "userEnteredValue",
          },
        });
      }
      sent.push(c.id);
    } else if (c.kind === "note") {
      const p = parseCell(c.cell);
      requests.push({
        updateCells: {
          start: { sheetId: fresh.sheetId, rowIndex: targetRowFor(p.row), columnIndex: p.col },
          rows: [{ values: [{ note: c.note ?? "" }] }],
          fields: "note",
        },
      });
      sent.push(c.id);
    } else if (c.kind === "format") {
      const rect = parseA1Range(c.range);
      const colCount = rect.endCol - rect.startCol;
      const cellFormat: Record<string, unknown> = {};
      const fieldPaths: string[] = [];

      const textFormat: Record<string, unknown> = {};
      if (c.format.bold !== undefined) {
        textFormat.bold = c.format.bold;
        fieldPaths.push("userEnteredFormat.textFormat.bold");
      }
      if (c.format.italic !== undefined) {
        textFormat.italic = c.format.italic;
        fieldPaths.push("userEnteredFormat.textFormat.italic");
      }
      if (Object.keys(textFormat).length > 0) cellFormat.textFormat = textFormat;

      if (c.format.numberFormat !== undefined) {
        if (c.format.numberFormat === null) {
          cellFormat.numberFormat = { type: "NUMBER_FORMAT_TYPE_UNSPECIFIED" };
        } else {
          cellFormat.numberFormat = c.format.numberFormat;
        }
        fieldPaths.push("userEnteredFormat.numberFormat");
      }

      if (c.format.fill !== undefined) {
        if (c.format.fill === null) {
          cellFormat.backgroundColorStyle = { rgbColor: { red: 1, green: 1, blue: 1 } };
        } else {
          cellFormat.backgroundColorStyle = { rgbColor: hexToRgb(c.format.fill) };
        }
        fieldPaths.push("userEnteredFormat.backgroundColorStyle");
      }

      for (let r = rect.startRow; r < rect.endRow; r++) {
        const rowValues = Array.from({ length: colCount }, () => ({ userEnteredFormat: cellFormat }));
        requests.push({
          updateCells: {
            start: { sheetId: fresh.sheetId, rowIndex: targetRowFor(r), columnIndex: rect.startCol },
            rows: [{ values: rowValues }],
            fields: fieldPaths.join(","),
          },
        });
      }
      sent.push(c.id);
    }
  }

  return { requests, sent, problems };
}
