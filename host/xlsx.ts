import ExcelJS from "exceljs";
import { basename } from "node:path";
import { formatCell, parseA1Range } from "../shared/a1.ts";
import { rgbToHex, type GoogleRgbColor } from "../shared/convert.ts";
import {
  EMPTY_VALUE,
  type CellDisplayStyle,
  type CellFormat,
  type CellSnapshot,
  type CellValue,
  type NumberFormat,
  type SheetWindow,
  type Snapshot,
  type TabMeta,
} from "../shared/document.ts";

function argbToHex(argb?: string): string | null {
  if (!argb) return null;
  const clean = argb.trim().toLowerCase();
  const hex = clean.length === 8 ? clean.slice(2) : clean.length === 6 ? clean : null;
  if (!hex || !/^[0-9a-f]{6}$/.test(hex) || hex === "ffffff" || hex === "000000") return null;
  return `#${hex}`;
}

function rgbToArgb(rgb?: GoogleRgbColor): string | null {
  const hex = rgbToHex(rgb);
  if (!hex) return null;
  return `FF${hex.slice(1).toUpperCase()}`;
}

function inferNumberFormat(pattern?: string): NumberFormat | undefined {
  if (!pattern || pattern === "General") return undefined;
  if (pattern.includes("$") || pattern.includes("€") || pattern.includes("£")) return { type: "CURRENCY", pattern };
  if (pattern.includes("%")) return { type: "PERCENT", pattern };
  if (/[ymd]/i.test(pattern) && !/[#0]/.test(pattern)) return { type: "DATE", pattern };
  return { type: "NUMBER", pattern };
}

function extractNote(note: ExcelJS.Cell["note"]): string | undefined {
  if (!note) return undefined;
  if (typeof note === "string") return note.trim() ? note : undefined;
  if (typeof note === "object" && Array.isArray(note.texts)) {
    const text = note.texts.map((t) => t.text ?? "").join("");
    return text.trim() ? text : undefined;
  }
  return undefined;
}

function extractCellValue(cell: ExcelJS.Cell): { input: CellValue; formatted: string } {
  const v = cell.value;
  if (v === null || v === undefined) return { input: EMPTY_VALUE, formatted: "" };
  if (typeof v === "number") return { input: { kind: "number", value: v }, formatted: cell.text || String(v) };
  if (typeof v === "boolean") return { input: { kind: "bool", value: v }, formatted: v ? "TRUE" : "FALSE" };
  if (typeof v === "string") return v === "" ? { input: EMPTY_VALUE, formatted: "" } : { input: { kind: "string", value: v }, formatted: v };
  if (v instanceof Date) {
    const iso = v.toISOString().slice(0, 10);
    return { input: { kind: "string", value: iso }, formatted: cell.text || iso };
  }
  if (typeof v === "object") {
    if ("formula" in v && typeof v.formula === "string") {
      const formula = v.formula.startsWith("=") ? v.formula : `=${v.formula}`;
      const result = "result" in v && v.result !== undefined && v.result !== null ? String(v.result) : formula;
      return { input: { kind: "formula", formula }, formatted: cell.text || result };
    }
    if ("richText" in v && Array.isArray(v.richText)) {
      const text = v.richText.map((part) => part.text ?? "").join("");
      return text === "" ? { input: EMPTY_VALUE, formatted: "" } : { input: { kind: "string", value: text }, formatted: text };
    }
    if ("text" in v && typeof v.text === "string") {
      return v.text === "" ? { input: EMPTY_VALUE, formatted: "" } : { input: { kind: "string", value: v.text }, formatted: v.text };
    }
  }
  const fallback = cell.text || String(v);
  return fallback === "" ? { input: EMPTY_VALUE, formatted: "" } : { input: { kind: "string", value: fallback }, formatted: fallback };
}

function extractFormat(cell: ExcelJS.Cell): CellFormat | undefined {
  const out: CellFormat = {};
  if (cell.font?.bold) out.bold = true;
  if (cell.font?.italic) out.italic = true;
  const nf = inferNumberFormat(cell.numFmt);
  if (nf) out.numberFormat = nf;
  if (cell.fill && cell.fill.type === "pattern" && cell.fill.pattern === "solid") {
    const fill = argbToHex(cell.fill.fgColor?.argb);
    if (fill) out.fill = fill;
  }
  return Object.keys(out).length ? out : undefined;
}

function textArgbToHex(argb?: string): string | null {
  if (!argb) return null;
  const clean = argb.trim().toLowerCase();
  const hex = clean.length === 8 ? clean.slice(2) : clean.length === 6 ? clean : null;
  if (!hex || !/^[0-9a-f]{6}$/.test(hex) || hex === "000000") return null;
  return `#${hex}`;
}

function extractDisplay(cell: ExcelJS.Cell): CellDisplayStyle | undefined {
  const out: CellDisplayStyle = {};
  if (cell.font?.bold) out.bold = true;
  if (cell.font?.italic) out.italic = true;
  if (cell.font?.underline) out.underline = true;
  if (cell.font?.strike) out.strikethrough = true;
  if (cell.font?.size && cell.font.size !== 10 && cell.font.size !== 11) out.fontSize = cell.font.size;
  const color = textArgbToHex(cell.font?.color?.argb);
  if (color) out.color = color;
  if (cell.fill && cell.fill.type === "pattern" && cell.fill.pattern === "solid") {
    const fill = argbToHex(cell.fill.fgColor?.argb);
    if (fill) out.fill = fill;
  }
  if (cell.alignment?.wrapText) out.wrap = "WRAP";
  if (cell.alignment?.horizontal === "left") out.hAlign = "LEFT";
  else if (cell.alignment?.horizontal === "center") out.hAlign = "CENTER";
  else if (cell.alignment?.horizontal === "right") out.hAlign = "RIGHT";
  if (cell.alignment?.vertical === "top") out.vAlign = "TOP";
  else if (cell.alignment?.vertical === "middle") out.vAlign = "MIDDLE";
  else if (cell.alignment?.vertical === "bottom") out.vAlign = "BOTTOM";
  return Object.keys(out).length ? out : undefined;
}

export async function readXlsxSnapshot(absPath: string, window: SheetWindow, pulledAt: number, tabOverride?: string | null): Promise<Snapshot> {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(absPath);

  if (wb.worksheets.length === 0) {
    throw new Error(`Workbook "${basename(absPath)}" contains no worksheets.`);
  }

  const tabs: TabMeta[] = wb.worksheets.map((ws) => ({
    sheetId: ws.id,
    title: ws.name,
    rowCount: Math.max(ws.rowCount, 100),
    columnCount: Math.max(ws.columnCount, 26),
  }));

  const wantedTab = tabOverride !== undefined ? tabOverride : window.tab;
  const ws = wantedTab ? wb.getWorksheet(wantedTab) : wb.worksheets[0];
  if (!ws) {
    throw new Error(`Worksheet "${wantedTab}" not found in "${basename(absPath)}". Available tabs: ${tabs.map((t) => t.title).join(", ")}.`);
  }

  const rect = parseA1Range(window.range);
  const cells: Record<string, CellSnapshot> = {};
  const colWidths: Record<number, number> = {};
  const rowHeights: Record<number, number> = {};

  const maxColScan = Math.min(Math.max(ws.columnCount, 26), rect.endCol);
  for (let c0 = rect.startCol; c0 < maxColScan; c0++) {
    const col = ws.getColumn(c0 + 1);
    if (typeof col.width === "number" && col.width > 0) {
      colWidths[c0] = Math.round(col.width * 7.5 + 12);
    }
  }

  const maxRow = Math.min(ws.rowCount, rect.endRow);
  for (let r0 = rect.startRow; r0 < maxRow; r0++) {
    const row = ws.getRow(r0 + 1);
    if (typeof row.height === "number" && row.height > 0) {
      rowHeights[r0] = Math.round(row.height * 1.33);
    }
    const maxCol = Math.min(Math.max(row.cellCount, ws.columnCount), rect.endCol);
    for (let c0 = rect.startCol; c0 < maxCol; c0++) {
      const cell = row.getCell(c0 + 1);
      const { input, formatted } = extractCellValue(cell);
      const note = extractNote(cell.note);
      const format = extractFormat(cell);
      const display = extractDisplay(cell);
      const hasDropdown = cell.dataValidation?.type === "list";
      if (input.kind === "empty" && !note && !format && !display && !hasDropdown) continue;
      const snap: CellSnapshot = { input, formatted };
      if (note) snap.note = note;
      if (format) snap.format = format;
      if (display) snap.display = display;
      if (hasDropdown) snap.hasDropdown = true;
      cells[formatCell(r0, c0)] = snap;
    }
  }

  const merges = (ws.model?.merges ?? []).map((rangeStr) => parseA1Range(rangeStr));
  const firstView = ws.views?.[0] as { state?: string; xSplit?: number; ySplit?: number } | undefined;
  const frozenRows = firstView?.state === "frozen" && typeof firstView.ySplit === "number" ? firstView.ySplit : 0;
  const frozenCols = firstView?.state === "frozen" && typeof firstView.xSplit === "number" ? firstView.xSplit : 0;

  return {
    title: basename(absPath),
    locale: null,
    account: "local file",
    pulledAt,
    tabs,
    sheetId: ws.id,
    tab: ws.name,
    range: rect,
    cells,
    comments: [],
    ...(merges.length > 0 ? { merges } : {}),
    ...(frozenRows > 0 ? { frozenRows } : {}),
    ...(frozenCols > 0 ? { frozenCols } : {}),
    ...(Object.keys(colWidths).length > 0 ? { colWidths } : {}),
    ...(Object.keys(rowHeights).length > 0 ? { rowHeights } : {}),
  };
}

interface BatchRequest {
  insertDimension?: { range: { dimension?: "ROWS" | "COLUMNS"; startIndex: number; endIndex: number } };
  deleteDimension?: { range: { dimension?: "ROWS" | "COLUMNS"; startIndex: number; endIndex: number } };
  updateCells?: {
    start: { rowIndex: number; columnIndex: number };
    rows: Array<{
      values: Array<{
        userEnteredValue?: {
          numberValue?: number;
          stringValue?: string;
          boolValue?: boolean;
          formulaValue?: string;
        };
        note?: string;
        userEnteredFormat?: {
          textFormat?: { bold?: boolean; italic?: boolean };
          numberFormat?: { type?: string; pattern?: string };
          backgroundColorStyle?: { rgbColor?: GoogleRgbColor };
        };
      }>;
    }>;
    fields: string;
  };
}

/** ExcelJS's `spliceRows` moves values and styles, but drops cell notes; preserve and shift them cleanly. */
function spliceRowsPreservingNotes(ws: ExcelJS.Worksheet, start1: number, deleteCount: number, insertCount: number) {
  const savedNotes: Array<{ row: number; col: number; note: string }> = [];
  ws.eachRow({ includeEmpty: true }, (row, rowNumber) => {
    row.eachCell({ includeEmpty: true }, (cell, colNumber) => {
      const note = extractNote(cell.note);
      if (note) {
        savedNotes.push({ row: rowNumber, col: colNumber, note });
        (cell as unknown as { _comment?: unknown })._comment = undefined;
      }
    });
  });

  const blanks = Array.from({ length: insertCount }, () => []);
  ws.spliceRows(start1, deleteCount, ...blanks);

  const delta = insertCount - deleteCount;
  for (const item of savedNotes) {
    if (item.row < start1) {
      ws.getRow(item.row).getCell(item.col).note = item.note;
    } else if (item.row >= start1 + deleteCount) {
      ws.getRow(item.row + delta).getCell(item.col).note = item.note;
    }
  }
}

/** Shifts columns right (insertCount > 0) or left (deleteCount > 0) across all rows, preserving values, styles, and notes. */
function spliceColsPreservingNotes(ws: ExcelJS.Worksheet, start1: number, deleteCount: number, insertCount: number) {
  const maxCol = Math.max(ws.columnCount, start1 + deleteCount);
  const delta = insertCount - deleteCount;

  ws.eachRow({ includeEmpty: false }, (row) => {
    const saved: Array<{ col: number; value: ExcelJS.CellValue; style: Partial<ExcelJS.Style>; note?: string }> = [];
    for (let c = start1; c <= maxCol; c++) {
      const cell = row.getCell(c);
      const note = extractNote(cell.note);
      if (cell.value !== null && cell.value !== undefined || note || cell.font?.bold || cell.font?.italic || cell.numFmt || cell.fill) {
        saved.push({ col: c, value: cell.value, style: structuredClone(cell.style), note });
      }
      cell.value = null;
      cell.style = {};
      (cell as unknown as { _comment?: unknown })._comment = undefined;
    }
    for (const item of saved) {
      if (item.col < start1 + deleteCount) continue;
      const target = row.getCell(item.col + delta);
      target.value = item.value;
      target.style = item.style;
      if (item.note) target.note = item.note;
    }
  });
}

/**
 * Applies the same batchUpdate request array produced by `planPush` / `planUndoSend` directly to a local `.xlsx` file.
 */
export async function applyBatchToXlsx(absPath: string, tabName: string, requests: unknown[]): Promise<void> {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(absPath);
  const ws = wb.getWorksheet(tabName) ?? wb.worksheets[0];
  if (!ws) throw new Error(`Worksheet "${tabName}" not found in "${basename(absPath)}".`);

  for (const raw of requests) {
    const req = raw as BatchRequest;
    if (req.insertDimension) {
      const { dimension, startIndex, endIndex } = req.insertDimension.range;
      if (dimension === "COLUMNS") spliceColsPreservingNotes(ws, startIndex + 1, 0, endIndex - startIndex);
      else spliceRowsPreservingNotes(ws, startIndex + 1, 0, endIndex - startIndex);
    } else if (req.deleteDimension) {
      const { dimension, startIndex, endIndex } = req.deleteDimension.range;
      if (dimension === "COLUMNS") spliceColsPreservingNotes(ws, startIndex + 1, endIndex - startIndex, 0);
      else spliceRowsPreservingNotes(ws, startIndex + 1, endIndex - startIndex, 0);
    } else if (req.updateCells) {
      const { start, rows, fields } = req.updateCells;
      const fieldSet = new Set(fields.split(",").map((f) => f.trim()));
      for (let rOff = 0; rOff < rows.length; rOff++) {
        const values = rows[rOff]?.values ?? [];
        for (let cOff = 0; cOff < values.length; cOff++) {
          const patch = values[cOff]!;
          const cell = ws.getRow(start.rowIndex + rOff + 1).getCell(start.columnIndex + cOff + 1);

          if (fieldSet.has("userEnteredValue")) {
            const v = patch.userEnteredValue;
            if (!v || (v.numberValue === undefined && v.stringValue === undefined && v.boolValue === undefined && v.formulaValue === undefined)) {
              cell.value = null;
            } else if (v.formulaValue !== undefined) {
              cell.value = { formula: v.formulaValue.replace(/^=/, "") };
            } else if (v.numberValue !== undefined) {
              cell.value = v.numberValue;
            } else if (v.boolValue !== undefined) {
              cell.value = v.boolValue;
            } else if (v.stringValue !== undefined) {
              cell.value = v.stringValue;
            }
          }

          if (fieldSet.has("note")) {
            if (patch.note) cell.note = patch.note;
            else (cell as unknown as { _comment?: unknown })._comment = undefined;
          }

          if (fieldSet.has("userEnteredFormat.textFormat.bold") || fieldSet.has("userEnteredFormat.textFormat.italic")) {
            const nextFont = { ...(cell.font ?? {}) };
            if (fieldSet.has("userEnteredFormat.textFormat.bold")) {
              nextFont.bold = Boolean(patch.userEnteredFormat?.textFormat?.bold);
            }
            if (fieldSet.has("userEnteredFormat.textFormat.italic")) {
              nextFont.italic = Boolean(patch.userEnteredFormat?.textFormat?.italic);
            }
            cell.font = nextFont;
          }

          if (fieldSet.has("userEnteredFormat.numberFormat")) {
            const nf = patch.userEnteredFormat?.numberFormat;
            if (!nf || nf.type === "NUMBER_FORMAT_TYPE_UNSPECIFIED") {
              cell.numFmt = "General";
            } else if (nf.pattern) {
              cell.numFmt = nf.pattern;
            }
          }

          if (fieldSet.has("userEnteredFormat.backgroundColorStyle")) {
            const argb = rgbToArgb(patch.userEnteredFormat?.backgroundColorStyle?.rgbColor);
            if (!argb) {
              cell.fill = { type: "pattern", pattern: "none" };
            } else {
              cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb } };
            }
          }
        }
      }
    }
  }

  await wb.xlsx.writeFile(absPath);
}
