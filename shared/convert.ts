import { formatCell, parseA1Range, type GridRect } from "./a1.ts";
import {
  EMPTY_VALUE,
  type CellFormat,
  type CellSnapshot,
  type CellValue,
  type NumberFormat,
  type Snapshot,
  type TabMeta,
} from "./document.ts";

export const METADATA_FIELDS = "properties(title,locale),sheets.properties(sheetId,title,gridProperties)";
export const GRID_FIELDS =
  "properties(title,locale),sheets(properties(sheetId,title,gridProperties),data(startRow,startColumn,rowData.values(userEnteredValue,effectiveValue,formattedValue,note,userEnteredFormat(textFormat(bold,italic),numberFormat,backgroundColorStyle,backgroundColor))))";

export interface GoogleRgbColor {
  red?: number;
  green?: number;
  blue?: number;
}

export interface GoogleExtendedValue {
  numberValue?: number;
  stringValue?: string;
  boolValue?: boolean;
  formulaValue?: string;
}

export interface GoogleCellData {
  userEnteredValue?: GoogleExtendedValue;
  effectiveValue?: GoogleExtendedValue;
  formattedValue?: string;
  note?: string;
  userEnteredFormat?: {
    textFormat?: { bold?: boolean; italic?: boolean };
    numberFormat?: { type?: string; pattern?: string };
    backgroundColorStyle?: { rgbColor?: GoogleRgbColor };
    backgroundColor?: GoogleRgbColor;
  };
}

export interface GoogleSheetData {
  properties: {
    sheetId: number;
    title: string;
    gridProperties?: { rowCount?: number; columnCount?: number };
  };
  data?: Array<{
    startRow?: number;
    startColumn?: number;
    rowData?: Array<{ values?: GoogleCellData[] }>;
  }>;
}

export interface GoogleSpreadsheetResponse {
  spreadsheetId?: string;
  properties?: { title?: string; locale?: string };
  sheets?: GoogleSheetData[];
}

export function rgbToHex(rgb?: GoogleRgbColor): string | null {
  if (!rgb) return null;
  const r = Math.round((rgb.red ?? 0) * 255);
  const g = Math.round((rgb.green ?? 0) * 255);
  const b = Math.round((rgb.blue ?? 0) * 255);
  // Google Sheets uses pure white (#ffffff) as the default unstyled cell background.
  if (r === 255 && g === 255 && b === 255) return null;
  if (rgb.red === undefined && rgb.green === undefined && rgb.blue === undefined) return null;
  return `#${r.toString(16).padStart(2, "0")}${g.toString(16).padStart(2, "0")}${b.toString(16).padStart(2, "0")}`;
}

export function hexToRgb(hex: string): GoogleRgbColor {
  const clean = hex.replace(/^#/, "");
  return {
    red: parseInt(clean.slice(0, 2), 16) / 255,
    green: parseInt(clean.slice(2, 4), 16) / 255,
    blue: parseInt(clean.slice(4, 6), 16) / 255,
  };
}

function extendedToCellValue(v?: GoogleExtendedValue): CellValue {
  if (!v) return EMPTY_VALUE;
  if (v.formulaValue !== undefined) return { kind: "formula", formula: v.formulaValue };
  if (v.numberValue !== undefined) return { kind: "number", value: v.numberValue };
  if (v.boolValue !== undefined) return { kind: "bool", value: v.boolValue };
  if (v.stringValue !== undefined) return v.stringValue === "" ? EMPTY_VALUE : { kind: "string", value: v.stringValue };
  return EMPTY_VALUE;
}

function parseCellFormat(fmt?: GoogleCellData["userEnteredFormat"]): CellFormat | undefined {
  if (!fmt) return undefined;
  const out: CellFormat = {};
  if (fmt.textFormat?.bold) out.bold = true;
  if (fmt.textFormat?.italic) out.italic = true;
  if (fmt.numberFormat?.type && fmt.numberFormat.type !== "NUMBER_FORMAT_TYPE_UNSPECIFIED") {
    const nf: NumberFormat = { type: fmt.numberFormat.type };
    if (fmt.numberFormat.pattern) nf.pattern = fmt.numberFormat.pattern;
    out.numberFormat = nf;
  }
  const fill = rgbToHex(fmt.backgroundColorStyle?.rgbColor ?? fmt.backgroundColor);
  if (fill) out.fill = fill;
  return Object.keys(out).length ? out : undefined;
}

export function snapshotOf(
  gridResponse: GoogleSpreadsheetResponse,
  metadataResponse: GoogleSpreadsheetResponse | null,
  requestedRange: string,
  account: string,
  pulledAt: number,
): Snapshot {
  const title = gridResponse.properties?.title ?? metadataResponse?.properties?.title ?? "Untitled spreadsheet";
  const locale = gridResponse.properties?.locale ?? metadataResponse?.properties?.locale ?? null;

  const metaSheets = metadataResponse?.sheets ?? gridResponse.sheets ?? [];
  const tabs: TabMeta[] = metaSheets.map((s) => ({
    sheetId: s.properties.sheetId,
    title: s.properties.title,
    rowCount: s.properties.gridProperties?.rowCount ?? 1000,
    columnCount: s.properties.gridProperties?.columnCount ?? 26,
  }));

  const target = gridResponse.sheets?.[0];
  if (!target) throw new Error("Google Sheets returned no sheet data for the requested tab and range.");

  const rect: GridRect = parseA1Range(requestedRange);
  const cells: Record<string, CellSnapshot> = {};

  for (const grid of target.data ?? []) {
    const startRow = grid.startRow ?? rect.startRow;
    const startCol = grid.startColumn ?? rect.startCol;
    const rows = grid.rowData ?? [];
    for (let r = 0; r < rows.length; r++) {
      const values = rows[r]?.values ?? [];
      for (let c = 0; c < values.length; c++) {
        const cell = values[c];
        if (!cell) continue;
        const input = extendedToCellValue(cell.userEnteredValue);
        const note = cell.note ? cell.note : undefined;
        const format = parseCellFormat(cell.userEnteredFormat);
        const formatted = cell.formattedValue ?? (input.kind === "empty" ? "" : input.kind === "formula" ? input.formula : String(input.value));
        if (input.kind === "empty" && !note && !format) continue;
        const snap: CellSnapshot = { input, formatted };
        if (note) snap.note = note;
        if (format) snap.format = format;
        cells[formatCell(startRow + r, startCol + c)] = snap;
      }
    }
  }

  return {
    title,
    locale,
    account,
    pulledAt,
    tabs,
    sheetId: target.properties.sheetId,
    tab: target.properties.title,
    range: rect,
    cells,
  };
}
