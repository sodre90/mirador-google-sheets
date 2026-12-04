import { describe, expect, test } from "bun:test";
import {
  colToIndex,
  formatCell,
  formatQualifiedRange,
  formatRect,
  indexToCol,
  parseA1Range,
  parseCell,
  rectCells,
} from "../shared/a1.ts";

describe("A1 utilities", () => {
  test("converts column letters and indices", () => {
    expect(colToIndex("A")).toBe(0);
    expect(colToIndex("Z")).toBe(25);
    expect(colToIndex("AA")).toBe(26);
    expect(colToIndex("AZ")).toBe(51);
    expect(colToIndex("BA")).toBe(52);
    expect(indexToCol(0)).toBe("A");
    expect(indexToCol(25)).toBe("Z");
    expect(indexToCol(26)).toBe("AA");
    expect(indexToCol(51)).toBe("AZ");
    expect(indexToCol(52)).toBe("BA");
  });

  test("parses and formats cells and ranges", () => {
    expect(parseCell("b4")).toEqual({ row: 3, col: 1 });
    expect(formatCell(3, 1)).toBe("B4");
    expect(parseA1Range("B2")).toEqual({ startRow: 1, endRow: 2, startCol: 1, endCol: 2 });
    expect(parseA1Range("C5:A2")).toEqual({ startRow: 1, endRow: 5, startCol: 0, endCol: 3 });
    expect(formatRect(parseA1Range("B2"))).toBe("B2");
    expect(formatRect(parseA1Range("C5:A2"))).toBe("A2:C5");
    expect(rectCells(parseA1Range("A1:B2")).map((c) => c.address)).toEqual(["A1", "B1", "A2", "B2"]);
  });

  test("formats qualified tab ranges with Sheets quoting rules", () => {
    expect(formatQualifiedRange(null, "a1:z10")).toBe("A1:Z10");
    expect(formatQualifiedRange("Budget", "A1:D5")).toBe("Budget!A1:D5");
    expect(formatQualifiedRange("Q4 Budget", "A1:D5")).toBe("'Q4 Budget'!A1:D5");
    expect(formatQualifiedRange("Ana's Sheet", "A1:B2")).toBe("'Ana''s Sheet'!A1:B2");
    expect(formatQualifiedRange("Q1", "A1:B2")).toBe("'Q1'!A1:B2");
  });

  test("rejects malformed cell references", () => {
    expect(() => parseCell("A0")).toThrow();
    expect(() => parseCell("123")).toThrow();
    expect(() => parseA1Range("A1:B2:C3")).toThrow();
  });
});
