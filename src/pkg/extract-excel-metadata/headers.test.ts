import { describe, expect, test } from "vitest";
import ExcelJS from "exceljs";
import { DEFAULT_OPTIONS } from "./options.ts";
import {
  buildColumnKeys,
  detectHeader,
  extractRawHeaders,
  findDuplicateHeaders,
} from "./headers.ts";

function worksheetFromRows(rows: unknown[][]): ExcelJS.Worksheet {
  const workbook = new ExcelJS.Workbook();
  const worksheet = workbook.addWorksheet("Fixture");

  rows.forEach((row) => worksheet.addRow(row));

  return worksheet;
}

describe("header detection helpers", () => {
  test("builds stable column keys from messy headers", () => {
    expect(
      buildColumnKeys(["Order ID", "Order ID", "", "Discount %", "   "]),
    ).toEqual(["Order_ID", "Order_ID_2", "Column3", "Discount", "Column5"]);
  });

  test("finds duplicate headers case-insensitively while ignoring blanks", () => {
    expect(findDuplicateHeaders(["ID", "id", " Id ", ""])).toEqual([
      {
        header: "ID",
        occurrences: 3,
        columnIndexes: [1, 2, 3],
      },
    ]);
  });

  test("detects title rows and returns raw header text", () => {
    const worksheet = worksheetFromRows([
      ["People export"],
      ["Order ID", "Amount", "Created At"],
      ["INV-1", 25, new Date("2026-01-01T00:00:00.000Z")],
      ["INV-2", 40, new Date("2026-01-02T00:00:00.000Z")],
    ]);

    const header = detectHeader(worksheet, {
      ...DEFAULT_OPTIONS,
      maxHeaderSearchRows: 5,
    });

    expect(header).toMatchObject({
      rowNumber: 2,
      dataStartRow: 3,
      hasHeader: true,
      detectionMethod: "auto",
    });
    expect(header.confidence).toBeGreaterThan(0.55);
    expect(extractRawHeaders(worksheet, 2, worksheet.columnCount)).toEqual([
      "Order ID",
      "Amount",
      "Created At",
    ]);
  });

  test("supports sheets with no header row", () => {
    const worksheet = worksheetFromRows([
      ["A", 1],
      ["B", 2],
    ]);

    expect(detectHeader(worksheet, { ...DEFAULT_OPTIONS, headerRow: null })).toEqual(
      {
        rowNumber: null,
        dataStartRow: 1,
        hasHeader: false,
        confidence: 0,
        detectionMethod: "none",
        searchedRows: 0,
        blankHeaderCount: 0,
        duplicateHeaders: [],
      },
    );
  });
});
