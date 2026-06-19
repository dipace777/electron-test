import { describe, expect, test } from "vitest";
import ExcelJS from "exceljs";
import { DEFAULT_OPTIONS } from "./options.ts";
import {
  buildStructureMetadata,
  getHiddenColumnCount,
  getHiddenRowCount,
  getMergedRanges,
  getTopLeftCell,
  getWorksheetDimensions,
  inferTableDataRowCount,
} from "./structure.ts";

function createStructuredWorksheet(): ExcelJS.Worksheet {
  const workbook = new ExcelJS.Workbook();
  const worksheet = workbook.addWorksheet("Structure", {
    views: [{ state: "frozen", xSplit: 1, ySplit: 1 }],
  });

  worksheet.getCell("A1").value = "Quarterly export";
  worksheet.mergeCells("A1:B1");
  worksheet.addTable({
    name: "StructureTable",
    displayName: "StructureTable",
    ref: "A2",
    headerRow: true,
    totalsRow: false,
    columns: [{ name: "Name" }, { name: "Amount" }],
    rows: [
      ["Alpha", 10],
      ["Beta", 20],
    ],
  });
  worksheet.getRow(3).hidden = true;
  worksheet.getColumn(2).hidden = true;

  return worksheet;
}

describe("worksheet structure helpers", () => {
  test("extracts dimensions and visible structural features", () => {
    const worksheet = createStructuredWorksheet();
    const dimensions = getWorksheetDimensions(worksheet);
    const structure = buildStructureMetadata(worksheet, DEFAULT_OPTIONS);

    expect(dimensions.usedRange).toBe("A1:B4");
    expect(getHiddenRowCount(worksheet)).toBe(1);
    expect(getHiddenColumnCount(worksheet)).toBe(1);
    expect(getMergedRanges(worksheet)).toContain("A1:B1");
    expect(structure.frozenPanes).toHaveLength(1);
    expect(structure.mergedRangeCount).toBe(1);
    expect(structure.tableCount).toBe(1);
    expect(structure.tables[0]).toMatchObject({
      name: "StructureTable",
      displayName: "StructureTable",
      ref: "A2",
      headerRow: true,
      totalsRow: false,
      columnCount: 2,
      rowCount: 2,
      columns: ["Name", "Amount"],
    });
  });

  test("infers table ranges from addresses", () => {
    expect(getTopLeftCell("C5:D10")).toBe("C5");
    expect(getTopLeftCell(undefined)).toBeUndefined();
    expect(inferTableDataRowCount("A2:D8", true, true)).toBe(5);
    expect(inferTableDataRowCount("A2:D8", false, false)).toBe(7);
    expect(inferTableDataRowCount(undefined, true, false)).toBeUndefined();
  });
});
