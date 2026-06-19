import { describe, expect, test } from "vitest";
import ExcelJS from "exceljs";
import { DEFAULT_OPTIONS } from "./options.ts";
import { buildRowData, buildSampleRows } from "./sampling.ts";

function createSampleWorksheet(): ExcelJS.Worksheet {
  const workbook = new ExcelJS.Workbook();
  const worksheet = workbook.addWorksheet("Samples");

  worksheet.addRows([
    ["ID", "Text"],
    ["A", "alpha"],
    ["B", "beta"],
    ["C", "gamma"],
    ["D", "delta"],
  ]);

  return worksheet;
}

describe("row sampling helpers", () => {
  test("builds JSON-safe row data for configured column keys", () => {
    const worksheet = createSampleWorksheet();

    expect(
      buildRowData(worksheet, ["id", "text"], 2, {
        ...DEFAULT_OPTIONS,
        maxTextPreviewLength: 4,
      }),
    ).toEqual({
      id: "A",
      text: "alph...[truncated 1 chars]",
    });
  });

  test("combines first and last row samples without duplicating overlap", () => {
    const worksheet = createSampleWorksheet();
    const samples = buildSampleRows(
      worksheet,
      ["id", "text"],
      2,
      2,
      2,
      DEFAULT_OPTIONS,
    );

    expect(samples.firstRows).toEqual([
      { id: "A", text: "alpha" },
      { id: "B", text: "beta" },
    ]);
    expect(samples.lastRows).toEqual([
      { id: "C", text: "gamma" },
      { id: "D", text: "delta" },
    ]);
    expect(samples.sampleRows.map((row) => row.rowNumber)).toEqual([2, 3, 4, 5]);
  });
});
