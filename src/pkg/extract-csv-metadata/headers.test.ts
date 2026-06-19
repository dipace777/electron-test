import { describe, expect, test } from "vitest";
import {
  buildColumnKeys,
  buildCsvHeaderMetadata,
  buildHeaders,
  findDuplicateHeaders,
  sanitizeColumnKey,
} from "./headers.ts";

describe("CSV header helpers", () => {
  test("builds header metadata for headed and headerless CSV files", () => {
    expect(buildCsvHeaderMetadata(["Name", "", "Name"], true, ",", "\n")).toEqual({
      hasHeader: true,
      rowNumber: 1,
      dataStartRow: 2,
      delimiter: ",",
      linebreak: "\n",
      blankHeaderCount: 1,
      duplicateHeaders: [
        {
          header: "Name",
          occurrences: 2,
          columnIndexes: [1, 3],
        },
      ],
    });

    expect(buildCsvHeaderMetadata(["", ""], false, "\t", "\r\n")).toMatchObject({
      hasHeader: false,
      rowNumber: null,
      dataStartRow: 1,
      delimiter: "\t",
      linebreak: "\r\n",
    });
  });

  test("normalizes raw headers and generated headers", () => {
    expect(buildHeaders(["A", "B"], 3, true)).toEqual({
      rawHeaders: ["A", "B", ""],
      headers: ["A", "B", ""],
    });

    expect(buildHeaders(["ignored"], 2, false)).toEqual({
      rawHeaders: ["", ""],
      headers: ["Column1", "Column2"],
    });
  });

  test("creates stable, unique column keys", () => {
    expect(sanitizeColumnKey(" Discount % ")).toBe("Discount");
    expect(buildColumnKeys(["Name", "Name", "", "Invoice ID"])).toEqual([
      "Name",
      "Name_2",
      "Column3",
      "Invoice_ID",
    ]);
  });

  test("finds duplicate headers case-insensitively and ignores blanks", () => {
    expect(findDuplicateHeaders(["Name", " name ", "", "NAME"])).toEqual([
      {
        header: "Name",
        occurrences: 3,
        columnIndexes: [1, 2, 4],
      },
    ]);
  });
});
