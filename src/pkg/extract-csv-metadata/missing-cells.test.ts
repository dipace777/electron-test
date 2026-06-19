import { describe, expect, test } from "vitest";
import { collectCsvMissingCellsFromRows } from "./missing-cells.ts";
import type { CsvMetadata } from "./types.ts";

describe("CSV missing cell collection", () => {
  test("collects missing cells from headed CSV rows", () => {
    expect(
      collectCsvMissingCellsFromRows(
        [
          ["Invoice ID", "Amount"],
          ["INV-1", "10"],
          ["", "20"],
          ["INV-3"],
        ],
        metadata(true),
      ),
    ).toEqual([
      {
        address: "Invoice_ID3",
        rowNumber: 3,
        columnKey: "Invoice_ID",
        header: "Invoice ID",
      },
      {
        address: "Amount4",
        rowNumber: 4,
        columnKey: "Amount",
        header: "Amount",
      },
    ]);
  });

  test("uses row one as data for headerless CSV rows", () => {
    expect(
      collectCsvMissingCellsFromRows(
        [
          ["A", ""],
          ["", "20"],
        ],
        metadata(false),
      ).map((cell) => cell.rowNumber),
    ).toEqual([1, 2]);
  });
});

function metadata(hasHeader: boolean): CsvMetadata {
  return {
    header: {
      hasHeader,
      dataStartRow: hasHeader ? 2 : 1,
    },
    columns: [
      {
        index: 1,
        columnKey: "Invoice_ID",
        header: "Invoice ID",
      },
      {
        index: 2,
        columnKey: "Amount",
        header: "Amount",
      },
    ],
  } as CsvMetadata;
}
