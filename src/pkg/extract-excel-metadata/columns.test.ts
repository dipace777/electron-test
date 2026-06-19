import { describe, expect, test } from "vitest";
import ExcelJS from "exceljs";
import {
  createColumnAccumulator,
  finalizeColumnMetadata,
  updateColumnAccumulator,
} from "./columns.ts";
import { DEFAULT_OPTIONS } from "./options.ts";
import type { ExcelColumnMetadata, NormalizedOptions } from "./types.ts";
import { observeCell } from "./values.ts";

function profileSingleColumn(
  header: string,
  values: unknown[],
  options: NormalizedOptions = DEFAULT_OPTIONS,
): ExcelColumnMetadata {
  const workbook = new ExcelJS.Workbook();
  const worksheet = workbook.addWorksheet("Profile");
  const accumulator = createColumnAccumulator(worksheet, 1, header, header, false);

  worksheet.addRow([header]);
  values.forEach((value) => worksheet.addRow([value]));

  for (let rowNumber = 2; rowNumber <= values.length + 1; rowNumber += 1) {
    const cell = worksheet.getRow(rowNumber).getCell(1);

    updateColumnAccumulator(
      accumulator,
      cell,
      observeCell(cell, options.maxTextPreviewLength),
      options,
    );
  }

  return finalizeColumnMetadata(accumulator, values.length, options);
}

describe("column profiling helpers", () => {
  test("profiles numeric columns including currency-like strings", () => {
    const metadata = profileSingleColumn("Amount", [100, -5, "$10.50"], {
      ...DEFAULT_OPTIONS,
      maxDistinctValues: 10,
      maxTopValues: 5,
    });

    expect(metadata.inferredType).toBe("decimal");
    expect(metadata.semanticHints).toContain("currency");
    expect(metadata.numeric).toMatchObject({
      count: 3,
      min: -5,
      max: 100,
      sum: 105.5,
      zeroCount: 0,
      negativeCount: 1,
      positiveCount: 2,
      integerCount: 2,
    });
    expect(metadata.nativeTypeCounts.string).toBe(1);
  });

  test("profiles boolean columns across native and string values", () => {
    const metadata = profileSingleColumn("Active", [true, false, "yes", "no"]);

    expect(metadata.inferredType).toBe("boolean");
    expect(metadata.boolean).toEqual({
      trueCount: 2,
      falseCount: 2,
    });
  });

  test("keeps long text previews bounded and descriptive", () => {
    const metadata = profileSingleColumn("Notes", ["short", "extra long note"], {
      ...DEFAULT_OPTIONS,
      maxTextPreviewLength: 5,
    });

    expect(metadata.semanticHints).toContain("free_text");
    expect(metadata.text).toMatchObject({
      count: 2,
      minLength: 5,
      maxLength: 15,
      longestValuePreview: "extra...[truncated 10 chars]",
    });
  });

  test("tracks fully empty profiled columns", () => {
    const metadata = profileSingleColumn("Empty", [null, "", undefined]);

    expect(metadata.inferredType).toBe("empty");
    expect(metadata.nonEmptyCount).toBe(0);
    expect(metadata.missingCount).toBe(3);
    expect(metadata.completeness).toBe(0);
  });
});
