import { describe, expect, test } from "vitest";
import {
  createCsvColumnAccumulator,
  finalizeCsvColumnMetadata,
  roundRatio,
  updateCsvColumnAccumulator,
} from "./columns.ts";
import { DEFAULT_CSV_OPTIONS } from "./options.ts";

describe("CSV column profiling", () => {
  test("profiles numeric columns with summary statistics", () => {
    const accumulator = createCsvColumnAccumulator(1, "Amount", "Amount", false);

    for (const value of ["10", "-5", "0", "15.5"]) {
      updateCsvColumnAccumulator(accumulator, value, DEFAULT_CSV_OPTIONS);
    }

    expect(finalizeCsvColumnMetadata(accumulator, 4, DEFAULT_CSV_OPTIONS)).toMatchObject({
      inferredType: "decimal",
      semanticHints: ["currency"],
      nonEmptyCount: 4,
      missingCount: 0,
      completeness: 1,
      numeric: {
        count: 4,
        min: -5,
        max: 15.5,
        sum: 20.5,
        zeroCount: 1,
        negativeCount: 1,
        positiveCount: 2,
        integerCount: 3,
      },
    });
  });

  test("profiles categorical columns with semantic hints and sparse data", () => {
    const accumulator = createCsvColumnAccumulator(2, "Region", "Region", false);

    for (const value of ["Kathmandu", "Pokhara", "Kathmandu", ""]) {
      updateCsvColumnAccumulator(accumulator, value, DEFAULT_CSV_OPTIONS);
    }

    const metadata = finalizeCsvColumnMetadata(accumulator, 4, DEFAULT_CSV_OPTIONS);

    expect(metadata).toMatchObject({
      inferredType: "categorical",
      nonEmptyCount: 3,
      missingCount: 1,
      completeness: 0.75,
      unique: {
        count: 2,
        ratio: 0.666667,
      },
    });
    expect(metadata.semanticHints).toEqual(
      expect.arrayContaining(["geospatial", "categorical", "sparse"]),
    );
  });

  test("classifies mostly typed columns as mixed when enough values disagree", () => {
    const accumulator = createCsvColumnAccumulator(3, "Reading", "Reading", false);

    for (let index = 1; index <= 20; index += 1) {
      updateCsvColumnAccumulator(accumulator, String(index), DEFAULT_CSV_OPTIONS);
    }

    for (const value of ["bad-a", "bad-b", "bad-c", "bad-d", "bad-e"]) {
      updateCsvColumnAccumulator(accumulator, value, DEFAULT_CSV_OPTIONS);
    }

    expect(
      finalizeCsvColumnMetadata(accumulator, 25, DEFAULT_CSV_OPTIONS).inferredType,
    ).toBe("mixed");
  });

  test("rounds ratios safely", () => {
    expect(roundRatio(1, 3)).toBe(0.333333);
    expect(roundRatio(1, 0)).toBe(0);
  });
});
