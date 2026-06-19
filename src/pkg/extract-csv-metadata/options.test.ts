import { describe, expect, test } from "vitest";
import { DEFAULT_CSV_OPTIONS, normalizeCsvOptions } from "./options.ts";

describe("CSV option normalization", () => {
  test("applies defaults", () => {
    expect(normalizeCsvOptions()).toEqual(DEFAULT_CSV_OPTIONS);
  });

  test("normalizes numeric bounds without dropping valid options", () => {
    expect(
      normalizeCsvOptions({
        firstRows: -2,
        lastRows: 2.9,
        scanRows: 3.8,
        maxDistinctValues: 0,
        maxTopValues: Number.NaN,
        maxTextPreviewLength: 10.2,
        skipEmptyLines: false,
      }),
    ).toMatchObject({
      firstRows: 0,
      lastRows: 2,
      scanRows: 3,
      maxDistinctValues: 1,
      maxTopValues: DEFAULT_CSV_OPTIONS.maxTopValues,
      maxTextPreviewLength: 10,
      skipEmptyLines: false,
    });
  });

  test("preserves all-row scanning and explicit delimiters", () => {
    expect(normalizeCsvOptions({ delimiter: "\t", scanRows: "all" })).toMatchObject(
      {
        delimiter: "\t",
        scanRows: "all",
      },
    );
  });
});
