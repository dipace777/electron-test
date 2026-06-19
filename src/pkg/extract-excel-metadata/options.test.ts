import { describe, expect, test } from "vitest";
import {
  DEFAULT_OPTIONS,
  normalizeOptions,
  toNonNegativeInteger,
  toPositiveInteger,
} from "./options.ts";

describe("metadata extraction options", () => {
  test("keeps legacy numeric row sampling arguments supported", () => {
    const options = normalizeOptions(2.9, 3.2);

    expect(options).toMatchObject({
      ...DEFAULT_OPTIONS,
      firstRows: 2,
      lastRows: 3,
    });
  });

  test("normalizes object options into safe scan limits", () => {
    const options = normalizeOptions(
      {
        firstRows: -1,
        lastRows: Number.NaN,
        headerRow: null,
        maxHeaderSearchRows: 0,
        scanRows: 0,
        maxDistinctValues: 2.7,
        maxTopValues: Number.POSITIVE_INFINITY,
        maxTextPreviewLength: 0,
        maxFormulaSamples: -10,
        maxIssueSamples: 2.2,
      },
      5,
    );

    expect(options).toMatchObject({
      firstRows: 0,
      lastRows: DEFAULT_OPTIONS.lastRows,
      headerRow: null,
      maxHeaderSearchRows: 1,
      scanRows: 1,
      maxDistinctValues: 2,
      maxTopValues: DEFAULT_OPTIONS.maxTopValues,
      maxTextPreviewLength: 1,
      maxFormulaSamples: 0,
      maxIssueSamples: 2,
    });
  });

  test("integer helpers apply fallbacks and bounds consistently", () => {
    expect(toNonNegativeInteger("4", 7)).toBe(7);
    expect(toNonNegativeInteger(-3.8, 7)).toBe(0);
    expect(toNonNegativeInteger(3.8, 7)).toBe(3);

    expect(toPositiveInteger(Number.POSITIVE_INFINITY, 9)).toBe(9);
    expect(toPositiveInteger(-3.8, 9)).toBe(1);
    expect(toPositiveInteger(3.8, 9)).toBe(3);
  });
});
