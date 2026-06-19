import { describe, expect, test } from "vitest";
import {
  getCsvValueKind,
  isMissingCsvValue,
  normalizeCsvValue,
  parseBooleanString,
  parseDateString,
  parseNumericString,
  truncateString,
  valueForDistinct,
} from "./values.ts";

describe("CSV value helpers", () => {
  test("detects missing values", () => {
    expect(isMissingCsvValue(null)).toBe(true);
    expect(isMissingCsvValue(undefined)).toBe(true);
    expect(isMissingCsvValue("   ")).toBe(true);
    expect(isMissingCsvValue("0")).toBe(false);
  });

  test("parses common scalar strings", () => {
    expect(parseNumericString("₹1,250.50")).toBe(1250.5);
    expect(parseNumericString("(1,250.50)")).toBe(-1250.5);
    expect(parseNumericString("15%")).toBe(0.15);
    expect(parseNumericString("not a number")).toBeNull();

    expect(parseBooleanString("yes")).toBe(true);
    expect(parseBooleanString("N")).toBe(false);
    expect(parseBooleanString("active")).toBeNull();

    expect(parseDateString("2026-01-02")?.toISOString()).toBe(
      "2026-01-02T00:00:00.000Z",
    );
    expect(parseDateString("20260102")).toBeNull();
  });

  test("classifies CSV values before normalization", () => {
    expect(getCsvValueKind("")).toBe("blank");
    expect(getCsvValueKind("true")).toBe("boolean");
    expect(getCsvValueKind("1,200")).toBe("number");
    expect(getCsvValueKind("2026-01-02")).toBe("date");
    expect(getCsvValueKind("Customer 1")).toBe("string");
  });

  test("normalizes values for JSON-safe samples and distinct tracking", () => {
    expect(normalizeCsvValue("", "text", 20)).toBeNull();
    expect(normalizeCsvValue("yes", "boolean", 20)).toBe(true);
    expect(normalizeCsvValue("42.5", "decimal", 20)).toBe(42.5);
    expect(normalizeCsvValue("2026-01-02", "date", 20)).toBe(
      "2026-01-02T00:00:00.000Z",
    );
    expect(truncateString("abcdefghijkl", 5)).toBe(
      "abcde...[truncated 7 chars]",
    );
    expect(valueForDistinct("2026-01-02", "date", 20)).toBe(
      "2026-01-02T00:00:00.000Z",
    );
  });
});
