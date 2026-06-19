import { describe, expect, test } from "vitest";
import {
  getValueKind,
  isMissingValue,
  normalizeExcelValue,
  parseBooleanString,
  parseDateString,
  parseNumericString,
  truncateString,
} from "./values.ts";

describe("Excel value helpers", () => {
  test("normalizes ExcelJS cell values into JSON-safe metadata values", () => {
    expect(truncateString("abcdef", 3)).toBe("abc...[truncated 3 chars]");
    expect(normalizeExcelValue("abcdef", 3)).toBe(
      "abc...[truncated 3 chars]",
    );
    expect(normalizeExcelValue(new Date("2026-01-01T00:00:00.000Z"), 10)).toBe(
      "2026-01-01T00:00:00.000Z",
    );
    expect(normalizeExcelValue({ formula: "A1+B1", result: 12 }, 10)).toEqual({
      formula: "A1+B1",
      result: 12,
    });
    expect(
      normalizeExcelValue(
        {
          text: "Example Site",
          hyperlink: "https://example.com",
          tooltip: "Open Example",
        },
        7,
      ),
    ).toEqual({
      text: "Example...[truncated 5 chars]",
      hyperlink: "https://example.com",
      tooltip: "Open Ex...[truncated 5 chars]",
    });
  });

  test("parses common numeric, date, and boolean string forms", () => {
    expect(parseNumericString("$1,250.50")).toBe(1250.5);
    expect(parseNumericString("(100)")).toBe(-100);
    expect(parseNumericString("12.5%")).toBe(0.125);
    expect(parseNumericString("INV-2026-0001")).toBeNull();

    expect(parseDateString("2026-06-19")).toBeInstanceOf(Date);
    expect(parseDateString("Jun 19, 2026")).toBeInstanceOf(Date);
    expect(parseDateString("INV-2026-0001")).toBeNull();

    expect(parseBooleanString("yes")).toBe(true);
    expect(parseBooleanString("N")).toBe(false);
    expect(parseBooleanString("maybe")).toBeNull();
  });

  test("classifies missing and native Excel value kinds", () => {
    expect(isMissingValue(null)).toBe(true);
    expect(isMissingValue("   ")).toBe(true);
    expect(isMissingValue({ text: "", hyperlink: "" })).toBe(true);
    expect(isMissingValue("0")).toBe(false);

    expect(getValueKind(null)).toBe("blank");
    expect(getValueKind(10)).toBe("number");
    expect(getValueKind("text")).toBe("string");
    expect(getValueKind(true)).toBe("boolean");
    expect(getValueKind(new Date("2026-01-01T00:00:00.000Z"))).toBe("date");
    expect(getValueKind({ formula: "A1+B1", result: 12 })).toBe("formula");
    expect(getValueKind({ text: "Docs", hyperlink: "https://example.com" })).toBe(
      "hyperlink",
    );
    expect(getValueKind({ richText: [{ text: "Hello" }] })).toBe("richText");
    expect(getValueKind({ error: "#N/A" })).toBe("error");
  });
});
