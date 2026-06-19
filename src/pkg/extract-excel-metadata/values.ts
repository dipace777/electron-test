import type ExcelJS from "exceljs";
import type { CellObservation, JsonValue, MetadataValueKind } from "./types.ts";

export const VALUE_KINDS: MetadataValueKind[] = [
  "blank",
  "number",
  "string",
  "boolean",
  "date",
  "formula",
  "hyperlink",
  "richText",
  "error",
  "object",
];

/** Runtime-safe object guard for ExcelJS model fragments and cell values. */
export function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null && !Array.isArray(value);
}

export function dateToIso(value: unknown): string | undefined {
  return value instanceof Date && !Number.isNaN(value.getTime())
    ? value.toISOString()
    : undefined;
}

export function maybeString(value: unknown): string | undefined {
  return typeof value === "string" && value.trim() !== "" ? value : undefined;
}

export function truncateString(value: string, maxLength: number): string {
  if (value.length <= maxLength) {
    return value;
  }

  return `${value.slice(0, maxLength)}...[truncated ${value.length - maxLength} chars]`;
}

export function isCellErrorValue(value: unknown): value is ExcelJS.CellErrorValue {
  return isRecord(value) && typeof value.error === "string";
}

export function isFormulaValue(
  value: unknown,
): value is ExcelJS.CellFormulaValue | ExcelJS.CellSharedFormulaValue {
  return (
    isRecord(value) &&
    (typeof value.formula === "string" || typeof value.sharedFormula === "string")
  );
}

export function isHyperlinkValue(
  value: unknown,
): value is ExcelJS.CellHyperlinkValue {
  return (
    isRecord(value) &&
    typeof value.text === "string" &&
    typeof value.hyperlink === "string"
  );
}

export function isRichTextValue(
  value: unknown,
): value is ExcelJS.CellRichTextValue {
  return isRecord(value) && Array.isArray(value.richText);
}

export function richTextToString(value: ExcelJS.CellRichTextValue): string {
  return value.richText
    .map((segment) => (typeof segment.text === "string" ? segment.text : ""))
    .join("");
}

/** Converts arbitrary ExcelJS cell values into JSON-safe metadata values. */
export function normalizeExcelValue(
  value: unknown,
  maxTextLength: number,
): JsonValue {
  if (value === null || value === undefined) {
    return null;
  }

  if (typeof value === "string") {
    return truncateString(value, maxTextLength);
  }

  if (typeof value === "number") {
    return Number.isFinite(value) ? value : String(value);
  }

  if (typeof value === "boolean") {
    return value;
  }

  if (value instanceof Date) {
    return value.toISOString();
  }

  if (isCellErrorValue(value)) {
    return { error: value.error };
  }

  if (isFormulaValue(value)) {
    const result = isRecord(value) && "result" in value ? value.result : null;
    const sharedFormula =
      isRecord(value) && typeof value.sharedFormula === "string"
        ? value.sharedFormula
        : undefined;
    const formulaValue: Record<string, JsonValue> = {
      formula:
        typeof value.formula === "string"
          ? value.formula
          : String(sharedFormula),
      result: normalizeExcelValue(result, maxTextLength),
    };

    if (sharedFormula) {
      formulaValue.sharedFormula = sharedFormula;
    }

    return formulaValue;
  }

  if (isHyperlinkValue(value)) {
    const normalized: Record<string, JsonValue> = {
      text: truncateString(value.text, maxTextLength),
      hyperlink: value.hyperlink,
    };

    if (typeof value.tooltip === "string") {
      normalized.tooltip = truncateString(value.tooltip, maxTextLength);
    }

    return normalized;
  }

  if (isRichTextValue(value)) {
    return {
      text: truncateString(richTextToString(value), maxTextLength),
      richText: value.richText.map((segment) => ({
        text: truncateString(String(segment.text ?? ""), maxTextLength),
      })),
    };
  }

  if (Array.isArray(value)) {
    return value.map((entry) => normalizeExcelValue(entry, maxTextLength));
  }

  if (isRecord(value)) {
    return toJsonValue(value, maxTextLength);
  }

  return String(value);
}

export function toJsonValue(value: unknown, maxTextLength: number): JsonValue {
  if (value === null || value === undefined) {
    return null;
  }

  if (typeof value === "string") {
    return truncateString(value, maxTextLength);
  }

  if (typeof value === "number") {
    return Number.isFinite(value) ? value : String(value);
  }

  if (typeof value === "boolean") {
    return value;
  }

  if (value instanceof Date) {
    return value.toISOString();
  }

  if (Array.isArray(value)) {
    return value.map((entry) => toJsonValue(entry, maxTextLength));
  }

  if (isRecord(value)) {
    const output: Record<string, JsonValue> = {};

    for (const [key, entry] of Object.entries(value)) {
      if (entry === undefined || typeof entry === "function") {
        continue;
      }

      output[key] = toJsonValue(entry, maxTextLength);
    }

    return output;
  }

  return String(value);
}

/** Classifies a raw ExcelJS value by the native shape seen in the workbook. */
export function getValueKind(value: unknown): MetadataValueKind {
  if (isMissingValue(value)) {
    return "blank";
  }

  if (typeof value === "number") {
    return "number";
  }

  if (typeof value === "string") {
    return "string";
  }

  if (typeof value === "boolean") {
    return "boolean";
  }

  if (value instanceof Date) {
    return "date";
  }

  if (isFormulaValue(value)) {
    return "formula";
  }

  if (isHyperlinkValue(value)) {
    return "hyperlink";
  }

  if (isRichTextValue(value)) {
    return "richText";
  }

  if (isCellErrorValue(value)) {
    return "error";
  }

  return "object";
}

/** Treats nulls, empty strings, blank rich text, and empty hyperlinks as missing. */
export function isMissingValue(value: unknown): boolean {
  if (value === null || value === undefined) {
    return true;
  }

  if (typeof value === "string") {
    return value.trim() === "";
  }

  if (isRichTextValue(value)) {
    return richTextToString(value).trim() === "";
  }

  if (isHyperlinkValue(value)) {
    return value.text.trim() === "" && value.hyperlink.trim() === "";
  }

  return false;
}

/** Extracts a display-friendly scalar string for parsing, headers, and profiling. */
export function extractScalarText(value: unknown): string | null {
  if (value === null || value === undefined) {
    return null;
  }

  if (typeof value === "string") {
    return value;
  }

  if (typeof value === "number" || typeof value === "boolean") {
    return String(value);
  }

  if (value instanceof Date) {
    return value.toISOString();
  }

  if (isCellErrorValue(value)) {
    return value.error;
  }

  if (isHyperlinkValue(value)) {
    return value.text || value.hyperlink;
  }

  if (isRichTextValue(value)) {
    return richTextToString(value);
  }

  if (isFormulaValue(value)) {
    if (isRecord(value) && "result" in value) {
      return extractScalarText(value.result);
    }

    return typeof value.formula === "string"
      ? value.formula
      : isRecord(value) && typeof value.sharedFormula === "string"
        ? value.sharedFormula
        : null;
  }

  return null;
}

export function extractHeaderText(cell: ExcelJS.Cell): string {
  const scalar = extractScalarText(cell.value);
  const text = scalar ?? cell.text;
  return text == null ? "" : String(text).trim();
}

export function extractFormulaText(value: unknown): string | null {
  if (!isFormulaValue(value)) {
    return null;
  }

  return typeof value.formula === "string"
    ? value.formula
    : isRecord(value) && typeof value.sharedFormula === "string"
      ? value.sharedFormula
      : null;
}

export function extractFormulaResult(
  value: unknown,
  maxTextLength: number,
): JsonValue {
  if (!isFormulaValue(value) || !isRecord(value) || !("result" in value)) {
    return null;
  }

  return normalizeExcelValue(value.result, maxTextLength);
}

export function extractHyperlink(value: unknown): string | null {
  if (isHyperlinkValue(value)) {
    return value.hyperlink;
  }

  return null;
}

export function extractError(value: unknown): string | null {
  if (isCellErrorValue(value)) {
    return value.error;
  }

  if (isFormulaValue(value) && isRecord(value) && isCellErrorValue(value.result)) {
    return value.result.error;
  }

  return null;
}

export function extractCommentText(
  cell: ExcelJS.Cell,
  maxTextLength: number,
): string | null {
  const note = (cell as ExcelJS.Cell & { note?: unknown }).note;

  if (typeof note === "string" && note.trim() !== "") {
    return truncateString(note, maxTextLength);
  }

  if (isRecord(note) && Array.isArray(note.texts)) {
    const text = note.texts
      .map((segment) =>
        isRecord(segment) && typeof segment.text === "string" ? segment.text : "",
      )
      .join("");
    return text.trim() === "" ? null : truncateString(text, maxTextLength);
  }

  return null;
}

export function getDataValidation(
  cell: ExcelJS.Cell,
): Partial<ExcelJS.DataValidation> | null {
  const validation = (cell as ExcelJS.Cell & {
    dataValidation?: Partial<ExcelJS.DataValidation>;
  }).dataValidation;

  return validation && typeof validation.type === "string" ? validation : null;
}

export function hasCellStyle(cell: ExcelJS.Cell): boolean {
  const style = cell.style;

  if (!style || Object.keys(style).length === 0) {
    return false;
  }

  return Boolean(
    style.numFmt ||
      (style.font && Object.keys(style.font).length > 0) ||
      (style.alignment && Object.keys(style.alignment).length > 0) ||
      (style.protection && Object.keys(style.protection).length > 0) ||
      (style.border && Object.keys(style.border).length > 0) ||
      style.fill,
  );
}

/** Captures the per-cell facts needed by the sheet scan in one cheap pass. */
export function observeCell(
  cell: ExcelJS.Cell,
  maxTextLength: number,
): CellObservation {
  const value = cell.value;

  return {
    isMissing: isMissingValue(value),
    kind: getValueKind(value),
    formula: extractFormulaText(value),
    hyperlink: extractHyperlink(value),
    error: extractError(value),
    comment: extractCommentText(cell, maxTextLength),
    hasDataValidation: getDataValidation(cell) !== null,
    isStyled: hasCellStyle(cell),
  };
}

/** Parses strings that often appear as numeric exports, including currency and percents. */
export function parseNumericString(value: string): number | null {
  let normalized = value.trim();

  if (normalized === "") {
    return null;
  }

  const isParenthesizedNegative =
    normalized.startsWith("(") && normalized.endsWith(")");
  normalized = normalized.replace(/[,$€£¥₹\s]/g, "");

  if (isParenthesizedNegative) {
    normalized = `-${normalized.slice(1, -1)}`;
  }

  const isPercent = normalized.endsWith("%");
  if (isPercent) {
    normalized = normalized.slice(0, -1);
  }

  if (!/^[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?$/i.test(normalized)) {
    return null;
  }

  const parsed = Number(normalized);
  if (!Number.isFinite(parsed)) {
    return null;
  }

  return isPercent ? parsed / 100 : parsed;
}

/** Parses likely date strings while avoiding identifier-like values such as invoice IDs. */
export function parseDateString(value: string): Date | null {
  const trimmed = value.trim();
  const hasMonthName =
    /\b(?:jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*\b/i.test(
      trimmed,
    );
  const isIsoLikeDate =
    /^\d{4}[-/]\d{1,2}[-/]\d{1,2}(?:[t\s]\d{1,2}:\d{2}(?::\d{2}(?:\.\d{1,3})?)?(?:z|[+-]\d{2}:?\d{2})?)?$/i.test(
      trimmed,
    );
  const isSlashOrDashDate =
    /^\d{1,2}[-/]\d{1,2}[-/]\d{2,4}(?:\s+\d{1,2}:\d{2}(?::\d{2})?\s*(?:am|pm)?)?$/i.test(
      trimmed,
    );

  if (trimmed === "" || (!hasMonthName && !isIsoLikeDate && !isSlashOrDashDate)) {
    return null;
  }

  const time = Date.parse(trimmed);
  return Number.isNaN(time) ? null : new Date(time);
}

/** Parses compact boolean strings commonly found in manually maintained sheets. */
export function parseBooleanString(value: string): boolean | null {
  const normalized = value.trim().toLowerCase();

  if (["true", "yes", "y"].includes(normalized)) {
    return true;
  }

  if (["false", "no", "n"].includes(normalized)) {
    return false;
  }

  return null;
}
