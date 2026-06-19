import type { CsvValueKind, JsonValue } from "./types.ts";

export const CSV_VALUE_KINDS: CsvValueKind[] = [
  "blank",
  "number",
  "string",
  "boolean",
  "date",
];

export function truncateString(value: string, maxLength: number): string {
  if (value.length <= maxLength) {
    return value;
  }

  return `${value.slice(0, maxLength)}...[truncated ${value.length - maxLength} chars]`;
}

export function isMissingCsvValue(value: unknown): boolean {
  return value === null || value === undefined || String(value).trim() === "";
}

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
  return Number.isFinite(parsed) ? (isPercent ? parsed / 100 : parsed) : null;
}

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

export function getCsvValueKind(value: string): CsvValueKind {
  if (isMissingCsvValue(value)) {
    return "blank";
  }

  if (parseBooleanString(value) !== null) {
    return "boolean";
  }

  if (parseNumericString(value) !== null) {
    return "number";
  }

  if (parseDateString(value) !== null) {
    return "date";
  }

  return "string";
}

export function normalizeCsvValue(
  value: string | undefined,
  inferredType: string,
  maxTextLength: number,
): JsonValue {
  const rawValue = value ?? "";

  if (isMissingCsvValue(rawValue)) {
    return null;
  }

  if (inferredType === "boolean") {
    return parseBooleanString(rawValue) ?? truncateString(rawValue, maxTextLength);
  }

  if (inferredType === "integer" || inferredType === "decimal") {
    return parseNumericString(rawValue) ?? truncateString(rawValue, maxTextLength);
  }

  if (inferredType === "date" || inferredType === "datetime") {
    return parseDateString(rawValue)?.toISOString() ?? truncateString(rawValue, maxTextLength);
  }

  return truncateString(rawValue, maxTextLength);
}

export function valueForDistinct(
  value: string,
  kind: CsvValueKind,
  maxTextLength: number,
): JsonValue {
  if (kind === "blank") {
    return null;
  }

  if (kind === "boolean") {
    return parseBooleanString(value);
  }

  if (kind === "number") {
    return parseNumericString(value);
  }

  if (kind === "date") {
    return parseDateString(value)?.toISOString() ?? truncateString(value, maxTextLength);
  }

  return truncateString(value, maxTextLength);
}
