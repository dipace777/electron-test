import type { ExtractCsvMetadataOptions, NormalizedCsvOptions } from "./types.ts";

export const DEFAULT_CSV_OPTIONS: NormalizedCsvOptions = {
  header: true,
  firstRows: 5,
  lastRows: 5,
  scanRows: "all",
  maxDistinctValues: 1000,
  maxTopValues: 20,
  maxTextPreviewLength: 500,
  skipEmptyLines: "greedy",
};

export function normalizeCsvOptions(
  options: ExtractCsvMetadataOptions = {},
): NormalizedCsvOptions {
  return {
    ...DEFAULT_CSV_OPTIONS,
    ...options,
    firstRows: toNonNegativeInteger(
      options.firstRows,
      DEFAULT_CSV_OPTIONS.firstRows,
    ),
    lastRows: toNonNegativeInteger(options.lastRows, DEFAULT_CSV_OPTIONS.lastRows),
    maxDistinctValues: toPositiveInteger(
      options.maxDistinctValues,
      DEFAULT_CSV_OPTIONS.maxDistinctValues,
    ),
    maxTopValues: toPositiveInteger(
      options.maxTopValues,
      DEFAULT_CSV_OPTIONS.maxTopValues,
    ),
    maxTextPreviewLength: toPositiveInteger(
      options.maxTextPreviewLength,
      DEFAULT_CSV_OPTIONS.maxTextPreviewLength,
    ),
    scanRows:
      options.scanRows === undefined || options.scanRows === "all"
        ? "all"
        : toPositiveInteger(options.scanRows, Number.MAX_SAFE_INTEGER),
  };
}

export function toNonNegativeInteger(value: unknown, fallback: number): number {
  if (typeof value !== "number" || !Number.isFinite(value)) {
    return fallback;
  }

  return Math.max(0, Math.floor(value));
}

export function toPositiveInteger(value: unknown, fallback: number): number {
  if (typeof value !== "number" || !Number.isFinite(value)) {
    return fallback;
  }

  return Math.max(1, Math.floor(value));
}
