import type { ExtractExcelMetadataOptions, NormalizedOptions } from "./types.ts";

/** Defaults tuned for comprehensive metadata while keeping sample output compact. */
export const DEFAULT_OPTIONS: NormalizedOptions = {
  firstRows: 5,
  lastRows: 5,
  headerRow: "auto",
  maxHeaderSearchRows: 25,
  scanRows: "all",
  maxDistinctValues: 1000,
  maxTopValues: 20,
  maxTextPreviewLength: 500,
  maxFormulaSamples: 20,
  maxIssueSamples: 20,
};

/**
 * Normalizes both the modern options object and the legacy `(firstRows, lastRows)`
 * call shape into one internal config object.
 */
export function normalizeOptions(
  maxRowsOrOptions: number | ExtractExcelMetadataOptions,
  lastRows: number,
): NormalizedOptions {
  if (typeof maxRowsOrOptions === "number") {
    return {
      ...DEFAULT_OPTIONS,
      firstRows: toNonNegativeInteger(maxRowsOrOptions, DEFAULT_OPTIONS.firstRows),
      lastRows: toNonNegativeInteger(lastRows, DEFAULT_OPTIONS.lastRows),
    };
  }

  return {
    ...DEFAULT_OPTIONS,
    ...maxRowsOrOptions,
    firstRows: toNonNegativeInteger(
      maxRowsOrOptions.firstRows,
      DEFAULT_OPTIONS.firstRows,
    ),
    lastRows: toNonNegativeInteger(
      maxRowsOrOptions.lastRows,
      DEFAULT_OPTIONS.lastRows,
    ),
    maxHeaderSearchRows: toPositiveInteger(
      maxRowsOrOptions.maxHeaderSearchRows,
      DEFAULT_OPTIONS.maxHeaderSearchRows,
    ),
    maxDistinctValues: toPositiveInteger(
      maxRowsOrOptions.maxDistinctValues,
      DEFAULT_OPTIONS.maxDistinctValues,
    ),
    maxTopValues: toPositiveInteger(
      maxRowsOrOptions.maxTopValues,
      DEFAULT_OPTIONS.maxTopValues,
    ),
    maxTextPreviewLength: toPositiveInteger(
      maxRowsOrOptions.maxTextPreviewLength,
      DEFAULT_OPTIONS.maxTextPreviewLength,
    ),
    maxFormulaSamples: toNonNegativeInteger(
      maxRowsOrOptions.maxFormulaSamples,
      DEFAULT_OPTIONS.maxFormulaSamples,
    ),
    maxIssueSamples: toNonNegativeInteger(
      maxRowsOrOptions.maxIssueSamples,
      DEFAULT_OPTIONS.maxIssueSamples,
    ),
    scanRows:
      maxRowsOrOptions.scanRows === undefined ||
      maxRowsOrOptions.scanRows === "all"
        ? "all"
        : toPositiveInteger(maxRowsOrOptions.scanRows, Number.MAX_SAFE_INTEGER),
  };
}

/** Coerces a numeric option to an integer at or above zero. */
export function toNonNegativeInteger(value: unknown, fallback: number): number {
  if (typeof value !== "number" || !Number.isFinite(value)) {
    return fallback;
  }

  return Math.max(0, Math.floor(value));
}

/** Coerces a numeric option to an integer at or above one. */
export function toPositiveInteger(value: unknown, fallback: number): number {
  if (typeof value !== "number" || !Number.isFinite(value)) {
    return fallback;
  }

  return Math.max(1, Math.floor(value));
}
