import type ExcelJS from "exceljs";
import type {
  ExcelHeaderMetadata,
  HeaderCandidate,
  MetadataValueKind,
  NormalizedOptions,
} from "./types.ts";
import {
  extractHeaderText,
  getValueKind,
  isMissingValue,
} from "./values.ts";

/**
 * Determines the header row with an explicit, disabled, or auto-detected strategy.
 *
 * Auto-detection scores top rows by label-likeness, uniqueness, density, and the
 * transition from header-shaped text to data-shaped values.
 */
export function detectHeader(
  worksheet: ExcelJS.Worksheet,
  options: NormalizedOptions,
): ExcelHeaderMetadata {
  const columnCount = worksheet.columnCount;
  const rowCount = worksheet.rowCount;

  if (options.headerRow === null || columnCount === 0 || rowCount === 0) {
    return buildHeaderMetadata(null, 1, false, 0, "none", 0, []);
  }

  if (typeof options.headerRow === "number") {
    const rowNumber = Math.min(Math.max(1, options.headerRow), rowCount);
    const rawHeaders = extractRawHeaders(worksheet, rowNumber, columnCount);
    return buildHeaderMetadata(
      rowNumber,
      rowNumber + 1,
      true,
      1,
      "explicit",
      0,
      rawHeaders,
    );
  }

  const searchedRows = Math.min(rowCount, options.maxHeaderSearchRows);
  const candidates: HeaderCandidate[] = [];

  for (let rowNumber = 1; rowNumber <= searchedRows; rowNumber += 1) {
    const current = summarizePotentialHeaderRow(worksheet, rowNumber, columnCount);

    if (current.nonEmptyCount === 0) {
      continue;
    }

    const next =
      rowNumber < rowCount
        ? summarizePotentialHeaderRow(worksheet, rowNumber + 1, columnCount)
        : null;
    const nonEmptyRatio = current.nonEmptyCount / Math.max(1, columnCount);
    const uniqueRatio = current.uniqueCount / Math.max(1, current.nonEmptyCount);
    const labelLikeRatio =
      current.labelLikeCount / Math.max(1, current.nonEmptyCount);
    const nextLabelLikeRatio =
      next === null || next.nonEmptyCount === 0
        ? 0
        : next.labelLikeCount / Math.max(1, next.nonEmptyCount);
    const transitionRatio = Math.max(0, labelLikeRatio - nextLabelLikeRatio);
    const rowPenalty = (rowNumber - 1) * 0.015;
    const confidence = Math.max(
      0,
      Math.min(
        1,
        nonEmptyRatio * 0.25 +
          uniqueRatio * 0.3 +
          labelLikeRatio * 0.3 +
          transitionRatio * 0.2 -
          rowPenalty,
      ),
    );

    candidates.push({
      rowNumber,
      confidence,
      nonEmptyCount: current.nonEmptyCount,
      uniqueRatio,
      labelLikeRatio,
      transitionRatio,
    });
  }

  const firstNonEmptyRow =
    candidates.length === 0
      ? 1
      : Math.min(...candidates.map((candidate) => candidate.rowNumber));
  const best = [...candidates].sort(
    (left, right) => right.confidence - left.confidence,
  )[0];

  if (
    !best ||
    best.confidence < 0.55 ||
    best.uniqueRatio < 0.5 ||
    (best.labelLikeRatio < 0.4 && best.transitionRatio < 0.15)
  ) {
    return buildHeaderMetadata(
      null,
      firstNonEmptyRow,
      false,
      best?.confidence ?? 0,
      "auto",
      searchedRows,
      [],
    );
  }

  const rawHeaders = extractRawHeaders(worksheet, best.rowNumber, columnCount);
  return buildHeaderMetadata(
    best.rowNumber,
    best.rowNumber + 1,
    true,
    best.confidence,
    "auto",
    searchedRows,
    rawHeaders,
  );
}

/** Reads raw header text from a 1-based worksheet row. */
export function extractRawHeaders(
  worksheet: ExcelJS.Worksheet,
  rowNumber: number,
  columnCount: number,
): string[] {
  const row = worksheet.getRow(rowNumber);
  const headers: string[] = [];

  for (let columnNumber = 1; columnNumber <= columnCount; columnNumber += 1) {
    headers.push(extractHeaderText(row.getCell(columnNumber)));
  }

  return headers;
}

/** Converts headers into stable object keys, preserving duplicate columns by suffix. */
export function buildColumnKeys(headers: string[]): string[] {
  const seen = new Map<string, number>();

  return headers.map((header, index) => {
    const base = sanitizeColumnKey(header) || `Column${index + 1}`;
    const count = (seen.get(base) ?? 0) + 1;
    seen.set(base, count);

    return count === 1 ? base : `${base}_${count}`;
  });
}

/** Normalizes a header into an identifier-like key without losing word boundaries. */
export function sanitizeColumnKey(header: string): string {
  return header
    .trim()
    .replace(/\s+/g, "_")
    .replace(/[^\w]/g, "_")
    .replace(/_+/g, "_")
    .replace(/^_+|_+$/g, "");
}

/** Finds case-insensitive duplicate headers while ignoring blank labels. */
export function findDuplicateHeaders(
  headers: string[],
): ExcelHeaderMetadata["duplicateHeaders"] {
  const headerMap = new Map<string, { header: string; columnIndexes: number[] }>();

  headers.forEach((header, index) => {
    const normalized = header.trim().toLowerCase();
    if (normalized === "") {
      return;
    }

    const existing = headerMap.get(normalized);
    if (existing) {
      existing.columnIndexes.push(index + 1);
    } else {
      headerMap.set(normalized, { header, columnIndexes: [index + 1] });
    }
  });

  return Array.from(headerMap.values())
    .filter(({ columnIndexes }) => columnIndexes.length > 1)
    .map(({ header, columnIndexes }) => ({
      header,
      occurrences: columnIndexes.length,
      columnIndexes,
    }));
}

function buildHeaderMetadata(
  rowNumber: number | null,
  dataStartRow: number,
  hasHeader: boolean,
  confidence: number,
  detectionMethod: "auto" | "explicit" | "none",
  searchedRows: number,
  rawHeaders: string[],
): ExcelHeaderMetadata {
  return {
    rowNumber,
    dataStartRow,
    hasHeader,
    confidence: Number(confidence.toFixed(6)),
    detectionMethod,
    searchedRows,
    blankHeaderCount: rawHeaders.filter((header) => header.trim() === "").length,
    duplicateHeaders: findDuplicateHeaders(rawHeaders),
  };
}

function summarizePotentialHeaderRow(
  worksheet: ExcelJS.Worksheet,
  rowNumber: number,
  columnCount: number,
): {
  nonEmptyCount: number;
  uniqueCount: number;
  labelLikeCount: number;
  dominantKinds: Set<MetadataValueKind>;
} {
  const row = worksheet.getRow(rowNumber);
  const values = new Set<string>();
  const dominantKinds = new Set<MetadataValueKind>();
  let nonEmptyCount = 0;
  let labelLikeCount = 0;

  for (let columnNumber = 1; columnNumber <= columnCount; columnNumber += 1) {
    const cell = row.getCell(columnNumber);
    const value = cell.value;

    if (isMissingValue(value)) {
      continue;
    }

    nonEmptyCount += 1;
    const kind = getValueKind(value);
    dominantKinds.add(kind);

    if (
      kind === "string" ||
      kind === "richText" ||
      kind === "hyperlink" ||
      kind === "date"
    ) {
      labelLikeCount += 1;
    }

    values.add(extractHeaderText(cell).toLowerCase());
  }

  return {
    nonEmptyCount,
    uniqueCount: values.size,
    labelLikeCount,
    dominantKinds,
  };
}
