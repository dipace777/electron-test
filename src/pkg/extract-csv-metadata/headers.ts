import type { CsvHeaderMetadata } from "./types.ts";

export function buildCsvHeaderMetadata(
  rawHeaders: string[],
  hasHeader: boolean,
  delimiter: string,
  linebreak: string,
): CsvHeaderMetadata {
  return {
    hasHeader,
    rowNumber: hasHeader ? 1 : null,
    dataStartRow: hasHeader ? 2 : 1,
    delimiter,
    linebreak,
    blankHeaderCount: rawHeaders.filter((header) => header.trim() === "").length,
    duplicateHeaders: findDuplicateHeaders(rawHeaders),
  };
}

export function buildHeaders(
  firstRow: string[] | undefined,
  columnCount: number,
  hasHeader: boolean,
): {
  rawHeaders: string[];
  headers: string[];
} {
  const rawHeaders = hasHeader
    ? Array.from({ length: columnCount }, (_, index) => firstRow?.[index] ?? "")
    : Array.from({ length: columnCount }, () => "");
  const headers = hasHeader
    ? rawHeaders
    : Array.from({ length: columnCount }, (_, index) => `Column${index + 1}`);

  return { rawHeaders, headers };
}

export function buildColumnKeys(headers: string[]): string[] {
  const seen = new Map<string, number>();

  return headers.map((header, index) => {
    const base = sanitizeColumnKey(header) || `Column${index + 1}`;
    const count = (seen.get(base) ?? 0) + 1;
    seen.set(base, count);

    return count === 1 ? base : `${base}_${count}`;
  });
}

export function sanitizeColumnKey(header: string): string {
  return header
    .trim()
    .replace(/\s+/g, "_")
    .replace(/[^\w]/g, "_")
    .replace(/_+/g, "_")
    .replace(/^_+|_+$/g, "");
}

export function findDuplicateHeaders(
  headers: string[],
): CsvHeaderMetadata["duplicateHeaders"] {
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
