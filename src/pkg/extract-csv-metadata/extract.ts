import { stat, readFile } from "node:fs/promises";
import { basename, extname } from "node:path";
import Papa from "papaparse";
import {
  createCsvColumnAccumulator,
  finalizeCsvColumnMetadata,
  roundRatio,
  updateCsvColumnAccumulator,
} from "./columns.ts";
import {
  buildColumnKeys,
  buildCsvHeaderMetadata,
  buildHeaders,
} from "./headers.ts";
import { normalizeCsvOptions } from "./options.ts";
import type {
  CsvColumnAccumulator,
  CsvMetadata,
  CsvParseResult,
  ExtractCsvMetadataOptions,
  JsonValue,
  NormalizedCsvOptions,
} from "./types.ts";
import { normalizeCsvValue } from "./values.ts";

export async function extractCsvMetadata(
  filePath: string,
  options: ExtractCsvMetadataOptions = {},
): Promise<CsvMetadata> {
  const normalizedOptions = normalizeCsvOptions(options);
  const [fileStats, csvText] = await Promise.all([
    stat(filePath),
    readFile(filePath, "utf8"),
  ]);
  const parsed = parseCsvText(csvText, normalizedOptions);
  const columnCount = Math.max(0, ...parsed.rows.map((row) => row.length));
  const { rawHeaders, headers } = buildHeaders(
    parsed.rows[0],
    columnCount,
    normalizedOptions.header,
  );
  const columnKeys = buildColumnKeys(headers);
  const header = buildCsvHeaderMetadata(
    rawHeaders,
    normalizedOptions.header,
    parsed.delimiter,
    parsed.linebreak,
  );
  const dataRows = normalizedOptions.header ? parsed.rows.slice(1) : parsed.rows;
  const scanRowCount =
    normalizedOptions.scanRows === "all"
      ? dataRows.length
      : Math.min(normalizedOptions.scanRows, dataRows.length);
  const scanRows = dataRows.slice(0, scanRowCount);
  const accumulators = createCsvColumnAccumulators(
    headers,
    columnKeys,
    !normalizedOptions.header,
  );
  let nonEmptyCellCount = 0;
  let profiledEmptyRowCount = 0;

  for (const row of scanRows) {
    let rowNonEmptyCellCount = 0;

    for (const accumulator of accumulators) {
      const isNonEmpty = updateCsvColumnAccumulator(
        accumulator,
        row[accumulator.index - 1],
        normalizedOptions,
      );

      if (isNonEmpty) {
        nonEmptyCellCount += 1;
        rowNonEmptyCellCount += 1;
      }
    }

    if (rowNonEmptyCellCount === 0) {
      profiledEmptyRowCount += 1;
    }
  }

  const columns = accumulators.map((accumulator) =>
    finalizeCsvColumnMetadata(accumulator, scanRowCount, normalizedOptions),
  );
  const samples = buildCsvSampleRows(
    dataRows,
    columns,
    header.dataStartRow,
    normalizedOptions,
  );
  const profiledCellCount = scanRowCount * columnCount;

  return {
    filePath,
    file: {
      path: filePath,
      name: basename(filePath),
      extension: extname(filePath).replace(/^\./, ""),
      sizeBytes: fileStats.size,
      createdAt: fileStats.birthtime.toISOString(),
      modifiedAt: fileStats.mtime.toISOString(),
    },
    headers,
    rawHeaders,
    columnKeys,
    header,
    rowCount: parsed.rows.length,
    dataRowCount: dataRows.length,
    firstRows: samples.firstRows,
    lastRows: samples.lastRows,
    sampleRows: samples.sampleRows,
    profile: {
      rowStart: header.dataStartRow,
      rowEnd: scanRowCount === 0 ? null : header.dataStartRow + scanRowCount - 1,
      scannedRows: scanRowCount,
      scannedColumns: columnCount,
      scanLimit: normalizedOptions.scanRows,
      scanLimitReached: scanRowCount < dataRows.length,
    },
    quality: {
      profiledCellCount,
      nonEmptyCellCount,
      emptyCellCount: Math.max(0, profiledCellCount - nonEmptyCellCount),
      completeness: roundRatio(nonEmptyCellCount, profiledCellCount),
      profiledEmptyRowCount,
      profiledNonEmptyRowCount: Math.max(0, scanRowCount - profiledEmptyRowCount),
      parseErrorCount: parsed.errors.length,
    },
    columns,
    parseErrors: parsed.errors,
  };
}

export function parseCsvText(
  csvText: string,
  options: NormalizedCsvOptions,
): CsvParseResult {
  const result = Papa.parse<string[]>(csvText, {
    delimiter: options.delimiter,
    skipEmptyLines: options.skipEmptyLines,
  });

  return {
    rows: result.data.map((row) => normalizeRow(row)),
    delimiter: result.meta.delimiter,
    linebreak: result.meta.linebreak,
    errors: result.errors.map((error) => ({
      type: error.type,
      code: error.code,
      message: error.message,
      row: error.row,
    })),
  };
}

function normalizeRow(row: unknown): string[] {
  if (!Array.isArray(row)) {
    return [];
  }

  return row.map((value) => (value === null || value === undefined ? "" : String(value)));
}

function createCsvColumnAccumulators(
  headers: string[],
  columnKeys: string[],
  headersAreGenerated: boolean,
): CsvColumnAccumulator[] {
  return headers.map((header, index) =>
    createCsvColumnAccumulator(
      index + 1,
      header,
      columnKeys[index] ?? `Column${index + 1}`,
      headersAreGenerated,
    ),
  );
}

function buildCsvSampleRows(
  rows: string[][],
  columns: CsvMetadata["columns"],
  dataStartRow: number,
  options: NormalizedCsvOptions,
): {
  firstRows: Array<Record<string, JsonValue>>;
  lastRows: Array<Record<string, JsonValue>>;
  sampleRows: CsvMetadata["sampleRows"];
} {
  const firstRows = rows
    .slice(0, options.firstRows)
    .map((row) => buildCsvRowData(row, columns, options.maxTextPreviewLength));
  const lastRows =
    options.lastRows === 0
      ? []
      : rows
          .slice(Math.max(0, rows.length - options.lastRows))
          .map((row) => buildCsvRowData(row, columns, options.maxTextPreviewLength));
  const sampleRowIndexes = new Set<number>();

  for (let index = 0; index < Math.min(rows.length, options.firstRows); index += 1) {
    sampleRowIndexes.add(index);
  }

  if (options.lastRows > 0) {
    for (
      let index = Math.max(0, rows.length - options.lastRows);
      index < rows.length;
      index += 1
    ) {
      sampleRowIndexes.add(index);
    }
  }

  const sampleRows = Array.from(sampleRowIndexes)
    .sort((left, right) => left - right)
    .map((index) => ({
      rowNumber: dataStartRow + index,
      values: buildCsvRowData(rows[index] ?? [], columns, options.maxTextPreviewLength),
    }));

  return { firstRows, lastRows, sampleRows };
}

function buildCsvRowData(
  row: string[],
  columns: CsvMetadata["columns"],
  maxTextLength: number,
): Record<string, JsonValue> {
  return Object.fromEntries(
    columns.map((column) => [
      column.columnKey,
      normalizeCsvValue(row[column.index - 1], column.inferredType, maxTextLength),
    ]),
  );
}
