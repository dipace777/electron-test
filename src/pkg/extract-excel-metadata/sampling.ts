import type ExcelJS from "exceljs";
import type { JsonValue, NormalizedOptions } from "./types.ts";
import { normalizeExcelValue } from "./values.ts";

/** Builds one JSON-safe row object keyed by the detected or generated column keys. */
export function buildRowData(
  worksheet: ExcelJS.Worksheet,
  columnKeys: string[],
  rowNumber: number,
  options: NormalizedOptions,
): Record<string, JsonValue> {
  const row = worksheet.getRow(rowNumber);
  const rowData: Record<string, JsonValue> = {};

  for (
    let columnNumber = 1;
    columnNumber <= worksheet.columnCount;
    columnNumber += 1
  ) {
    const key = columnKeys[columnNumber - 1] ?? `Column${columnNumber}`;
    rowData[key] = normalizeExcelValue(
      row.getCell(columnNumber).value,
      options.maxTextPreviewLength,
    );
  }

  return rowData;
}

/**
 * Captures top and bottom data-edge samples and a de-duplicated row-numbered view
 * for consumers that need provenance.
 */
export function buildSampleRows(
  worksheet: ExcelJS.Worksheet,
  columnKeys: string[],
  dataStartRow: number,
  firstRowCount: number,
  lastRowCount: number,
  options: NormalizedOptions,
): {
  firstRows: Array<Record<string, JsonValue>>;
  lastRows: Array<Record<string, JsonValue>>;
  sampleRows: Array<{ rowNumber: number; values: Record<string, JsonValue> }>;
} {
  const lastDataRow = worksheet.rowCount;
  const firstRows: Array<Record<string, JsonValue>> = [];
  const lastRows: Array<Record<string, JsonValue>> = [];

  for (
    let rowNumber = dataStartRow;
    rowNumber <= Math.min(lastDataRow, dataStartRow + firstRowCount - 1);
    rowNumber += 1
  ) {
    firstRows.push(buildRowData(worksheet, columnKeys, rowNumber, options));
  }

  const lastRowsStart =
    lastRowCount === 0
      ? lastDataRow + 1
      : Math.max(dataStartRow, lastDataRow - lastRowCount + 1);

  for (let rowNumber = lastRowsStart; rowNumber <= lastDataRow; rowNumber += 1) {
    lastRows.push(buildRowData(worksheet, columnKeys, rowNumber, options));
  }

  const sampleRowNumbers = new Set<number>();
  for (
    let rowNumber = dataStartRow;
    rowNumber <= Math.min(lastDataRow, dataStartRow + firstRowCount - 1);
    rowNumber += 1
  ) {
    sampleRowNumbers.add(rowNumber);
  }

  for (let rowNumber = lastRowsStart; rowNumber <= lastDataRow; rowNumber += 1) {
    sampleRowNumbers.add(rowNumber);
  }

  const sampleRows = Array.from(sampleRowNumbers)
    .sort((left, right) => left - right)
    .map((rowNumber) => ({
      rowNumber,
      values: buildRowData(worksheet, columnKeys, rowNumber, options),
    }));

  return { firstRows, lastRows, sampleRows };
}
