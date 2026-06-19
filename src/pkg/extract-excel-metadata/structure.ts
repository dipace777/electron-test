import type ExcelJS from "exceljs";
import type { ExcelSheetMetadata, NormalizedOptions } from "./types.ts";
import { isRecord, toJsonValue } from "./values.ts";

/** Extracts non-cell worksheet artifacts such as merges, tables, panes, and filters. */
export function buildStructureMetadata(
  worksheet: ExcelJS.Worksheet,
  options: NormalizedOptions,
): ExcelSheetMetadata["structure"] {
  const mergedRanges = getMergedRanges(worksheet);
  const tables = getTableMetadata(worksheet);

  return {
    autoFilter: worksheet.autoFilter
      ? toJsonValue(worksheet.autoFilter, options.maxTextPreviewLength)
      : null,
    frozenPanes: getFrozenPanes(worksheet, options.maxTextPreviewLength),
    mergedRangeCount: mergedRanges.length,
    mergedRanges,
    tableCount: tables.length,
    tables,
    imageCount: worksheet.getImages().length,
    conditionalFormattingCount: getConditionalFormattingCount(worksheet),
    dataValidationCount: getModelDataValidationCount(worksheet),
  };
}

/** Reads worksheet bounds defensively because ExcelJS dimensions can throw on empties. */
export function getWorksheetDimensions(
  worksheet: ExcelJS.Worksheet,
): ExcelSheetMetadata["dimensions"] {
  try {
    const dimensions = worksheet.dimensions;

    return {
      usedRange: dimensions.range ?? null,
      top: dimensions.top,
      left: dimensions.left,
      bottom: dimensions.bottom,
      right: dimensions.right,
      rowCount: worksheet.rowCount,
      actualRowCount: worksheet.actualRowCount,
      columnCount: worksheet.columnCount,
      actualColumnCount: worksheet.actualColumnCount,
    };
  } catch {
    return {
      usedRange: null,
      top: null,
      left: null,
      bottom: null,
      right: null,
      rowCount: worksheet.rowCount,
      actualRowCount: worksheet.actualRowCount,
      columnCount: worksheet.columnCount,
      actualColumnCount: worksheet.actualColumnCount,
    };
  }
}

/** Counts hidden rows across the worksheet's materialized row range. */
export function getHiddenRowCount(worksheet: ExcelJS.Worksheet): number {
  let hiddenRows = 0;

  for (let rowNumber = 1; rowNumber <= worksheet.rowCount; rowNumber += 1) {
    if (worksheet.getRow(rowNumber).hidden) {
      hiddenRows += 1;
    }
  }

  return hiddenRows;
}

/** Counts hidden columns across the worksheet's materialized column range. */
export function getHiddenColumnCount(worksheet: ExcelJS.Worksheet): number {
  let hiddenColumns = 0;

  for (
    let columnNumber = 1;
    columnNumber <= worksheet.columnCount;
    columnNumber += 1
  ) {
    if (worksheet.getColumn(columnNumber).hidden) {
      hiddenColumns += 1;
    }
  }

  return hiddenColumns;
}

/** Returns merged ranges using ExcelJS's serialized model shape. */
export function getMergedRanges(worksheet: ExcelJS.Worksheet): string[] {
  return Array.isArray(worksheet.model.merges) ? [...worksheet.model.merges] : [];
}

/** Returns split/frozen view metadata in JSON-safe form. */
export function getFrozenPanes(
  worksheet: ExcelJS.Worksheet,
  maxTextLength: number,
): ExcelSheetMetadata["structure"]["frozenPanes"] {
  return (worksheet.views ?? [])
    .filter((view) => view.state === "frozen" || view.state === "split")
    .map((view) => toJsonValue(view, maxTextLength));
}

/** Normalizes ExcelJS table model variants into a compact metadata shape. */
export function getTableMetadata(
  worksheet: ExcelJS.Worksheet,
): ExcelSheetMetadata["structure"]["tables"] {
  const worksheetWithTables = worksheet as ExcelJS.Worksheet & {
    getTables?: () => unknown[];
  };

  if (typeof worksheetWithTables.getTables !== "function") {
    return [];
  }

  const tables = worksheetWithTables.getTables();

  return tables
    .map((table) => {
      const tableObject = Array.isArray(table) ? table[0] : table;
      return isRecord(tableObject) && isRecord(tableObject.model)
        ? tableObject.model
        : tableObject;
    })
    .filter(isRecord)
    .map((table) => {
      const tableRef =
        typeof table.tableRef === "string" ? table.tableRef : undefined;
      const autoFilterRef =
        typeof table.autoFilterRef === "string" ? table.autoFilterRef : undefined;
      const headerRow =
        typeof table.headerRow === "boolean" ? table.headerRow : undefined;
      const totalsRow =
        typeof table.totalsRow === "boolean" ? table.totalsRow : undefined;

      return {
        name: String(table.name ?? ""),
        displayName:
          typeof table.displayName === "string" ? table.displayName : undefined,
        ref:
          typeof table.ref === "string"
            ? table.ref
            : getTopLeftCell(tableRef ?? autoFilterRef),
        tableRef,
        autoFilterRef,
        headerRow,
        totalsRow,
        columnCount: Array.isArray(table.columns)
          ? table.columns.length
          : undefined,
        rowCount: Array.isArray(table.rows)
          ? table.rows.length
          : inferTableDataRowCount(tableRef ?? autoFilterRef, headerRow, totalsRow),
        columns: Array.isArray(table.columns)
          ? table.columns
              .filter(isRecord)
              .map((column) => String(column.name ?? ""))
          : undefined,
      };
    });
}

export function getTopLeftCell(range: string | undefined): string | undefined {
  if (!range) {
    return undefined;
  }

  return range.split(":")[0];
}

export function inferTableDataRowCount(
  range: string | undefined,
  headerRow: boolean | undefined,
  totalsRow: boolean | undefined,
): number | undefined {
  if (!range) {
    return undefined;
  }

  const rowNumbers = range.match(/\d+/g)?.map(Number);
  if (!rowNumbers || rowNumbers.length < 2) {
    return undefined;
  }

  const [startRow, endRow] = rowNumbers;
  if (startRow === undefined || endRow === undefined) {
    return undefined;
  }

  const totalRows = Math.abs(endRow - startRow) + 1;
  return Math.max(0, totalRows - (headerRow ? 1 : 0) - (totalsRow ? 1 : 0));
}

function getRuntimeWorksheetModel(
  worksheet: ExcelJS.Worksheet,
): Record<string, unknown> {
  return worksheet.model as ExcelJS.WorksheetModel & Record<string, unknown>;
}

function getConditionalFormattingCount(worksheet: ExcelJS.Worksheet): number {
  const model = getRuntimeWorksheetModel(worksheet);
  const conditionalFormattings = model.conditionalFormattings;

  return Array.isArray(conditionalFormattings) ? conditionalFormattings.length : 0;
}

function getModelDataValidationCount(worksheet: ExcelJS.Worksheet): number {
  const model = getRuntimeWorksheetModel(worksheet);
  const dataValidations = model.dataValidations;

  if (Array.isArray(dataValidations)) {
    return dataValidations.length;
  }

  if (isRecord(dataValidations)) {
    return Object.keys(dataValidations).length;
  }

  return 0;
}
