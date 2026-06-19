import type ExcelJS from "exceljs";
import {
  createColumnAccumulator,
  finalizeColumnMetadata,
  roundRatio,
  updateColumnAccumulator,
} from "./columns.ts";
import { buildColumnKeys, detectHeader, extractRawHeaders } from "./headers.ts";
import { buildSampleRows } from "./sampling.ts";
import {
  buildStructureMetadata,
  getHiddenColumnCount,
  getHiddenRowCount,
  getWorksheetDimensions,
} from "./structure.ts";
import type {
  ColumnAccumulator,
  ExcelColumnMetadata,
  ExcelSheetMetadata,
  ExcelWorkbookMetadata,
  NormalizedOptions,
  SheetMetadataContext,
  SheetScanResult,
} from "./types.ts";
import {
  extractFormulaResult,
  extractFormulaText,
  getDataValidation,
  normalizeExcelValue,
  observeCell,
} from "./values.ts";

/**
 * Orchestrates the sheet extraction pipeline.
 *
 * Each sub-step is deliberately small so callers can evolve one concern
 * (sampling, profiling, structure extraction, quality scoring) without touching
 * the rest of the pipeline.
 */
export function extractSheetMetadata(
  filePath: string,
  workbookMetadata: ExcelWorkbookMetadata,
  worksheet: ExcelJS.Worksheet,
  sheetIndex: number,
  options: NormalizedOptions,
): ExcelSheetMetadata {
  const context = createSheetMetadataContext(
    filePath,
    workbookMetadata,
    worksheet,
    sheetIndex,
    options,
  );
  const samples = buildSampleRows(
    worksheet,
    context.columnKeys,
    context.header.dataStartRow,
    options.firstRows,
    options.lastRows,
    options,
  );
  const scan = scanWorksheet(context);

  return {
    filePath: context.filePath,
    workbook: context.workbookMetadata,
    sheetId: worksheet.id,
    sheetIndex: context.sheetIndex,
    sheetName: worksheet.name,
    state: worksheet.state,
    headers: context.headers,
    rawHeaders: context.rawHeaders,
    columnKeys: context.columnKeys,
    header: context.header,
    dataRowCount: context.dataRowCount,
    firstRows: samples.firstRows,
    lastRows: samples.lastRows,
    sampleRows: samples.sampleRows,
    dimensions: getWorksheetDimensions(worksheet),
    profile: buildProfileMetadata(context),
    quality: buildQualityMetadata(context, scan),
    columns: finalizeColumns(scan, context),
    structure: buildStructureMetadata(worksheet, options),
    formulas: scan.formulas,
    errors: scan.errors,
    comments: scan.comments,
    dataValidations: scan.dataValidations,
  };
}

/**
 * Builds all immutable sheet state needed by later stages.
 *
 * Keeping this context explicit makes the extractor easier to extend: a new
 * sheet-level feature can receive the same context instead of recomputing
 * headers, keys, and scan boundaries.
 */
export function createSheetMetadataContext(
  filePath: string,
  workbookMetadata: ExcelWorkbookMetadata,
  worksheet: ExcelJS.Worksheet,
  sheetIndex: number,
  options: NormalizedOptions,
): SheetMetadataContext {
  const header = detectHeader(worksheet, options);
  const columnCount = worksheet.columnCount;
  const rawHeaders = header.hasHeader
    ? extractRawHeaders(worksheet, header.rowNumber ?? 1, columnCount)
    : Array.from({ length: columnCount }, () => "");
  const headers = header.hasHeader
    ? rawHeaders
    : Array.from({ length: columnCount }, (_, index) => `Column${index + 1}`);
  const columnKeys = buildColumnKeys(headers);
  const dataRowCount = Math.max(0, worksheet.rowCount - header.dataStartRow + 1);
  const scanRowCount =
    options.scanRows === "all"
      ? dataRowCount
      : Math.min(options.scanRows, dataRowCount);
  const scanEndRow =
    scanRowCount === 0 ? null : header.dataStartRow + scanRowCount - 1;

  return {
    filePath,
    workbookMetadata,
    worksheet,
    sheetIndex,
    options,
    header,
    columnCount,
    rawHeaders,
    headers,
    columnKeys,
    dataRowCount,
    scanRowCount,
    scanEndRow,
  };
}

/**
 * Profiles cell-level data in the configured scan window.
 *
 * This is the only stage that walks every profiled cell. It returns both the
 * mutable column accumulators and sheet-level artifact samples discovered
 * during the pass.
 */
export function scanWorksheet(context: SheetMetadataContext): SheetScanResult {
  const { worksheet, header, columnCount, options, scanEndRow, scanRowCount } =
    context;
  const columnAccumulators = createColumnAccumulators(context);
  const formulas: ExcelSheetMetadata["formulas"] = [];
  const errors: ExcelSheetMetadata["errors"] = [];
  const comments: ExcelSheetMetadata["comments"] = [];
  const dataValidations: ExcelSheetMetadata["dataValidations"] = [];
  let nonEmptyCellCount = 0;
  let formulaCellCount = 0;
  let hyperlinkCellCount = 0;
  let errorCellCount = 0;
  let commentCellCount = 0;
  let dataValidationCellCount = 0;
  let styledCellCount = 0;
  let profiledEmptyRowCount = 0;

  if (scanEndRow !== null) {
    for (
      let rowNumber = header.dataStartRow;
      rowNumber <= scanEndRow;
      rowNumber += 1
    ) {
      const row = worksheet.getRow(rowNumber);
      let rowNonEmptyCellCount = 0;

      for (let columnNumber = 1; columnNumber <= columnCount; columnNumber += 1) {
        const cell = row.getCell(columnNumber);
        const observation = observeCell(cell, options.maxTextPreviewLength);
        const accumulator = columnAccumulators[columnNumber - 1];

        if (accumulator) {
          updateColumnAccumulator(accumulator, cell, observation, options);
        }

        if (!observation.isMissing) {
          nonEmptyCellCount += 1;
          rowNonEmptyCellCount += 1;
        }

        if (observation.formula) {
          formulaCellCount += 1;
          appendFormulaSample(formulas, cell, options);
        }

        if (observation.hyperlink) {
          hyperlinkCellCount += 1;
        }

        if (observation.error) {
          errorCellCount += 1;
          appendIssueSample(errors, options.maxIssueSamples, {
            address: cell.address,
            error: observation.error,
          });
        }

        if (observation.comment) {
          commentCellCount += 1;
          appendIssueSample(comments, options.maxIssueSamples, {
            address: cell.address,
            text: observation.comment,
          });
        }

        if (observation.hasDataValidation) {
          dataValidationCellCount += 1;
          appendDataValidationSample(dataValidations, cell, options);
        }

        if (observation.isStyled) {
          styledCellCount += 1;
        }
      }

      if (rowNonEmptyCellCount === 0) {
        profiledEmptyRowCount += 1;
      }
    }
  }

  return {
    columnAccumulators,
    profiledCellCount: scanRowCount * columnCount,
    nonEmptyCellCount,
    formulaCellCount,
    hyperlinkCellCount,
    errorCellCount,
    commentCellCount,
    dataValidationCellCount,
    styledCellCount,
    profiledEmptyRowCount,
    formulas,
    errors,
    comments,
    dataValidations,
  };
}

export function buildQualityMetadata(
  context: SheetMetadataContext,
  scan: SheetScanResult,
): ExcelSheetMetadata["quality"] {
  return {
    profiledCellCount: scan.profiledCellCount,
    nonEmptyCellCount: scan.nonEmptyCellCount,
    emptyCellCount: Math.max(0, scan.profiledCellCount - scan.nonEmptyCellCount),
    completeness: roundRatio(scan.nonEmptyCellCount, scan.profiledCellCount),
    profiledEmptyRowCount: scan.profiledEmptyRowCount,
    profiledNonEmptyRowCount: Math.max(
      0,
      context.scanRowCount - scan.profiledEmptyRowCount,
    ),
    hiddenRowCount: getHiddenRowCount(context.worksheet),
    hiddenColumnCount: getHiddenColumnCount(context.worksheet),
    formulaCellCount: scan.formulaCellCount,
    hyperlinkCellCount: scan.hyperlinkCellCount,
    errorCellCount: scan.errorCellCount,
    commentCellCount: scan.commentCellCount,
    dataValidationCellCount: scan.dataValidationCellCount,
    styledCellCount: scan.styledCellCount,
  };
}

export function buildProfileMetadata({
  header,
  scanEndRow,
  scanRowCount,
  columnCount,
  options,
  dataRowCount,
}: SheetMetadataContext): ExcelSheetMetadata["profile"] {
  return {
    rowStart: header.dataStartRow,
    rowEnd: scanEndRow,
    scannedRows: scanRowCount,
    scannedColumns: columnCount,
    scanLimit: options.scanRows,
    scanLimitReached: scanRowCount < dataRowCount,
  };
}

export function finalizeColumns(
  scan: SheetScanResult,
  context: SheetMetadataContext,
): ExcelColumnMetadata[] {
  return scan.columnAccumulators.map((accumulator) =>
    finalizeColumnMetadata(accumulator, context.scanRowCount, context.options),
  );
}

function createColumnAccumulators({
  worksheet,
  headers,
  columnKeys,
  header,
}: SheetMetadataContext): ColumnAccumulator[] {
  return headers.map((columnHeader, index) =>
    createColumnAccumulator(
      worksheet,
      index + 1,
      columnHeader,
      columnKeys[index] ?? `Column${index + 1}`,
      !header.hasHeader,
    ),
  );
}

function buildFormulaSample(
  cell: ExcelJS.Cell,
  options: NormalizedOptions,
): ExcelSheetMetadata["formulas"][number] | null {
  const formula = extractFormulaText(cell.value);

  if (!formula) {
    return null;
  }

  return {
    address: cell.address,
    formula,
    result: extractFormulaResult(cell.value, options.maxTextPreviewLength),
  };
}

function buildDataValidationSample(
  cell: ExcelJS.Cell,
  options: NormalizedOptions,
): ExcelSheetMetadata["dataValidations"][number] | null {
  const validation = getDataValidation(cell);

  if (!validation?.type) {
    return null;
  }

  const sample: ExcelSheetMetadata["dataValidations"][number] = {
    address: cell.address,
    type: validation.type,
    allowBlank: validation.allowBlank === true,
  };

  if (validation.operator) {
    sample.operator = validation.operator;
  }

  if (Array.isArray(validation.formulae)) {
    sample.formulae = validation.formulae.map((formula) =>
      normalizeExcelValue(formula, options.maxTextPreviewLength),
    );
  }

  return sample;
}

function appendFormulaSample(
  formulas: ExcelSheetMetadata["formulas"],
  cell: ExcelJS.Cell,
  options: NormalizedOptions,
): void {
  if (formulas.length >= options.maxFormulaSamples) {
    return;
  }

  const formulaSample = buildFormulaSample(cell, options);
  if (formulaSample) {
    formulas.push(formulaSample);
  }
}

function appendIssueSample<T>(samples: T[], maxSamples: number, sample: T): void {
  if (samples.length < maxSamples) {
    samples.push(sample);
  }
}

function appendDataValidationSample(
  dataValidations: ExcelSheetMetadata["dataValidations"],
  cell: ExcelJS.Cell,
  options: NormalizedOptions,
): void {
  if (dataValidations.length >= options.maxIssueSamples) {
    return;
  }

  const dataValidation = buildDataValidationSample(cell, options);
  if (dataValidation) {
    dataValidations.push(dataValidation);
  }
}
