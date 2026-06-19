import { extname } from 'node:path'

import {
  collectCsvMissingCells,
  createCsvDataJsonSchema,
  extractCsvMetadata,
  parseCsvMetadata,
  type CsvMetadata,
  type MissingCsvCellMetadata
} from '../pkg/extract-csv-metadata'
import {
  collectMissingCells,
  createWorkbookDataJsonSchemas,
  extractExcelMetadata,
  parseExtractExcelMetadataResult,
  type ExtractExcelMetadataResult,
  type MissingCellMetadata
} from '../pkg/extract-excel-metadata'

const SAMPLE_ROW_COUNT = 2
const SCHEMA_OPTIONS = {
  includeCategoricalEnums: true,
  nullable: 'whenObserved' as const
}

type ColumnPayload = {
  key: string
  header: string
  type: string
  hints: string[]
  completeness: number
  missing: number
  unique: number | null
  topValues: Array<{ value: unknown; count: number }>
  examples: unknown[]
}

type SheetPayload = {
  file: string
  sheetName?: string
  tableName?: string
  dataRowCount: number
  header: unknown
  columns: ColumnPayload[]
  dataSchema: unknown
  sampleRows: unknown[]
  issues: Record<string, unknown>
}

type SheetSummary = {
  name: string
  rows: number
  columns: number
  completeness: number
  missingCells: number
  duplicateHeaders: number
  hiddenColumns: number
  formulas: number
  errors: number
}

export type MetadataExtractionResult = {
  kind: 'csv' | 'excel'
  extractedAt: string
  file: {
    path: string
    name: string
    extension: string
    sizeBytes: number
    createdAt: string
    modifiedAt: string
  }
  summary: {
    rows: number
    columns: number
    sheets: number
    completeness: number
    missingCells: number
    duplicateHeaders: number
    issues: number
    sheetSummaries: SheetSummary[]
  }
  payload: SheetPayload | SheetPayload[]
}

type WorkbookDataSchemas = ReturnType<typeof createWorkbookDataJsonSchemas>

export async function extractMetadataFromFile(filePath: string): Promise<MetadataExtractionResult> {
  const extension = extname(filePath).replace(/^\./, '').toLowerCase()

  if (extension === 'csv' || extension === 'tsv') {
    return extractCsvPayload(filePath)
  }

  if (extension === 'xlsx' || extension === 'xlsm') {
    return extractExcelPayload(filePath)
  }

  throw new Error('Choose a CSV, TSV, XLSX, or XLSM file.')
}

function cleanForJson(value: unknown): unknown {
  if (value === undefined) {
    return undefined
  }

  if (value === null || typeof value !== 'object') {
    return value
  }

  if (Array.isArray(value)) {
    return value.map(cleanForJson)
  }

  return Object.fromEntries(
    Object.entries(value)
      .map(([key, entry]) => [key, cleanForJson(entry)])
      .filter(([, entry]) => entry !== undefined)
  )
}

async function extractCsvPayload(filePath: string): Promise<MetadataExtractionResult> {
  const metadata = parseCsvMetadata(
    await extractCsvMetadata(filePath, {
      firstRows: SAMPLE_ROW_COUNT,
      lastRows: SAMPLE_ROW_COUNT
    })
  )
  const dataSchema = createCsvDataJsonSchema(metadata, SCHEMA_OPTIONS)
  const missingCells = await collectCsvMissingCells(filePath, metadata)
  const payload = cleanForJson(
    buildCsvLlmPayload(metadata, dataSchema, missingCells)
  ) as SheetPayload
  const sheetSummary = {
    name: metadata.file.name,
    rows: metadata.dataRowCount,
    columns: metadata.columns.length,
    completeness: metadata.quality.completeness,
    missingCells: missingCells.length,
    duplicateHeaders: metadata.header.duplicateHeaders.length,
    hiddenColumns: 0,
    formulas: 0,
    errors: metadata.parseErrors.length
  }

  return {
    kind: 'csv',
    extractedAt: new Date().toISOString(),
    file: metadata.file,
    summary: buildSummary([sheetSummary]),
    payload
  }
}

async function extractExcelPayload(filePath: string): Promise<MetadataExtractionResult> {
  const metadata = await extractExcelMetadata(filePath, {
    firstRows: SAMPLE_ROW_COUNT,
    lastRows: SAMPLE_ROW_COUNT
  })
  const sheets = parseExtractExcelMetadataResult(metadata)
  const dataSchemas = createWorkbookDataJsonSchemas(sheets, SCHEMA_OPTIONS)
  const missingCells = await collectMissingCells(filePath, sheets)
  const payload = cleanForJson(
    buildExcelLlmPayload(sheets, dataSchemas, missingCells)
  ) as SheetPayload[]
  const sheetSummaries = sheets.map((sheet) => {
    const missingCellCount = missingCells.filter(
      (cell) => cell.sheetName === sheet.sheetName
    ).length

    return {
      name: sheet.sheetName,
      rows: sheet.dataRowCount,
      columns: sheet.columns.length,
      completeness: sheet.quality.completeness,
      missingCells: missingCellCount,
      duplicateHeaders: sheet.header.duplicateHeaders.length,
      hiddenColumns: sheet.columns.filter((column) => column.hidden).length,
      formulas: sheet.formulas.length,
      errors: sheet.errors.length
    }
  })

  if (sheets.length === 0) {
    throw new Error('The workbook does not contain any readable sheets.')
  }

  return {
    kind: 'excel',
    extractedAt: new Date().toISOString(),
    file: sheets[0].workbook.file,
    summary: buildSummary(sheetSummaries),
    payload
  }
}

function buildCsvLlmPayload(
  metadata: CsvMetadata,
  dataSchema: ReturnType<typeof createCsvDataJsonSchema>,
  missingCells: MissingCsvCellMetadata[]
): SheetPayload {
  return {
    file: metadata.file.name,
    tableName: metadata.file.name,
    dataRowCount: metadata.dataRowCount,
    header: metadata.header,
    columns: metadata.columns.map((column) => ({
      key: column.columnKey,
      header: column.header,
      type: column.inferredType,
      hints: column.semanticHints,
      completeness: column.completeness,
      missing: column.missingCount,
      unique: column.unique.count,
      topValues: column.unique.topValues.slice(0, 5),
      examples: column.unique.examples.slice(0, 5)
    })),
    dataSchema,
    sampleRows: metadata.sampleRows,
    issues: {
      missingCells,
      duplicateHeaders: metadata.header.duplicateHeaders,
      parseErrors: metadata.parseErrors
    }
  }
}

function buildExcelLlmPayload(
  sheets: ExtractExcelMetadataResult,
  dataSchemas: WorkbookDataSchemas,
  missingCells: MissingCellMetadata[]
): SheetPayload[] {
  return sheets.map((sheet) => ({
    file: sheet.workbook.file.name,
    sheetName: sheet.sheetName,
    dataRowCount: sheet.dataRowCount,
    header: sheet.header,
    columns: sheet.columns.map((column) => ({
      key: column.columnKey,
      header: column.header,
      type: column.inferredType,
      hints: column.semanticHints,
      completeness: column.completeness,
      missing: column.missingCount,
      unique: column.unique.count,
      topValues: column.unique.topValues.slice(0, 5),
      examples: column.unique.examples.slice(0, 5)
    })),
    dataSchema: dataSchemas[sheet.sheetName],
    sampleRows: sheet.sampleRows,
    issues: {
      missingCells: missingCells.filter((cell) => cell.sheetName === sheet.sheetName),
      duplicateHeaders: sheet.header.duplicateHeaders,
      hiddenColumns: sheet.columns
        .filter((column) => column.hidden)
        .map((column) => ({
          key: column.columnKey,
          header: column.header,
          letter: column.letter
        })),
      formulas: sheet.formulas,
      errors: sheet.errors
    }
  }))
}

function buildSummary(sheetSummaries: SheetSummary[]): MetadataExtractionResult['summary'] {
  const rows = sheetSummaries.reduce((total, sheet) => total + sheet.rows, 0)
  const columns = sheetSummaries.reduce((total, sheet) => total + sheet.columns, 0)
  const missingCells = sheetSummaries.reduce((total, sheet) => total + sheet.missingCells, 0)
  const duplicateHeaders = sheetSummaries.reduce(
    (total, sheet) => total + sheet.duplicateHeaders,
    0
  )
  const hiddenColumns = sheetSummaries.reduce((total, sheet) => total + sheet.hiddenColumns, 0)
  const formulas = sheetSummaries.reduce((total, sheet) => total + sheet.formulas, 0)
  const errors = sheetSummaries.reduce((total, sheet) => total + sheet.errors, 0)
  const completeness =
    sheetSummaries.length === 0
      ? 0
      : sheetSummaries.reduce((total, sheet) => total + sheet.completeness, 0) /
        sheetSummaries.length

  return {
    rows,
    columns,
    sheets: sheetSummaries.length,
    completeness,
    missingCells,
    duplicateHeaders,
    issues: duplicateHeaders + hiddenColumns + formulas + errors,
    sheetSummaries
  }
}
