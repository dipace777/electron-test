import ExcelJS from "exceljs";
import { normalizeOptions } from "./options.ts";
import { extractSheetMetadata } from "./sheet.ts";
import type {
  ExtractExcelMetadataOptions,
  ExtractExcelMetadataResult,
} from "./types.ts";
import { buildWorkbookMetadata } from "./workbook.ts";

/**
 * Reads an XLSX workbook and returns one comprehensive metadata object per sheet.
 *
 * This function is intentionally thin: option handling, workbook metadata, sheet
 * orchestration, sampling, profiling, and value normalization each live in their
 * own modules so future LLM/data-science metadata features can compose cleanly.
 */
export async function extractExcelMetadata(
  filePath: string,
  maxRowsOrOptions: number | ExtractExcelMetadataOptions = 5,
  lastRows = 5,
): Promise<ExtractExcelMetadataResult> {
  const options = normalizeOptions(maxRowsOrOptions, lastRows);
  const workbook = new ExcelJS.Workbook();

  await workbook.xlsx.readFile(filePath);

  const workbookMetadata = await buildWorkbookMetadata(filePath, workbook, options);

  return workbook.worksheets.map((worksheet, index) =>
    extractSheetMetadata(filePath, workbookMetadata, worksheet, index + 1, options),
  );
}
