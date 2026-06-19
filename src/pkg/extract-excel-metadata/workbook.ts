import { stat } from "node:fs/promises";
import { basename, extname } from "node:path";
import type ExcelJS from "exceljs";
import type { ExcelWorkbookMetadata, NormalizedOptions } from "./types.ts";
import { dateToIso, maybeString, toJsonValue } from "./values.ts";

/**
 * Builds file- and workbook-level metadata once, then shares it across every
 * sheet result so downstream pipelines can reason about workbook context.
 */
export async function buildWorkbookMetadata(
  filePath: string,
  workbook: ExcelJS.Workbook,
  options: NormalizedOptions,
): Promise<ExcelWorkbookMetadata> {
  const fileStats = await stat(filePath);
  const model = workbook.model;

  return {
    file: {
      path: filePath,
      name: basename(filePath),
      extension: extname(filePath).replace(/^\./, ""),
      sizeBytes: fileStats.size,
      createdAt: fileStats.birthtime.toISOString(),
      modifiedAt: fileStats.mtime.toISOString(),
    },
    sheetCount: workbook.worksheets.length,
    sheetNames: workbook.worksheets.map((worksheet) => worksheet.name),
    creator: maybeString(workbook.creator),
    lastModifiedBy: maybeString(workbook.lastModifiedBy),
    created: dateToIso(workbook.created),
    modified: dateToIso(workbook.modified),
    lastPrinted: dateToIso(workbook.lastPrinted),
    title: maybeString(workbook.title),
    subject: maybeString(workbook.subject),
    keywords: maybeString(workbook.keywords),
    category: maybeString(workbook.category),
    description: maybeString(workbook.description),
    company: maybeString(workbook.company),
    manager: maybeString(workbook.manager),
    contentStatus: maybeString(model.contentStatus),
    language: maybeString(model.language),
    properties: {
      date1904: workbook.properties?.date1904 === true,
      fullCalcOnLoad: workbook.calcProperties?.fullCalcOnLoad,
    },
    definedNames: workbook.definedNames.model.map((definedName) => ({
      name: definedName.name,
      ranges: [...definedName.ranges],
    })),
    views: (workbook.views ?? []).map((view) =>
      toJsonValue(view, options.maxTextPreviewLength),
    ),
  };
}
