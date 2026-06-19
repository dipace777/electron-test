import * as z from "zod";
import type {
  ExcelColumnMetadata,
  ExcelHeaderMetadata,
  ExcelSheetMetadata,
  ExcelWorkbookMetadata,
  ExtractExcelMetadataResult,
  InferredColumnType,
  JsonValue,
  MetadataValueKind,
} from "./types.ts";

const finiteNumber = z.number().finite();
const nonNegativeNumber = finiteNumber.min(0);
const nonNegativeInteger = z.number().int().nonnegative();
const positiveInteger = z.number().int().positive();
const ratio = finiteNumber.min(0).max(1);

export const MetadataValueKindSchema: z.ZodType<MetadataValueKind> = z.enum([
  "blank",
  "number",
  "string",
  "boolean",
  "date",
  "formula",
  "hyperlink",
  "richText",
  "error",
  "object",
]);

export const InferredColumnTypeSchema: z.ZodType<InferredColumnType> = z.enum([
  "empty",
  "boolean",
  "integer",
  "decimal",
  "date",
  "datetime",
  "categorical",
  "text",
  "mixed",
  "formula",
  "error",
]);

/**
 * Runtime schema for values that can be safely serialized into JSON and passed
 * to LLM/data-science pipelines.
 */
export const JsonValueSchema: z.ZodType<JsonValue> = z.lazy(() =>
  z.union([
    z.null(),
    z.string(),
    finiteNumber,
    z.boolean(),
    z.array(JsonValueSchema),
    z.record(z.string(), JsonValueSchema),
  ]),
);

export const ExcelWorkbookMetadataSchema: z.ZodType<ExcelWorkbookMetadata> =
  z.strictObject({
    file: z.strictObject({
      path: z.string(),
      name: z.string(),
      extension: z.string(),
      sizeBytes: nonNegativeInteger,
      createdAt: z.string(),
      modifiedAt: z.string(),
    }),
    sheetCount: nonNegativeInteger,
    sheetNames: z.array(z.string()),
    creator: z.string().optional(),
    lastModifiedBy: z.string().optional(),
    created: z.string().optional(),
    modified: z.string().optional(),
    lastPrinted: z.string().optional(),
    title: z.string().optional(),
    subject: z.string().optional(),
    keywords: z.string().optional(),
    category: z.string().optional(),
    description: z.string().optional(),
    company: z.string().optional(),
    manager: z.string().optional(),
    contentStatus: z.string().optional(),
    language: z.string().optional(),
    properties: z.strictObject({
      date1904: z.boolean(),
      fullCalcOnLoad: z.boolean().optional(),
    }),
    definedNames: z.array(
      z.strictObject({
        name: z.string(),
        ranges: z.array(z.string()),
      }),
    ),
    views: z.array(JsonValueSchema),
  });

export const ExcelHeaderMetadataSchema: z.ZodType<ExcelHeaderMetadata> =
  z.strictObject({
    rowNumber: positiveInteger.nullable(),
    dataStartRow: positiveInteger,
    hasHeader: z.boolean(),
    confidence: ratio,
    detectionMethod: z.enum(["auto", "explicit", "none"]),
    searchedRows: nonNegativeInteger,
    blankHeaderCount: nonNegativeInteger,
    duplicateHeaders: z.array(
      z.strictObject({
        header: z.string(),
        occurrences: positiveInteger,
        columnIndexes: z.array(positiveInteger),
      }),
    ),
  });

export const ExcelColumnMetadataSchema: z.ZodType<ExcelColumnMetadata> =
  z.strictObject({
    index: positiveInteger,
    letter: z.string(),
    header: z.string(),
    columnKey: z.string(),
    headerIsBlank: z.boolean(),
    headerIsGenerated: z.boolean(),
    hidden: z.boolean(),
    width: nonNegativeNumber.optional(),
    outlineLevel: nonNegativeInteger.optional(),
    numFmt: z.string().optional(),
    inferredType: InferredColumnTypeSchema,
    semanticHints: z.array(z.string()),
    profiledRowCount: nonNegativeInteger,
    nonEmptyCount: nonNegativeInteger,
    missingCount: nonNegativeInteger,
    completeness: ratio,
    nativeTypeCounts: z.record(MetadataValueKindSchema, nonNegativeInteger),
    unique: z.strictObject({
      count: nonNegativeInteger.nullable(),
      observedCount: nonNegativeInteger,
      isExact: z.boolean(),
      ratio: ratio.nullable(),
      examples: z.array(JsonValueSchema),
      topValues: z.array(
        z.strictObject({
          value: JsonValueSchema,
          count: positiveInteger,
        }),
      ),
    }),
    numeric: z
      .strictObject({
        count: positiveInteger,
        min: finiteNumber,
        max: finiteNumber,
        sum: finiteNumber,
        mean: finiteNumber,
        standardDeviation: nonNegativeNumber.nullable(),
        zeroCount: nonNegativeInteger,
        negativeCount: nonNegativeInteger,
        positiveCount: nonNegativeInteger,
        integerCount: nonNegativeInteger,
      })
      .optional(),
    text: z
      .strictObject({
        count: positiveInteger,
        minLength: nonNegativeInteger,
        maxLength: nonNegativeInteger,
        averageLength: nonNegativeNumber,
        blankStringCount: nonNegativeInteger,
        longestValuePreview: z.string(),
      })
      .optional(),
    date: z
      .strictObject({
        count: positiveInteger,
        min: z.string(),
        max: z.string(),
        rangeDays: nonNegativeNumber,
      })
      .optional(),
    boolean: z
      .strictObject({
        trueCount: nonNegativeInteger,
        falseCount: nonNegativeInteger,
      })
      .optional(),
    errors: z.record(z.string(), positiveInteger).optional(),
    formulaCount: nonNegativeInteger,
    hyperlinkCount: nonNegativeInteger,
    commentCount: nonNegativeInteger,
    dataValidationCount: nonNegativeInteger,
    firstNonEmptyValue: JsonValueSchema,
    lastNonEmptyValue: JsonValueSchema,
  });

export const ExcelSheetMetadataSchema: z.ZodType<ExcelSheetMetadata> =
  z.strictObject({
    filePath: z.string(),
    workbook: ExcelWorkbookMetadataSchema,
    sheetId: positiveInteger,
    sheetIndex: positiveInteger,
    sheetName: z.string(),
    state: z.enum(["visible", "hidden", "veryHidden"]),
    headers: z.array(z.string()),
    rawHeaders: z.array(z.string()),
    columnKeys: z.array(z.string()),
    header: ExcelHeaderMetadataSchema,
    dataRowCount: nonNegativeInteger,
    firstRows: z.array(z.record(z.string(), JsonValueSchema)),
    lastRows: z.array(z.record(z.string(), JsonValueSchema)),
    sampleRows: z.array(
      z.strictObject({
        rowNumber: positiveInteger,
        values: z.record(z.string(), JsonValueSchema),
      }),
    ),
    dimensions: z.strictObject({
      usedRange: z.string().nullable(),
      top: positiveInteger.nullable(),
      left: positiveInteger.nullable(),
      bottom: positiveInteger.nullable(),
      right: positiveInteger.nullable(),
      rowCount: nonNegativeInteger,
      actualRowCount: nonNegativeInteger,
      columnCount: nonNegativeInteger,
      actualColumnCount: nonNegativeInteger,
    }),
    profile: z.strictObject({
      rowStart: positiveInteger,
      rowEnd: positiveInteger.nullable(),
      scannedRows: nonNegativeInteger,
      scannedColumns: nonNegativeInteger,
      scanLimit: z.union([positiveInteger, z.literal("all")]),
      scanLimitReached: z.boolean(),
    }),
    quality: z.strictObject({
      profiledCellCount: nonNegativeInteger,
      nonEmptyCellCount: nonNegativeInteger,
      emptyCellCount: nonNegativeInteger,
      completeness: ratio,
      profiledEmptyRowCount: nonNegativeInteger,
      profiledNonEmptyRowCount: nonNegativeInteger,
      hiddenRowCount: nonNegativeInteger,
      hiddenColumnCount: nonNegativeInteger,
      formulaCellCount: nonNegativeInteger,
      hyperlinkCellCount: nonNegativeInteger,
      errorCellCount: nonNegativeInteger,
      commentCellCount: nonNegativeInteger,
      dataValidationCellCount: nonNegativeInteger,
      styledCellCount: nonNegativeInteger,
    }),
    columns: z.array(ExcelColumnMetadataSchema),
    structure: z.strictObject({
      autoFilter: JsonValueSchema,
      frozenPanes: z.array(JsonValueSchema),
      mergedRangeCount: nonNegativeInteger,
      mergedRanges: z.array(z.string()),
      tableCount: nonNegativeInteger,
      tables: z.array(
        z.strictObject({
          name: z.string(),
          displayName: z.string().optional(),
          ref: z.string().optional(),
          tableRef: z.string().optional(),
          autoFilterRef: z.string().optional(),
          headerRow: z.boolean().optional(),
          totalsRow: z.boolean().optional(),
          columnCount: nonNegativeInteger.optional(),
          rowCount: nonNegativeInteger.optional(),
          columns: z.array(z.string()).optional(),
        }),
      ),
      imageCount: nonNegativeInteger,
      conditionalFormattingCount: nonNegativeInteger,
      dataValidationCount: nonNegativeInteger,
    }),
    formulas: z.array(
      z.strictObject({
        address: z.string(),
        formula: z.string(),
        result: JsonValueSchema,
      }),
    ),
    errors: z.array(
      z.strictObject({
        address: z.string(),
        error: z.string(),
      }),
    ),
    comments: z.array(
      z.strictObject({
        address: z.string(),
        text: z.string(),
      }),
    ),
    dataValidations: z.array(
      z.strictObject({
        address: z.string(),
        type: z.string(),
        operator: z.string().optional(),
        allowBlank: z.boolean().optional(),
        formulae: z.array(JsonValueSchema).optional(),
      }),
    ),
  });

export const ExtractExcelMetadataResultSchema: z.ZodType<ExtractExcelMetadataResult> =
  z.array(ExcelSheetMetadataSchema);

/** Parses unknown input and returns a typed metadata result or throws a ZodError. */
export function parseExtractExcelMetadataResult(
  value: unknown,
): ExtractExcelMetadataResult {
  return ExtractExcelMetadataResultSchema.parse(value);
}

/** Validates unknown input without throwing, preserving Zod's detailed issue list. */
export function safeParseExtractExcelMetadataResult(
  value: unknown,
): ReturnType<typeof ExtractExcelMetadataResultSchema.safeParse> {
  return ExtractExcelMetadataResultSchema.safeParse(value);
}

/**
 * Produces a JSON Schema representation of the metadata contract for API docs,
 * structured outputs, or downstream pipeline validation.
 */
export function createExtractExcelMetadataJsonSchema(): unknown {
  return z.toJSONSchema(ExtractExcelMetadataResultSchema, {
    reused: "ref",
  });
}
