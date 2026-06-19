import * as z from "zod";
import type {
  CsvColumnMetadata,
  CsvMetadata,
  CsvValueKind,
  InferredCsvColumnType,
  JsonValue,
} from "./types.ts";

const finiteNumber = z.number().finite();
const nonNegativeInteger = z.number().int().nonnegative();
const positiveInteger = z.number().int().positive();
const ratio = finiteNumber.min(0).max(1);

export const CsvValueKindSchema: z.ZodType<CsvValueKind> = z.enum([
  "blank",
  "number",
  "string",
  "boolean",
  "date",
]);

export const InferredCsvColumnTypeSchema: z.ZodType<InferredCsvColumnType> =
  z.enum([
    "empty",
    "boolean",
    "integer",
    "decimal",
    "date",
    "datetime",
    "categorical",
    "text",
    "mixed",
  ]);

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

export const CsvColumnMetadataSchema: z.ZodType<CsvColumnMetadata> =
  z.strictObject({
    index: positiveInteger,
    header: z.string(),
    columnKey: z.string(),
    headerIsBlank: z.boolean(),
    headerIsGenerated: z.boolean(),
    inferredType: InferredCsvColumnTypeSchema,
    semanticHints: z.array(z.string()),
    profiledRowCount: nonNegativeInteger,
    nonEmptyCount: nonNegativeInteger,
    missingCount: nonNegativeInteger,
    completeness: ratio,
    nativeTypeCounts: z.record(CsvValueKindSchema, nonNegativeInteger),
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
        standardDeviation: finiteNumber.min(0).nullable(),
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
        averageLength: finiteNumber.min(0),
        blankStringCount: nonNegativeInteger,
        longestValuePreview: z.string(),
      })
      .optional(),
    date: z
      .strictObject({
        count: positiveInteger,
        min: z.string(),
        max: z.string(),
        rangeDays: finiteNumber.min(0),
      })
      .optional(),
    boolean: z
      .strictObject({
        trueCount: nonNegativeInteger,
        falseCount: nonNegativeInteger,
      })
      .optional(),
    firstNonEmptyValue: JsonValueSchema,
    lastNonEmptyValue: JsonValueSchema,
  });

export const CsvMetadataSchema: z.ZodType<CsvMetadata> = z.strictObject({
  filePath: z.string(),
  file: z.strictObject({
    path: z.string(),
    name: z.string(),
    extension: z.string(),
    sizeBytes: nonNegativeInteger,
    createdAt: z.string(),
    modifiedAt: z.string(),
  }),
  headers: z.array(z.string()),
  rawHeaders: z.array(z.string()),
  columnKeys: z.array(z.string()),
  header: z.strictObject({
    hasHeader: z.boolean(),
    rowNumber: positiveInteger.nullable(),
    dataStartRow: positiveInteger,
    delimiter: z.string(),
    linebreak: z.string(),
    blankHeaderCount: nonNegativeInteger,
    duplicateHeaders: z.array(
      z.strictObject({
        header: z.string(),
        occurrences: positiveInteger,
        columnIndexes: z.array(positiveInteger),
      }),
    ),
  }),
  rowCount: nonNegativeInteger,
  dataRowCount: nonNegativeInteger,
  firstRows: z.array(z.record(z.string(), JsonValueSchema)),
  lastRows: z.array(z.record(z.string(), JsonValueSchema)),
  sampleRows: z.array(
    z.strictObject({
      rowNumber: positiveInteger,
      values: z.record(z.string(), JsonValueSchema),
    }),
  ),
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
    parseErrorCount: nonNegativeInteger,
  }),
  columns: z.array(CsvColumnMetadataSchema),
  parseErrors: z.array(
    z.strictObject({
      type: z.string(),
      code: z.string(),
      message: z.string(),
      row: nonNegativeInteger.optional(),
    }),
  ),
});

export function parseCsvMetadata(value: unknown): CsvMetadata {
  return CsvMetadataSchema.parse(value);
}

export function safeParseCsvMetadata(
  value: unknown,
): ReturnType<typeof CsvMetadataSchema.safeParse> {
  return CsvMetadataSchema.safeParse(value);
}
