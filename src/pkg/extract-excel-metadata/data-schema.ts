import type {
  ExcelColumnMetadata,
  ExcelSheetMetadata,
  ExtractExcelMetadataResult,
  JsonValue,
  MetadataValueKind,
} from "./types.ts";

export type JsonSchemaObject = Record<string, unknown>;

export type SheetDataJsonSchemaOptions = {
  /**
   * Controls when row properties allow `null`.
   *
   * `always` is safest for sparse spreadsheets and scan-limited profiles.
   * `whenObserved` only allows null when blanks were observed in the column.
   * `never` keeps schemas strict unless the column is completely empty.
   */
  nullable?: "always" | "whenObserved" | "never";
  /** Whether row objects can include properties not present in the sheet columns. */
  additionalProperties?: boolean;
  /** Adds enum constraints for small exact categorical columns. */
  includeCategoricalEnums?: boolean;
  /** Maximum exact categorical values to include when enum generation is enabled. */
  maxCategoricalEnumValues?: number;
  /** Adds non-standard `x-excel-*` annotations from column metadata. */
  includeMetadataAnnotations?: boolean;
};

const DEFAULT_DATA_SCHEMA_OPTIONS: Required<SheetDataJsonSchemaOptions> = {
  nullable: "always",
  additionalProperties: false,
  includeCategoricalEnums: false,
  maxCategoricalEnumValues: 25,
  includeMetadataAnnotations: true,
};

const NATIVE_KIND_ORDER: MetadataValueKind[] = [
  "number",
  "string",
  "boolean",
  "date",
  "formula",
  "hyperlink",
  "richText",
  "error",
  "object",
];

/** Creates a JSON Schema for normalized row objects from one worksheet. */
export function createSheetDataJsonSchema(
  sheet: ExcelSheetMetadata,
  options: SheetDataJsonSchemaOptions = {},
): JsonSchemaObject {
  const normalizedOptions = normalizeDataSchemaOptions(options);
  const properties = Object.fromEntries(
    sheet.columns.map((column) => [
      column.columnKey,
      createColumnDataJsonSchema(column, normalizedOptions),
    ]),
  );

  return {
    $schema: "https://json-schema.org/draft/2020-12/schema",
    title: `${sheet.sheetName} row`,
    type: "object",
    properties,
    required: sheet.columnKeys,
    additionalProperties: normalizedOptions.additionalProperties,
  };
}

/** Creates one row JSON Schema per sheet, keyed by worksheet name. */
export function createWorkbookDataJsonSchemas(
  sheets: ExtractExcelMetadataResult,
  options: SheetDataJsonSchemaOptions = {},
): Record<string, JsonSchemaObject> {
  return Object.fromEntries(
    sheets.map((sheet) => [sheet.sheetName, createSheetDataJsonSchema(sheet, options)]),
  );
}

/**
 * Creates a workbook-level data schema where each sheet name maps to an array of
 * normalized row objects for that sheet.
 */
export function createWorkbookDataJsonSchema(
  sheets: ExtractExcelMetadataResult,
  options: SheetDataJsonSchemaOptions = {},
): JsonSchemaObject {
  const properties = Object.fromEntries(
    sheets.map((sheet) => {
      const rowSchema = createSheetDataJsonSchema(sheet, options);
      const rowSchemaWithoutDialect = { ...rowSchema };

      delete rowSchemaWithoutDialect.$schema;

      return [
        sheet.sheetName,
        {
          type: "array",
          items: rowSchemaWithoutDialect,
        },
      ];
    }),
  );

  return {
    $schema: "https://json-schema.org/draft/2020-12/schema",
    title: "Excel workbook data",
    type: "object",
    properties,
    required: sheets.map((sheet) => sheet.sheetName),
    additionalProperties: false,
  };
}

/** Creates the property schema for one normalized row value. */
export function createColumnDataJsonSchema(
  column: ExcelColumnMetadata,
  options: SheetDataJsonSchemaOptions = {},
): JsonSchemaObject {
  const normalizedOptions = normalizeDataSchemaOptions(options);
  const enumSchema = buildCategoricalEnumSchema(column, normalizedOptions);
  const variants =
    enumSchema === null ? buildObservedValueSchemas(column) : [enumSchema];

  if (shouldAllowNull(column, normalizedOptions)) {
    variants.push({ type: "null" });
  }

  const schema =
    variants.length === 0
      ? { type: "null" }
      : variants.length === 1
        ? variants[0]!
        : { anyOf: variants };

  return normalizedOptions.includeMetadataAnnotations
    ? withColumnAnnotations(schema, column)
    : schema;
}

function normalizeDataSchemaOptions(
  options: SheetDataJsonSchemaOptions,
): Required<SheetDataJsonSchemaOptions> {
  return {
    ...DEFAULT_DATA_SCHEMA_OPTIONS,
    ...options,
    maxCategoricalEnumValues: Math.max(
      1,
      Math.floor(
        options.maxCategoricalEnumValues ??
          DEFAULT_DATA_SCHEMA_OPTIONS.maxCategoricalEnumValues,
      ),
    ),
  };
}

function buildObservedValueSchemas(column: ExcelColumnMetadata): JsonSchemaObject[] {
  const schemas = NATIVE_KIND_ORDER.flatMap((kind) =>
    column.nativeTypeCounts[kind] > 0
      ? [schemaForNativeKind(kind, column)]
      : [],
  );

  if (schemas.length === 0 && column.nonEmptyCount > 0) {
    return [jsonValueSchema()];
  }

  return deduplicateSchemas(schemas);
}

function schemaForNativeKind(
  kind: MetadataValueKind,
  column: ExcelColumnMetadata,
): JsonSchemaObject {
  switch (kind) {
    case "number":
      return {
        type: column.inferredType === "integer" ? "integer" : "number",
      };
    case "string":
      return stringSchemaForColumn(column);
    case "boolean":
      return { type: "boolean" };
    case "date":
      return {
        type: "string",
        format: "date-time",
      };
    case "formula":
      return formulaValueSchema();
    case "hyperlink":
      return hyperlinkValueSchema();
    case "richText":
      return richTextValueSchema();
    case "error":
      return errorValueSchema();
    case "object":
      return jsonValueSchema();
    case "blank":
      return { type: "null" };
  }
}

function stringSchemaForColumn(column: ExcelColumnMetadata): JsonSchemaObject {
  if (column.semanticHints.includes("email")) {
    return {
      type: "string",
      format: "email",
    };
  }

  if (column.semanticHints.includes("url")) {
    return {
      type: "string",
      format: "uri",
    };
  }

  return { type: "string" };
}

function formulaValueSchema(): JsonSchemaObject {
  return {
    type: "object",
    properties: {
      formula: { type: "string" },
      result: jsonValueSchema(),
      sharedFormula: { type: "string" },
    },
    required: ["formula", "result"],
    additionalProperties: false,
  };
}

function hyperlinkValueSchema(): JsonSchemaObject {
  return {
    type: "object",
    properties: {
      text: { type: "string" },
      hyperlink: { type: "string", format: "uri" },
      tooltip: { type: "string" },
    },
    required: ["text", "hyperlink"],
    additionalProperties: false,
  };
}

function richTextValueSchema(): JsonSchemaObject {
  return {
    type: "object",
    properties: {
      text: { type: "string" },
      richText: {
        type: "array",
        items: {
          type: "object",
          properties: {
            text: { type: "string" },
          },
          required: ["text"],
          additionalProperties: false,
        },
      },
    },
    required: ["text", "richText"],
    additionalProperties: false,
  };
}

function errorValueSchema(): JsonSchemaObject {
  return {
    type: "object",
    properties: {
      error: { type: "string" },
    },
    required: ["error"],
    additionalProperties: false,
  };
}

function jsonValueSchema(): JsonSchemaObject {
  return {
    anyOf: [
      { type: "null" },
      { type: "string" },
      { type: "number" },
      { type: "boolean" },
      { type: "array" },
      { type: "object" },
    ],
  };
}

function buildCategoricalEnumSchema(
  column: ExcelColumnMetadata,
  options: Required<SheetDataJsonSchemaOptions>,
): JsonSchemaObject | null {
  const uniqueCount = column.unique.count;

  if (
    !options.includeCategoricalEnums ||
    column.inferredType !== "categorical" ||
    uniqueCount === null ||
    uniqueCount > options.maxCategoricalEnumValues ||
    column.unique.examples.length !== uniqueCount
  ) {
    return null;
  }

  const enumValues = column.unique.examples.filter(isPrimitiveJsonValue);

  return enumValues.length === uniqueCount
    ? {
        enum: enumValues,
      }
    : null;
}

function shouldAllowNull(
  column: ExcelColumnMetadata,
  options: Required<SheetDataJsonSchemaOptions>,
): boolean {
  if (column.nonEmptyCount === 0) {
    return true;
  }

  if (options.nullable === "always") {
    return true;
  }

  if (options.nullable === "whenObserved") {
    return column.missingCount > 0 || column.nativeTypeCounts.blank > 0;
  }

  return false;
}

function withColumnAnnotations(
  schema: JsonSchemaObject,
  column: ExcelColumnMetadata,
): JsonSchemaObject {
  return {
    ...schema,
    title: column.header.trim() === "" ? column.columnKey : column.header,
    "x-excel-columnKey": column.columnKey,
    "x-excel-columnIndex": column.index,
    "x-excel-columnLetter": column.letter,
    "x-excel-header": column.header,
    "x-excel-inferredType": column.inferredType,
    "x-excel-semanticHints": column.semanticHints,
    "x-excel-completeness": column.completeness,
  };
}

function deduplicateSchemas(schemas: JsonSchemaObject[]): JsonSchemaObject[] {
  const seen = new Set<string>();
  const deduplicated: JsonSchemaObject[] = [];

  for (const schema of schemas) {
    const key = JSON.stringify(schema);
    if (!seen.has(key)) {
      seen.add(key);
      deduplicated.push(schema);
    }
  }

  return deduplicated;
}

function isPrimitiveJsonValue(
  value: JsonValue,
): value is null | string | number | boolean {
  return value === null || ["string", "number", "boolean"].includes(typeof value);
}
