import type {
  CsvColumnMetadata,
  CsvMetadata,
  JsonSchemaObject,
  JsonValue,
} from "./types.ts";

export type CsvDataJsonSchemaOptions = {
  nullable?: "always" | "whenObserved" | "never";
  additionalProperties?: boolean;
  includeCategoricalEnums?: boolean;
  maxCategoricalEnumValues?: number;
  includeMetadataAnnotations?: boolean;
};

const DEFAULT_DATA_SCHEMA_OPTIONS: Required<CsvDataJsonSchemaOptions> = {
  nullable: "always",
  additionalProperties: false,
  includeCategoricalEnums: false,
  maxCategoricalEnumValues: 25,
  includeMetadataAnnotations: true,
};

export function createCsvDataJsonSchema(
  metadata: CsvMetadata,
  options: CsvDataJsonSchemaOptions = {},
): JsonSchemaObject {
  const normalizedOptions = normalizeDataSchemaOptions(options);
  const properties = Object.fromEntries(
    metadata.columns.map((column) => [
      column.columnKey,
      createCsvColumnDataJsonSchema(column, normalizedOptions),
    ]),
  );

  return {
    $schema: "https://json-schema.org/draft/2020-12/schema",
    title: `${metadata.file.name} row`,
    type: "object",
    properties,
    required: metadata.columnKeys,
    additionalProperties: normalizedOptions.additionalProperties,
  };
}

export function createCsvColumnDataJsonSchema(
  column: CsvColumnMetadata,
  options: CsvDataJsonSchemaOptions = {},
): JsonSchemaObject {
  const normalizedOptions = normalizeDataSchemaOptions(options);
  const enumSchema = buildCategoricalEnumSchema(column, normalizedOptions);
  const variants = enumSchema === null ? [schemaForColumn(column)] : [enumSchema];

  if (shouldAllowNull(column, normalizedOptions)) {
    variants.push({ type: "null" });
  }

  const schema = variants.length === 1 ? variants[0]! : { anyOf: variants };

  return normalizedOptions.includeMetadataAnnotations
    ? withColumnAnnotations(schema, column)
    : schema;
}

function normalizeDataSchemaOptions(
  options: CsvDataJsonSchemaOptions,
): Required<CsvDataJsonSchemaOptions> {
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

function schemaForColumn(column: CsvColumnMetadata): JsonSchemaObject {
  switch (column.inferredType) {
    case "empty":
      return { type: "null" };
    case "boolean":
      return { type: "boolean" };
    case "integer":
      return { type: "integer" };
    case "decimal":
      return { type: "number" };
    case "date":
      return { type: "string", format: "date-time" };
    case "datetime":
      return { type: "string", format: "date-time" };
    case "categorical":
    case "text":
      return stringSchemaForColumn(column);
    case "mixed":
      return {
        anyOf: [
          { type: "string" },
          { type: "number" },
          { type: "boolean" },
        ],
      };
  }
}

function stringSchemaForColumn(column: CsvColumnMetadata): JsonSchemaObject {
  if (column.semanticHints.includes("email")) {
    return { type: "string", format: "email" };
  }

  if (column.semanticHints.includes("url")) {
    return { type: "string", format: "uri" };
  }

  return { type: "string" };
}

function buildCategoricalEnumSchema(
  column: CsvColumnMetadata,
  options: Required<CsvDataJsonSchemaOptions>,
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

  return enumValues.length === uniqueCount ? { enum: enumValues } : null;
}

function shouldAllowNull(
  column: CsvColumnMetadata,
  options: Required<CsvDataJsonSchemaOptions>,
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
  column: CsvColumnMetadata,
): JsonSchemaObject {
  return {
    ...schema,
    title: column.header.trim() === "" ? column.columnKey : column.header,
    "x-csv-columnKey": column.columnKey,
    "x-csv-columnIndex": column.index,
    "x-csv-header": column.header,
    "x-csv-inferredType": column.inferredType,
    "x-csv-semanticHints": column.semanticHints,
    "x-csv-completeness": column.completeness,
  };
}

function isPrimitiveJsonValue(
  value: JsonValue,
): value is null | string | number | boolean {
  return value === null || ["string", "number", "boolean"].includes(typeof value);
}
