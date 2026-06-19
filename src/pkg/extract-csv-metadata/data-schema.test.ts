import { describe, expect, test } from "vitest";
import {
  createCsvColumnDataJsonSchema,
  createCsvDataJsonSchema,
} from "./data-schema.ts";
import type { CsvColumnMetadata, CsvMetadata } from "./types.ts";

describe("CSV data JSON Schema", () => {
  test("creates JSON Schema for full CSV row content", () => {
    const status = column({
      index: 1,
      header: "Status",
      columnKey: "Status",
      inferredType: "categorical",
      semanticHints: ["categorical"],
      unique: {
        count: 2,
        observedCount: 2,
        isExact: true,
        ratio: 1,
        examples: ["Paid", "Pending"],
        topValues: [
          { value: "Paid", count: 1 },
          { value: "Pending", count: 1 },
        ],
      },
    });
    const metadata = csvMetadata([status]);

    expect(
      createCsvDataJsonSchema(metadata, {
        includeCategoricalEnums: true,
        nullable: "never",
        includeMetadataAnnotations: false,
      }),
    ).toEqual({
      $schema: "https://json-schema.org/draft/2020-12/schema",
      title: "orders.csv row",
      type: "object",
      properties: {
        Status: {
          enum: ["Paid", "Pending"],
        },
      },
      required: ["Status"],
      additionalProperties: false,
    });
  });

  test("adds nullability and metadata annotations for observed blanks", () => {
    const email = column({
      header: "Email",
      columnKey: "Email",
      inferredType: "text",
      semanticHints: ["email", "possible_pii"],
      nonEmptyCount: 2,
      missingCount: 1,
      completeness: 0.666667,
      nativeTypeCounts: {
        blank: 1,
        number: 0,
        string: 2,
        boolean: 0,
        date: 0,
      },
    });

    expect(
      createCsvColumnDataJsonSchema(email, {
        nullable: "whenObserved",
      }),
    ).toMatchObject({
      anyOf: [{ type: "string", format: "email" }, { type: "null" }],
      title: "Email",
      "x-csv-columnKey": "Email",
      "x-csv-inferredType": "text",
      "x-csv-semanticHints": ["email", "possible_pii"],
      "x-csv-completeness": 0.666667,
    });
  });
});

function column(overrides: Partial<CsvColumnMetadata>): CsvColumnMetadata {
  return {
    index: 1,
    header: "Column",
    columnKey: "Column",
    headerIsBlank: false,
    headerIsGenerated: false,
    inferredType: "text",
    semanticHints: [],
    profiledRowCount: 2,
    nonEmptyCount: 2,
    missingCount: 0,
    completeness: 1,
    nativeTypeCounts: {
      blank: 0,
      number: 0,
      string: 2,
      boolean: 0,
      date: 0,
    },
    unique: {
      count: 2,
      observedCount: 2,
      isExact: true,
      ratio: 1,
      examples: ["a", "b"],
      topValues: [
        { value: "a", count: 1 },
        { value: "b", count: 1 },
      ],
    },
    firstNonEmptyValue: "a",
    lastNonEmptyValue: "b",
    ...overrides,
  };
}

function csvMetadata(columns: CsvColumnMetadata[]): CsvMetadata {
  return {
    filePath: "/tmp/orders.csv",
    file: {
      path: "/tmp/orders.csv",
      name: "orders.csv",
      extension: "csv",
      sizeBytes: 1,
      createdAt: "2026-01-01T00:00:00.000Z",
      modifiedAt: "2026-01-01T00:00:00.000Z",
    },
    headers: columns.map((candidate) => candidate.header),
    rawHeaders: columns.map((candidate) => candidate.header),
    columnKeys: columns.map((candidate) => candidate.columnKey),
    header: {
      hasHeader: true,
      rowNumber: 1,
      dataStartRow: 2,
      delimiter: ",",
      linebreak: "\n",
      blankHeaderCount: 0,
      duplicateHeaders: [],
    },
    rowCount: 3,
    dataRowCount: 2,
    firstRows: [],
    lastRows: [],
    sampleRows: [],
    profile: {
      rowStart: 2,
      rowEnd: 3,
      scannedRows: 2,
      scannedColumns: columns.length,
      scanLimit: "all",
      scanLimitReached: false,
    },
    quality: {
      profiledCellCount: 2 * columns.length,
      nonEmptyCellCount: 2 * columns.length,
      emptyCellCount: 0,
      completeness: 1,
      profiledEmptyRowCount: 0,
      profiledNonEmptyRowCount: 2,
      parseErrorCount: 0,
    },
    columns,
    parseErrors: [],
  };
}
