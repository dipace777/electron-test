import { afterEach, describe, expect, test } from "vitest";
import { mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import ExcelJS from "exceljs";
import {
  createSheetDataJsonSchema,
  createWorkbookDataJsonSchema,
  createWorkbookDataJsonSchemas,
  extractExcelMetadata,
} from "./index.ts";
import type {
  ExcelSheetMetadata,
  ExtractExcelMetadataOptions,
} from "./types.ts";

const tempDirs: string[] = [];

afterEach(async () => {
  await Promise.all(
    tempDirs.splice(0).map((directory) =>
      rm(directory, {
        recursive: true,
        force: true,
      }),
    ),
  );
});

async function writeWorkbook(
  fileName: string,
  buildWorkbook: (workbook: ExcelJS.Workbook) => void,
): Promise<string> {
  const directory = await mkdtemp(join(tmpdir(), "excel-data-schema-"));
  const filePath = join(directory, fileName);
  const workbook = new ExcelJS.Workbook();

  tempDirs.push(directory);
  buildWorkbook(workbook);
  await workbook.xlsx.writeFile(filePath);

  return filePath;
}

async function extractOnlySheet(
  filePath: string,
  options: ExtractExcelMetadataOptions = {},
): Promise<ExcelSheetMetadata> {
  const metadata = await extractExcelMetadata(filePath, options);
  const sheet = metadata[0];

  if (!sheet) {
    throw new Error("Expected one extracted sheet");
  }

  return sheet;
}

function getProperties(
  schema: Record<string, unknown>,
): Record<string, Record<string, unknown>> {
  const properties = schema.properties;

  if (
    properties === null ||
    typeof properties !== "object" ||
    Array.isArray(properties)
  ) {
    throw new Error("Expected schema properties object");
  }

  return properties as Record<string, Record<string, unknown>>;
}

describe("actual data JSON Schema generation", () => {
  test("creates a per-sheet row schema from observed normalized value shapes", async () => {
    const sheet = await extractOnlySheet(
      await writeWorkbook("row-shapes.xlsx", (workbook) => {
        const worksheet = workbook.addWorksheet("Orders");

        worksheet.addRow([
          "ID",
          "Date",
          "Amount",
          "Paid",
          "Website",
          "Total",
        ]);
        worksheet.addRow([
          "INV-1",
          new Date("2026-01-01T00:00:00.000Z"),
          120.25,
          true,
          { text: "Invoice", hyperlink: "https://example.com/invoice/1" },
          { formula: "C2*2", result: 240.5 },
        ]);
        worksheet.addRow([
          "INV-2",
          new Date("2026-01-02T00:00:00.000Z"),
          80,
          false,
          { text: "Invoice", hyperlink: "https://example.com/invoice/2" },
          { formula: "C3*2", result: 160 },
        ]);
      }),
    );

    const schema = createSheetDataJsonSchema(sheet, {
      nullable: "whenObserved",
    });
    const properties = getProperties(schema);

    expect(schema).toMatchObject({
      $schema: "https://json-schema.org/draft/2020-12/schema",
      title: "Orders row",
      type: "object",
      required: ["ID", "Date", "Amount", "Paid", "Website", "Total"],
      additionalProperties: false,
    });
    expect(properties.ID).toMatchObject({
      type: "string",
      "x-excel-inferredType": "text",
    });
    expect(properties.Date).toMatchObject({
      type: "string",
      format: "date-time",
      "x-excel-inferredType": "date",
    });
    expect(properties.Amount).toMatchObject({
      type: "number",
      "x-excel-inferredType": "decimal",
    });
    expect(properties.Paid).toMatchObject({
      type: "boolean",
      "x-excel-inferredType": "boolean",
    });
    expect(properties.Website).toMatchObject({
      type: "object",
      properties: {
        text: { type: "string" },
        hyperlink: { type: "string", format: "uri" },
      },
      required: ["text", "hyperlink"],
    });
    expect(properties.Total).toMatchObject({
      type: "object",
      properties: {
        formula: { type: "string" },
        result: expect.any(Object),
      },
      required: ["formula", "result"],
    });
  });

  test("can emit enums for small exact categorical columns and nulls for blanks", async () => {
    const sheet = await extractOnlySheet(
      await writeWorkbook("categorical.xlsx", (workbook) => {
        const worksheet = workbook.addWorksheet("Categorical");

        worksheet.addRow(["Status", "Optional Note"]);
        worksheet.addRow(["Open", null]);
        worksheet.addRow(["Closed", "ready"]);
        worksheet.addRow(["Open", null]);
      }),
      { headerRow: 1 },
    );

    const schema = createSheetDataJsonSchema(sheet, {
      includeCategoricalEnums: true,
      nullable: "whenObserved",
    });
    const properties = getProperties(schema);

    expect(properties.Status).toMatchObject({
      enum: ["Open", "Closed"],
      "x-excel-inferredType": "categorical",
    });
    expect(JSON.stringify(properties.Optional_Note)).toContain('"null"');
  });

  test("creates workbook-level schemas for sheet row arrays", async () => {
    const metadata = await extractExcelMetadata(
      await writeWorkbook("workbook-schema.xlsx", (workbook) => {
        const worksheet = workbook.addWorksheet("Orders");

        worksheet.addRow(["ID", "Amount"]);
        worksheet.addRow(["INV-1", 10]);
      }),
    );

    const workbookSchema = createWorkbookDataJsonSchema(metadata);
    const schemaMap = createWorkbookDataJsonSchemas(metadata);

    expect(workbookSchema).toMatchObject({
      $schema: "https://json-schema.org/draft/2020-12/schema",
      title: "Excel workbook data",
      type: "object",
      required: ["Orders"],
      additionalProperties: false,
    });
    expect(getProperties(workbookSchema).Orders).toMatchObject({
      type: "array",
      items: expect.any(Object),
    });
    expect(Object.keys(schemaMap)).toEqual(["Orders"]);
    expect(schemaMap.Orders?.title).toBe("Orders row");
  });
});
