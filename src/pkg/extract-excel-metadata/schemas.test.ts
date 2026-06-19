import { afterEach, describe, expect, test } from "vitest";
import { mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import ExcelJS from "exceljs";
import {
  ExtractExcelMetadataResultSchema,
  createExtractExcelMetadataJsonSchema,
  extractExcelMetadata,
  parseExtractExcelMetadataResult,
  safeParseExtractExcelMetadataResult,
} from "./index.ts";
import type { ExtractExcelMetadataResult } from "./types.ts";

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

async function writeSchemaFixtureWorkbook(): Promise<string> {
  const directory = await mkdtemp(join(tmpdir(), "excel-metadata-schema-"));
  const filePath = join(directory, "schema-fixture.xlsx");
  const workbook = new ExcelJS.Workbook();
  const worksheet = workbook.addWorksheet("Schema Fixture");

  tempDirs.push(directory);
  worksheet.addRow(["ID", "Amount", "Active", "Website"]);
  worksheet.addRow([
    "INV-1",
    120.25,
    true,
    { text: "Invoice", hyperlink: "https://example.com/invoice/1" },
  ]);
  worksheet.addRow(["INV-2", 80, false, "https://example.com/invoice/2"]);

  await workbook.xlsx.writeFile(filePath);

  return filePath;
}

describe("metadata Zod schemas", () => {
  test("validate metadata produced by the extractor", async () => {
    const metadata = await extractExcelMetadata(
      await writeSchemaFixtureWorkbook(),
      {
        firstRows: 1,
        lastRows: 1,
      },
    );

    expect(ExtractExcelMetadataResultSchema.parse(metadata)).toEqual(metadata);
    expect(parseExtractExcelMetadataResult(metadata)).toEqual(metadata);
    expect(safeParseExtractExcelMetadataResult(metadata).success).toBe(true);
  });

  test("surface contract errors without throwing in safeParse", async () => {
    const metadata = await extractExcelMetadata(
      await writeSchemaFixtureWorkbook(),
      {
        firstRows: 1,
        lastRows: 1,
      },
    );
    const invalidMetadata = structuredClone(
      metadata,
    ) as ExtractExcelMetadataResult;

    invalidMetadata[0]!.quality.completeness = 1.5;

    const result = safeParseExtractExcelMetadataResult(invalidMetadata);

    expect(result.success).toBe(false);
    if (!result.success) {
      expect(result.error.issues[0]?.path).toEqual([
        0,
        "quality",
        "completeness",
      ]);
    }
  });

  test("exports a JSON Schema representation for downstream contracts", () => {
    const jsonSchema = createExtractExcelMetadataJsonSchema();

    expect(jsonSchema).toMatchObject({
      type: "array",
    });
    expect(JSON.stringify(jsonSchema)).toContain("sheetName");
    expect(JSON.stringify(jsonSchema)).toContain("columns");
  });
});
