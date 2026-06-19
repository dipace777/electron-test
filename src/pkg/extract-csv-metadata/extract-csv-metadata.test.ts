import { afterEach, describe, expect, test } from "vitest";
import { mkdtemp, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  collectCsvMissingCells,
  createCsvDataJsonSchema,
  extractCsvMetadata,
  parseCsvMetadata,
} from "./index.ts";
import type { CsvColumnMetadata, CsvMetadata } from "./types.ts";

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

async function writeCsv(fileName: string, content: string): Promise<string> {
  const directory = await mkdtemp(join(tmpdir(), "csv-metadata-"));
  const filePath = join(directory, fileName);

  tempDirs.push(directory);
  await writeFile(filePath, content);

  return filePath;
}

function getColumn(
  metadata: CsvMetadata,
  columnKey: string,
): CsvColumnMetadata {
  const column = metadata.columns.find(
    (candidate) => candidate.columnKey === columnKey,
  );

  if (!column) {
    throw new Error(`Expected column ${columnKey} to exist`);
  }

  return column;
}

describe("extractCsvMetadata", () => {
  test("profiles CSV columns, samples, schemas, and missing cells", async () => {
    const filePath = await writeCsv(
      "orders.csv",
      [
        "Invoice ID,Date,Customer,Amount,Active,Status,Email,Notes",
        "INV-1,2026-01-01,Alice,100,true,Open,alice@example.com,reviewed",
        ",2026-01-02,Bob,200.5,false,Closed,bob@example.com,missing id",
        "INV-3,2026-01-03,Alice,,yes,Open,cara@example.com,needs follow-up",
      ].join("\n"),
    );
    const metadata = parseCsvMetadata(
      await extractCsvMetadata(filePath, {
        firstRows: 2,
        lastRows: 1,
        maxTopValues: 3,
      }),
    );

    expect(metadata.file.name).toBe("orders.csv");
    expect(metadata.header).toMatchObject({
      hasHeader: true,
      rowNumber: 1,
      dataStartRow: 2,
      delimiter: ",",
      blankHeaderCount: 0,
      duplicateHeaders: [],
    });
    expect(metadata.rowCount).toBe(4);
    expect(metadata.dataRowCount).toBe(3);
    expect(metadata.columnKeys).toEqual([
      "Invoice_ID",
      "Date",
      "Customer",
      "Amount",
      "Active",
      "Status",
      "Email",
      "Notes",
    ]);

    expect(getColumn(metadata, "Invoice_ID")).toMatchObject({
      inferredType: "text",
      nonEmptyCount: 2,
      missingCount: 1,
      completeness: 0.666667,
    });
    expect(getColumn(metadata, "Invoice_ID").semanticHints).toContain(
      "identifier",
    );
    expect(getColumn(metadata, "Date")).toMatchObject({
      inferredType: "date",
      semanticHints: ["temporal"],
      missingCount: 0,
    });
    expect(getColumn(metadata, "Amount")).toMatchObject({
      inferredType: "decimal",
      missingCount: 1,
      numeric: {
        count: 2,
        min: 100,
        max: 200.5,
        sum: 300.5,
      },
    });
    expect(getColumn(metadata, "Active")).toMatchObject({
      inferredType: "boolean",
      boolean: {
        trueCount: 2,
        falseCount: 1,
      },
    });
    expect(getColumn(metadata, "Status")).toMatchObject({
      inferredType: "categorical",
      unique: {
        count: 2,
      },
    });
    expect(getColumn(metadata, "Email").semanticHints).toEqual(
      expect.arrayContaining(["possible_pii", "email"]),
    );
    expect(getColumn(metadata, "Notes").semanticHints).toContain("free_text");
    expect(metadata.sampleRows.map((row) => row.rowNumber)).toEqual([2, 3, 4]);
    expect(metadata.firstRows[1]).toMatchObject({
      Invoice_ID: null,
      Amount: 200.5,
      Active: false,
    });

    const dataSchema = createCsvDataJsonSchema(metadata, {
      includeCategoricalEnums: true,
      nullable: "whenObserved",
    });
    expect(dataSchema).toMatchObject({
      title: "orders.csv row",
      type: "object",
      required: metadata.columnKeys,
      additionalProperties: false,
    });
    expect(JSON.stringify(dataSchema)).toContain('"enum":["Open","Closed"]');
    expect(JSON.stringify(dataSchema)).toContain('"type":"null"');
    expect(await collectCsvMissingCells(filePath, metadata)).toEqual([
      {
        address: "Invoice_ID3",
        rowNumber: 3,
        columnKey: "Invoice_ID",
        header: "Invoice ID",
      },
      {
        address: "Amount4",
        rowNumber: 4,
        columnKey: "Amount",
        header: "Amount",
      },
    ]);
  });

  test("keeps duplicate and blank headers addressable", async () => {
    const filePath = await writeCsv(
      "duplicate-headers.csv",
      ["Name,Name,", "Alice,A.,first", "Bob,B.,second"].join("\n"),
    );
    const metadata = await extractCsvMetadata(filePath);

    expect(metadata.header.duplicateHeaders).toEqual([
      {
        header: "Name",
        occurrences: 2,
        columnIndexes: [1, 2],
      },
    ]);
    expect(metadata.columnKeys).toEqual(["Name", "Name_2", "Column3"]);
    expect(metadata.firstRows[0]).toEqual({
      Name: "Alice",
      Name_2: "A.",
      Column3: "first",
    });
  });

  test("supports headerless CSV files", async () => {
    const filePath = await writeCsv(
      "headerless.csv",
      ["A,10", "B,20"].join("\n"),
    );
    const metadata = await extractCsvMetadata(filePath, {
      header: false,
      firstRows: 1,
      lastRows: 1,
    });

    expect(metadata.header).toMatchObject({
      hasHeader: false,
      rowNumber: null,
      dataStartRow: 1,
    });
    expect(metadata.headers).toEqual(["Column1", "Column2"]);
    expect(metadata.columnKeys).toEqual(["Column1", "Column2"]);
    expect(metadata.dataRowCount).toBe(2);
    expect(metadata.firstRows).toEqual([{ Column1: "A", Column2: 10 }]);
    expect(metadata.lastRows).toEqual([{ Column1: "B", Column2: 20 }]);
    expect(getColumn(metadata, "Column2").inferredType).toBe("integer");
  });
});
