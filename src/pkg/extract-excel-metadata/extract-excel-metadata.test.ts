import { afterEach, describe, expect, test } from "vitest";
import { mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import ExcelJS from "exceljs";
import {
  extractExcelMetadata,
  type ExtractExcelMetadataResult,
  type ExcelColumnMetadata,
  type ExcelSheetMetadata,
} from "./index.ts";

/**
 * These tests generate workbooks on the fly instead of depending on the sample
 * workbook in `data/`. That keeps coverage deterministic and lets each fixture
 * model one spreadsheet shape or edge case.
 */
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

async function createTempWorkbookPath(fileName: string): Promise<string> {
  const directory = await mkdtemp(join(tmpdir(), "excel-metadata-"));
  tempDirs.push(directory);
  return join(directory, fileName);
}

async function writeWorkbook(
  fileName: string,
  buildWorkbook: (workbook: ExcelJS.Workbook) => void | Promise<void>,
): Promise<string> {
  const filePath = await createTempWorkbookPath(fileName);
  const workbook = new ExcelJS.Workbook();

  await buildWorkbook(workbook);
  await workbook.xlsx.writeFile(filePath);

  return filePath;
}

function getOnlySheet(
  metadata: ExtractExcelMetadataResult,
): ExcelSheetMetadata {
  expect(metadata).toHaveLength(1);

  const sheet = metadata[0];
  if (!sheet) {
    throw new Error("Expected metadata result to include one sheet");
  }

  return sheet;
}

function getColumn(
  sheet: ExcelSheetMetadata,
  columnKey: string,
): ExcelColumnMetadata {
  const column = sheet.columns.find(
    (candidate) => candidate.columnKey === columnKey,
  );

  if (!column) {
    throw new Error(`Expected column ${columnKey} to exist`);
  }

  return column;
}

/**
 * A broad fixture with real workbook structure and mixed column types.
 *
 * It intentionally includes title rows, a table, formulas, errors, comments,
 * validation, hidden rows/columns, hyperlinks, dates, booleans, text, and
 * numeric values so the "happy path" exercises most extractor stages.
 */
async function writeComplexWorkbook(): Promise<string> {
  const headers = [
    "ID",
    "Date",
    "Name",
    "Email",
    "Region",
    "Amount",
    "Discount %",
    "Active",
    "Category",
    "Website",
    "Total",
    "Notes",
    "Error",
  ];
  const rows = [
    [
      "INV-2026-0001",
      new Date("2026-01-01T00:00:00.000Z"),
      "Alice",
      "alice@example.com",
      "Kathmandu",
      100,
      0.1,
      true,
      "A",
      { text: "Alice page", hyperlink: "https://example.com/alice" },
      { formula: "F3*(1-G3)", result: 90 },
      "reviewed",
      { error: "#N/A" },
    ],
    [
      "INV-2026-0002",
      new Date("2026-01-02T00:00:00.000Z"),
      "Bob",
      "bob@example.com",
      "Pokhara",
      200.5,
      0,
      false,
      "B",
      { text: "Bob page", hyperlink: "https://example.com/bob" },
      { formula: "F4*(1-G4)", result: 200.5 },
      "",
      { error: "#VALUE!" },
    ],
    [
      "INV-2026-0003",
      new Date("2026-01-03T00:00:00.000Z"),
      "Cara",
      "cara@example.com",
      "Kathmandu",
      0,
      0.2,
      true,
      "A",
      { text: "Cara page", hyperlink: "https://example.com/cara" },
      { formula: "F5*(1-G5)", result: 0 },
      "needs follow-up",
      { error: "#REF!" },
    ],
    [
      "INV-2026-0004",
      new Date("2026-01-04T00:00:00.000Z"),
      "Dev",
      "dev@example.com",
      "Butwal",
      -10,
      0,
      false,
      "B",
      { text: "Dev page", hyperlink: "https://example.com/dev" },
      { formula: "F6*(1-G6)", result: -10 },
      "refund",
      { error: "#DIV/0!" },
    ],
  ];

  return writeWorkbook("complex.xlsx", (workbook) => {
    workbook.creator = "Codex Test Suite";
    workbook.lastModifiedBy = "Codex";
    workbook.title = "Metadata Fixture";
    workbook.subject = "Extractor coverage";
    workbook.created = new Date("2026-01-01T00:00:00.000Z");
    workbook.modified = new Date("2026-01-02T00:00:00.000Z");

    const worksheet = workbook.addWorksheet("People & Sales", {
      views: [{ state: "frozen", ySplit: 2 }],
    });

    worksheet.getCell("A1").value = "People and sales export";
    worksheet.mergeCells("A1:C1");
    worksheet.addTable({
      name: "PeopleSalesTable",
      displayName: "PeopleSalesTable",
      ref: "A2",
      headerRow: true,
      totalsRow: false,
      columns: headers.map((name) => ({ name })),
      rows,
    });
    worksheet.getRow(4).hidden = true;
    worksheet.getColumn("L").hidden = true;
    worksheet.getCell("L3").note = "Checked during test generation";
    worksheet.getCell("I3").dataValidation = {
      type: "list",
      allowBlank: false,
      formulae: ['"A,B"'],
    };
  });
}

function expectWorkbookMetadata(
  sheet: ExcelSheetMetadata,
  filePath: string,
): void {
  expect(sheet.filePath).toBe(filePath);
  expect(sheet.workbook.file.name).toBe("complex.xlsx");
  expect(sheet.workbook.file.extension).toBe("xlsx");
  expect(sheet.workbook.creator).toBe("Codex Test Suite");
  expect(sheet.workbook.lastModifiedBy).toBe("Codex");
  expect(sheet.workbook.title).toBe("Metadata Fixture");
  expect(sheet.workbook.sheetNames).toEqual(["People & Sales"]);
}

function expectSheetOverview(sheet: ExcelSheetMetadata): void {
  expect(sheet.sheetName).toBe("People & Sales");
  expect(sheet.sheetIndex).toBe(1);
  expect(sheet.header).toMatchObject({
    rowNumber: 2,
    dataStartRow: 3,
    hasHeader: true,
    detectionMethod: "auto",
    blankHeaderCount: 0,
  });
  expect(sheet.header.confidence).toBeGreaterThan(0.55);
  expect(sheet.headers).toContain("Discount %");
  expect(sheet.columnKeys).toContain("Discount");
  expect(sheet.dataRowCount).toBe(4);
  expect(sheet.dimensions.usedRange).toBe("A1:M6");
  expect(sheet.profile).toMatchObject({
    rowStart: 3,
    rowEnd: 6,
    scannedRows: 4,
    scannedColumns: 13,
    scanLimit: "all",
    scanLimitReached: false,
  });
}

function expectQualityAndStructure(sheet: ExcelSheetMetadata): void {
  expect(sheet.quality).toMatchObject({
    hiddenRowCount: 1,
    hiddenColumnCount: 1,
    formulaCellCount: 4,
    hyperlinkCellCount: 4,
    errorCellCount: 4,
    commentCellCount: 1,
    dataValidationCellCount: 1,
  });
  expect(sheet.quality.completeness).toBeGreaterThan(0.9);
  expect(sheet.structure.mergedRanges).toContain("A1:C1");
  expect(sheet.structure.mergedRangeCount).toBe(1);
  expect(sheet.structure.frozenPanes).toHaveLength(1);
  expect(sheet.structure.tableCount).toBe(1);
  expect(sheet.structure.tables[0]).toMatchObject({
    name: "PeopleSalesTable",
    ref: "A2",
    headerRow: true,
    totalsRow: false,
    columnCount: 13,
    rowCount: 4,
  });
  expect(sheet.structure.dataValidationCount).toBeGreaterThanOrEqual(1);
}

function expectColumnProfiles(sheet: ExcelSheetMetadata): void {
  const id = getColumn(sheet, "ID");
  expect(id.inferredType).toBe("text");
  expect(id.semanticHints).toContain("identifier");
  expect(id.unique).toMatchObject({
    count: 4,
    isExact: true,
    ratio: 1,
  });

  const date = getColumn(sheet, "Date");
  expect(date.inferredType).toBe("date");
  expect(date.semanticHints).toContain("temporal");
  expect(date.date).toMatchObject({
    count: 4,
    min: "2026-01-01T00:00:00.000Z",
    max: "2026-01-04T00:00:00.000Z",
    rangeDays: 3,
  });

  const email = getColumn(sheet, "Email");
  expect(email.semanticHints).toContain("email");
  expect(email.semanticHints).toContain("possible_pii");

  const amount = getColumn(sheet, "Amount");
  expect(amount.inferredType).toBe("decimal");
  expect(amount.numeric).toMatchObject({
    count: 4,
    min: -10,
    max: 200.5,
    sum: 290.5,
    zeroCount: 1,
    negativeCount: 1,
    positiveCount: 2,
    integerCount: 3,
  });

  const active = getColumn(sheet, "Active");
  expect(active.inferredType).toBe("boolean");
  expect(active.boolean).toEqual({
    trueCount: 2,
    falseCount: 2,
  });

  const category = getColumn(sheet, "Category");
  expect(category.inferredType).toBe("categorical");
  expect(category.unique.topValues).toEqual([
    { value: "A", count: 2 },
    { value: "B", count: 2 },
  ]);
  expect(category.dataValidationCount).toBe(1);

  const website = getColumn(sheet, "Website");
  expect(website.semanticHints).toContain("url");
  expect(website.hyperlinkCount).toBe(4);

  const total = getColumn(sheet, "Total");
  expect(total.inferredType).toBe("formula");
  expect(total.formulaCount).toBe(4);

  const notes = getColumn(sheet, "Notes");
  expect(notes.hidden).toBe(true);
  expect(notes.commentCount).toBe(1);

  const error = getColumn(sheet, "Error");
  expect(error.inferredType).toBe("error");
  expect(error.errors).toEqual({
    "#N/A": 1,
    "#VALUE!": 1,
    "#REF!": 1,
    "#DIV/0!": 1,
  });
}

function expectArtifactSamples(sheet: ExcelSheetMetadata): void {
  expect(sheet.formulas).toHaveLength(4);
  expect(sheet.formulas[0]).toEqual({
    address: "K3",
    formula: "F3*(1-G3)",
    result: 90,
  });
  expect(sheet.errors).toHaveLength(4);
  expect(sheet.comments).toEqual([
    {
      address: "L3",
      text: "Checked during test generation",
    },
  ]);
  expect(sheet.dataValidations).toEqual([
    {
      address: "I3",
      type: "list",
      allowBlank: false,
      formulae: ['"A,B"'],
    },
  ]);
}

function expectSampleRows(sheet: ExcelSheetMetadata): void {
  expect(sheet.firstRows).toHaveLength(2);
  expect(sheet.lastRows).toHaveLength(2);
  expect(sheet.sampleRows.map((row) => row.rowNumber)).toEqual([3, 4, 5, 6]);
  expect(sheet.firstRows[0]).toMatchObject({
    ID: "INV-2026-0001",
    Name: "Alice",
    Website: {
      text: "Alice page",
      hyperlink: "https://example.com/alice",
    },
    Total: {
      formula: "F3*(1-G3)",
      result: 90,
    },
    Error: {
      error: "#N/A",
    },
  });
}

describe("extractExcelMetadata", () => {
  test("profiles workbook, sheet, columns, samples, and workbook artifacts", async () => {
    const filePath = await writeComplexWorkbook();
    const sheet = getOnlySheet(
      await extractExcelMetadata(filePath, {
        firstRows: 2,
        lastRows: 2,
        maxTopValues: 3,
      }),
    );

    expectWorkbookMetadata(sheet, filePath);
    expectSheetOverview(sheet);
    expectQualityAndStructure(sheet);
    expectColumnProfiles(sheet);
    expectArtifactSamples(sheet);
    expectSampleRows(sheet);
  });

  test("keeps duplicate and blank headers addressable with stable column keys", async () => {
    const filePath = await writeWorkbook(
      "duplicate-headers.xlsx",
      (workbook) => {
        const worksheet = workbook.addWorksheet("Duplicate Headers");
        worksheet.addRow(["Name", "Name", ""]);
        worksheet.addRow(["Alice", "A.", "first"]);
        worksheet.addRow(["Bob", "B.", "second"]);
      },
    );
    const sheet = getOnlySheet(
      await extractExcelMetadata(filePath, {
        headerRow: 1,
        firstRows: 1,
        lastRows: 1,
      }),
    );

    expect(sheet.header).toMatchObject({
      rowNumber: 1,
      dataStartRow: 2,
      hasHeader: true,
      detectionMethod: "explicit",
      blankHeaderCount: 1,
    });
    expect(sheet.header.duplicateHeaders).toEqual([
      {
        header: "Name",
        occurrences: 2,
        columnIndexes: [1, 2],
      },
    ]);
    expect(sheet.headers).toEqual(["Name", "Name", ""]);
    expect(sheet.columnKeys).toEqual(["Name", "Name_2", "Column3"]);
    expect(sheet.firstRows).toEqual([
      {
        Name: "Alice",
        Name_2: "A.",
        Column3: "first",
      },
    ]);
    expect(sheet.lastRows).toEqual([
      {
        Name: "Bob",
        Name_2: "B.",
        Column3: "second",
      },
    ]);
  });

  test("supports sheets with no header row", async () => {
    const filePath = await writeWorkbook("no-header.xlsx", (workbook) => {
      const worksheet = workbook.addWorksheet("No Header");
      worksheet.addRow([10, "A"]);
      worksheet.addRow([20, "B"]);
    });
    const sheet = getOnlySheet(
      await extractExcelMetadata(filePath, {
        headerRow: null,
        firstRows: 1,
        lastRows: 1,
      }),
    );

    expect(sheet.header).toMatchObject({
      rowNumber: null,
      dataStartRow: 1,
      hasHeader: false,
      confidence: 0,
      detectionMethod: "none",
    });
    expect(sheet.headers).toEqual(["Column1", "Column2"]);
    expect(sheet.columnKeys).toEqual(["Column1", "Column2"]);
    expect(sheet.dataRowCount).toBe(2);
    expect(sheet.firstRows).toEqual([{ Column1: 10, Column2: "A" }]);
    expect(sheet.lastRows).toEqual([{ Column1: 20, Column2: "B" }]);
    expect(getColumn(sheet, "Column1").inferredType).toBe("integer");
  });

  test("detects missing values in leading identifier columns", async () => {
    const filePath = await writeWorkbook("missing-leading-id.xlsx", (workbook) => {
      const worksheet = workbook.addWorksheet("Missing Leading ID");

      worksheet.addRow(["Invoice ID", "Amount"]);
      worksheet.addRow(["INV-1", 10]);
      worksheet.addRow([null, 20]);
      worksheet.addRow(["INV-3", 30]);
    });
    const sheet = getOnlySheet(
      await extractExcelMetadata(filePath, {
        headerRow: 1,
        firstRows: 3,
        lastRows: 1,
      }),
    );
    const invoiceId = getColumn(sheet, "Invoice_ID");

    expect(invoiceId).toMatchObject({
      profiledRowCount: 3,
      nonEmptyCount: 2,
      missingCount: 1,
      completeness: 0.666667,
    });
    expect(invoiceId.nativeTypeCounts.blank).toBe(1);
    expect(sheet.firstRows).toEqual([
      { Invoice_ID: "INV-1", Amount: 10 },
      { Invoice_ID: null, Amount: 20 },
      { Invoice_ID: "INV-3", Amount: 30 },
    ]);
  });

  test("honors scan row and distinct value limits while sampling full sheet edges", async () => {
    const filePath = await writeWorkbook("scan-limits.xlsx", (workbook) => {
      const worksheet = workbook.addWorksheet("Scan Limits");
      worksheet.addRow(["ID", "Value"]);

      for (let index = 1; index <= 6; index += 1) {
        worksheet.addRow([`ID-${index}`, index]);
      }
    });
    const sheet = getOnlySheet(
      await extractExcelMetadata(filePath, {
        scanRows: 3,
        maxDistinctValues: 2,
        firstRows: 1,
        lastRows: 1,
      }),
    );

    expect(sheet.dataRowCount).toBe(6);
    expect(sheet.profile).toMatchObject({
      scannedRows: 3,
      rowEnd: 4,
      scanLimit: 3,
      scanLimitReached: true,
    });

    const id = getColumn(sheet, "ID");
    expect(id.profiledRowCount).toBe(3);
    expect(id.unique).toMatchObject({
      count: null,
      observedCount: 3,
      isExact: false,
      ratio: null,
    });
    expect(id.unique.examples).toEqual(["ID-1", "ID-2"]);
    expect(sheet.firstRows).toEqual([{ ID: "ID-1", Value: 1 }]);
    expect(sheet.lastRows).toEqual([{ ID: "ID-6", Value: 6 }]);
  });

  test("preserves legacy firstRows and lastRows numeric arguments", async () => {
    const filePath = await writeWorkbook("legacy-args.xlsx", (workbook) => {
      const worksheet = workbook.addWorksheet("Legacy Args");
      worksheet.addRow(["Name", "Score"]);
      worksheet.addRow(["A", 1]);
      worksheet.addRow(["B", 2]);
      worksheet.addRow(["C", 3]);
      worksheet.addRow(["D", 4]);
    });
    const sheet = getOnlySheet(await extractExcelMetadata(filePath, 1, 2));

    expect(sheet.firstRows).toEqual([{ Name: "A", Score: 1 }]);
    expect(sheet.lastRows).toEqual([
      { Name: "C", Score: 3 },
      { Name: "D", Score: 4 },
    ]);
  });
});
