import { afterEach, describe, expect, test } from "vitest";
import { mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import ExcelJS from "exceljs";
import {
  collectMissingCells,
  collectSheetMissingCells,
  extractExcelMetadata,
} from "./index.ts";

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
  const directory = await mkdtemp(join(tmpdir(), "excel-missing-cells-"));
  const filePath = join(directory, fileName);
  const workbook = new ExcelJS.Workbook();

  tempDirs.push(directory);
  buildWorkbook(workbook);
  await workbook.xlsx.writeFile(filePath);

  return filePath;
}

describe("missing cell metadata", () => {
  test("collects missing cells from all extracted sheets", async () => {
    const filePath = await writeWorkbook("missing-cells.xlsx", (workbook) => {
      const orders = workbook.addWorksheet("Orders");
      orders.addRow(["Invoice ID", "Amount"]);
      orders.addRow(["INV-1", 10]);
      orders.addRow([null, 20]);
      orders.addRow(["INV-3", ""]);

      const customers = workbook.addWorksheet("Customers");
      customers.addRow(["Name", "Email"]);
      customers.addRow(["Alice", "alice@example.com"]);
      customers.addRow(["Bob", null]);
    });
    const metadata = await extractExcelMetadata(filePath, {
      headerRow: 1,
    });

    expect(await collectMissingCells(filePath, metadata)).toEqual([
      {
        sheetName: "Orders",
        address: "A3",
        rowNumber: 3,
        columnKey: "Invoice_ID",
        header: "Invoice ID",
      },
      {
        sheetName: "Orders",
        address: "B4",
        rowNumber: 4,
        columnKey: "Amount",
        header: "Amount",
      },
      {
        sheetName: "Customers",
        address: "B3",
        rowNumber: 3,
        columnKey: "Email",
        header: "Email",
      },
    ]);
  });

  test("collects missing cells from a single loaded worksheet", async () => {
    const filePath = await writeWorkbook("single-sheet-missing.xlsx", (workbook) => {
      const worksheet = workbook.addWorksheet("Orders");

      worksheet.addRow(["Invoice ID", "Amount"]);
      worksheet.addRow(["INV-1", 10]);
      worksheet.addRow([null, 20]);
    });
    const metadata = await extractExcelMetadata(filePath, {
      headerRow: 1,
    });
    const workbook = new ExcelJS.Workbook();

    await workbook.xlsx.readFile(filePath);

    const worksheet = workbook.getWorksheet("Orders");
    const sheet = metadata[0];

    if (!worksheet || !sheet) {
      throw new Error("Expected Orders worksheet and metadata");
    }

    expect(collectSheetMissingCells(worksheet, sheet)).toEqual([
      {
        sheetName: "Orders",
        address: "A3",
        rowNumber: 3,
        columnKey: "Invoice_ID",
        header: "Invoice ID",
      },
    ]);
  });
});
