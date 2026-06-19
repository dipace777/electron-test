import ExcelJS from "exceljs";
import type {
  ExcelSheetMetadata,
  ExtractExcelMetadataResult,
} from "./types.ts";
import { isMissingValue } from "./values.ts";

export type MissingCellMetadata = {
  sheetName: string;
  address: string;
  rowNumber: number;
  columnKey: string;
  header: string;
};

/** Reads a workbook and returns missing cell locations for all extracted sheets. */
export async function collectMissingCells(
  filePath: string,
  sheets: ExtractExcelMetadataResult,
): Promise<MissingCellMetadata[]> {
  const workbook = new ExcelJS.Workbook();

  await workbook.xlsx.readFile(filePath);

  return sheets.flatMap((sheet) => {
    const worksheet =
      workbook.getWorksheet(sheet.sheetName) ??
      workbook.worksheets[sheet.sheetIndex - 1];

    return worksheet ? collectSheetMissingCells(worksheet, sheet) : [];
  });
}

/** Returns missing cell locations for one worksheet using extracted sheet metadata. */
export function collectSheetMissingCells(
  worksheet: ExcelJS.Worksheet,
  sheet: ExcelSheetMetadata,
): MissingCellMetadata[] {
  const missingCells: MissingCellMetadata[] = [];
  const lastDataRow = Math.max(
    sheet.header.dataStartRow - 1,
    sheet.header.dataStartRow + sheet.dataRowCount - 1,
  );

  for (
    let rowNumber = sheet.header.dataStartRow;
    rowNumber <= lastDataRow;
    rowNumber += 1
  ) {
    const row = worksheet.getRow(rowNumber);

    for (const column of sheet.columns) {
      const cell = row.getCell(column.index);

      if (isMissingValue(cell.value)) {
        missingCells.push({
          sheetName: sheet.sheetName,
          address: cell.address,
          rowNumber,
          columnKey: column.columnKey,
          header: column.header,
        });
      }
    }
  }

  return missingCells;
}
