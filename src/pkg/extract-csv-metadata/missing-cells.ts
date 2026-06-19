import { readFile } from "node:fs/promises";
import { parseCsvText } from "./extract.ts";
import { normalizeCsvOptions } from "./options.ts";
import type {
  CsvMetadata,
  ExtractCsvMetadataOptions,
  MissingCsvCellMetadata,
} from "./types.ts";
import { isMissingCsvValue } from "./values.ts";

export async function collectCsvMissingCells(
  filePath: string,
  metadata: CsvMetadata,
  options: ExtractCsvMetadataOptions = {},
): Promise<MissingCsvCellMetadata[]> {
  const csvText = await readFile(filePath, "utf8");
  const parsed = parseCsvText(csvText, normalizeCsvOptions(options));

  return collectCsvMissingCellsFromRows(parsed.rows, metadata);
}

export function collectCsvMissingCellsFromRows(
  rows: string[][],
  metadata: CsvMetadata,
): MissingCsvCellMetadata[] {
  const missingCells: MissingCsvCellMetadata[] = [];
  const dataRows = metadata.header.hasHeader ? rows.slice(1) : rows;

  dataRows.forEach((row, rowIndex) => {
    const rowNumber = metadata.header.dataStartRow + rowIndex;

    for (const column of metadata.columns) {
      const value = row[column.index - 1] ?? "";

      if (isMissingCsvValue(value)) {
        missingCells.push({
          address: `${column.columnKey}${rowNumber}`,
          rowNumber,
          columnKey: column.columnKey,
          header: column.header,
        });
      }
    }
  });

  return missingCells;
}
