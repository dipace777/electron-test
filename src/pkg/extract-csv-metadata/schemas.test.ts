import { afterEach, describe, expect, test } from "vitest";
import { mkdtemp, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { extractCsvMetadata } from "./extract.ts";
import { parseCsvMetadata, safeParseCsvMetadata } from "./schemas.ts";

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

describe("CSV metadata schemas", () => {
  test("validates extracted metadata", async () => {
    const filePath = await writeCsv("schema.csv", ["Name,Amount", "Alice,10"].join("\n"));
    const metadata = await extractCsvMetadata(filePath);

    expect(parseCsvMetadata(metadata).file.name).toBe("schema.csv");
    expect(safeParseCsvMetadata(metadata).success).toBe(true);
  });

  test("rejects invalid metadata contracts", async () => {
    const filePath = await writeCsv("invalid.csv", ["Name", "Alice"].join("\n"));
    const metadata = await extractCsvMetadata(filePath);

    expect(
      safeParseCsvMetadata({
        ...metadata,
        dataRowCount: -1,
      }).success,
    ).toBe(false);
  });
});

async function writeCsv(fileName: string, content: string): Promise<string> {
  const directory = await mkdtemp(join(tmpdir(), "csv-schema-"));
  const filePath = join(directory, fileName);

  tempDirs.push(directory);
  await writeFile(filePath, content);

  return filePath;
}
