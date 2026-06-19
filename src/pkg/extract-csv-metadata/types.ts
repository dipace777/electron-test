export type JsonValue =
  | null
  | string
  | number
  | boolean
  | JsonValue[]
  | { [key: string]: JsonValue };

export type CsvValueKind = "blank" | "number" | "string" | "boolean" | "date";

export type InferredCsvColumnType =
  | "empty"
  | "boolean"
  | "integer"
  | "decimal"
  | "date"
  | "datetime"
  | "categorical"
  | "text"
  | "mixed";

export type ExtractCsvMetadataOptions = {
  /** Whether the first parsed row contains headers. Defaults to true. */
  header?: boolean;
  /** Explicit delimiter. Leave undefined to let PapaParse auto-detect. */
  delimiter?: string;
  /** Number of rows to include from the top data edge. */
  firstRows?: number;
  /** Number of rows to include from the bottom data edge. */
  lastRows?: number;
  /** Number of data rows to profile. Samples still come from full CSV edges. */
  scanRows?: number | "all";
  /** Maximum tracked distinct values per column before uniqueness becomes approximate. */
  maxDistinctValues?: number;
  /** Maximum top value frequencies and examples retained per column. */
  maxTopValues?: number;
  /** Maximum characters retained from long text values. */
  maxTextPreviewLength?: number;
  /** Skip empty CSV rows. `"greedy"` also skips rows made only of whitespace. */
  skipEmptyLines?: boolean | "greedy";
};

export type NormalizedCsvOptions = Required<
  Omit<ExtractCsvMetadataOptions, "delimiter" | "scanRows">
> & {
  delimiter?: string;
  scanRows: number | "all";
};

export type CsvFileMetadata = {
  path: string;
  name: string;
  extension: string;
  sizeBytes: number;
  createdAt: string;
  modifiedAt: string;
};

export type CsvHeaderMetadata = {
  hasHeader: boolean;
  rowNumber: number | null;
  dataStartRow: number;
  delimiter: string;
  linebreak: string;
  blankHeaderCount: number;
  duplicateHeaders: Array<{
    header: string;
    occurrences: number;
    columnIndexes: number[];
  }>;
};

export type CsvColumnMetadata = {
  index: number;
  header: string;
  columnKey: string;
  headerIsBlank: boolean;
  headerIsGenerated: boolean;
  inferredType: InferredCsvColumnType;
  semanticHints: string[];
  profiledRowCount: number;
  nonEmptyCount: number;
  missingCount: number;
  completeness: number;
  nativeTypeCounts: Record<CsvValueKind, number>;
  unique: {
    count: number | null;
    observedCount: number;
    isExact: boolean;
    ratio: number | null;
    examples: JsonValue[];
    topValues: Array<{
      value: JsonValue;
      count: number;
    }>;
  };
  numeric?: {
    count: number;
    min: number;
    max: number;
    sum: number;
    mean: number;
    standardDeviation: number | null;
    zeroCount: number;
    negativeCount: number;
    positiveCount: number;
    integerCount: number;
  };
  text?: {
    count: number;
    minLength: number;
    maxLength: number;
    averageLength: number;
    blankStringCount: number;
    longestValuePreview: string;
  };
  date?: {
    count: number;
    min: string;
    max: string;
    rangeDays: number;
  };
  boolean?: {
    trueCount: number;
    falseCount: number;
  };
  firstNonEmptyValue: JsonValue | null;
  lastNonEmptyValue: JsonValue | null;
};

export type CsvMetadata = {
  filePath: string;
  file: CsvFileMetadata;
  headers: string[];
  rawHeaders: string[];
  columnKeys: string[];
  header: CsvHeaderMetadata;
  rowCount: number;
  dataRowCount: number;
  firstRows: Array<Record<string, JsonValue>>;
  lastRows: Array<Record<string, JsonValue>>;
  sampleRows: Array<{
    rowNumber: number;
    values: Record<string, JsonValue>;
  }>;
  profile: {
    rowStart: number;
    rowEnd: number | null;
    scannedRows: number;
    scannedColumns: number;
    scanLimit: number | "all";
    scanLimitReached: boolean;
  };
  quality: {
    profiledCellCount: number;
    nonEmptyCellCount: number;
    emptyCellCount: number;
    completeness: number;
    profiledEmptyRowCount: number;
    profiledNonEmptyRowCount: number;
    parseErrorCount: number;
  };
  columns: CsvColumnMetadata[];
  parseErrors: Array<{
    type: string;
    code: string;
    message: string;
    row?: number;
  }>;
};

export type CsvParseResult = {
  rows: string[][];
  delimiter: string;
  linebreak: string;
  errors: CsvMetadata["parseErrors"];
};

export type CsvColumnAccumulator = {
  index: number;
  header: string;
  columnKey: string;
  headerIsBlank: boolean;
  headerIsGenerated: boolean;
  nonEmptyCount: number;
  missingCount: number;
  nativeTypeCounts: Record<CsvValueKind, number>;
  distinctValues: Map<string, { value: JsonValue; count: number }>;
  distinctOverflow: boolean;
  numeric: {
    count: number;
    min: number;
    max: number;
    sum: number;
    mean: number;
    m2: number;
    zeroCount: number;
    negativeCount: number;
    positiveCount: number;
    integerCount: number;
  };
  text: {
    count: number;
    minLength: number;
    maxLength: number;
    totalLength: number;
    blankStringCount: number;
    longestValuePreview: string;
  };
  date: {
    count: number;
    minTime: number;
    maxTime: number;
  };
  trueCount: number;
  falseCount: number;
  emailCount: number;
  urlCount: number;
  firstNonEmptyValue: JsonValue | null;
  lastNonEmptyValue: JsonValue | null;
};

export type MissingCsvCellMetadata = {
  address: string;
  rowNumber: number;
  columnKey: string;
  header: string;
};

export type JsonSchemaObject = Record<string, unknown>;
