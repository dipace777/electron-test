import type ExcelJS from "exceljs";

/**
 * JSON-safe value used anywhere metadata can be serialized or passed to an LLM.
 * ExcelJS cell objects are normalized into this shape at the extractor boundary.
 */
export type JsonValue =
  | null
  | string
  | number
  | boolean
  | JsonValue[]
  | { [key: string]: JsonValue };

export type MetadataValueKind =
  | "blank"
  | "number"
  | "string"
  | "boolean"
  | "date"
  | "formula"
  | "hyperlink"
  | "richText"
  | "error"
  | "object";

export type InferredColumnType =
  | "empty"
  | "boolean"
  | "integer"
  | "decimal"
  | "date"
  | "datetime"
  | "categorical"
  | "text"
  | "mixed"
  | "formula"
  | "error";

/**
 * Controls how much of a workbook is sampled and profiled.
 *
 * `headerRow` defaults to `"auto"`. Use a number for an explicit 1-based header
 * row, or `null` when the sheet is raw data without headers.
 */
export type ExtractExcelMetadataOptions = {
  /** Number of records to include from the top data edge. */
  firstRows?: number;
  /** Number of records to include from the bottom data edge. */
  lastRows?: number;
  /** Header strategy: auto-detect, explicit 1-based row, or no header row. */
  headerRow?: number | "auto" | null;
  /** Maximum top rows to inspect while auto-detecting headers. */
  maxHeaderSearchRows?: number;
  /** Number of data rows to profile. Samples still come from full sheet edges. */
  scanRows?: number | "all";
  /** Maximum tracked distinct values per column before uniqueness becomes approximate. */
  maxDistinctValues?: number;
  /** Maximum top value frequencies and examples retained per column. */
  maxTopValues?: number;
  /** Maximum characters retained from long text values. */
  maxTextPreviewLength?: number;
  /** Maximum formula examples retained per sheet. */
  maxFormulaSamples?: number;
  /** Maximum error/comment/data-validation examples retained per sheet. */
  maxIssueSamples?: number;
};

/** File- and workbook-level metadata shared by every returned sheet profile. */
export type ExcelWorkbookMetadata = {
  file: {
    path: string;
    name: string;
    extension: string;
    sizeBytes: number;
    createdAt: string;
    modifiedAt: string;
  };
  sheetCount: number;
  sheetNames: string[];
  creator?: string;
  lastModifiedBy?: string;
  created?: string;
  modified?: string;
  lastPrinted?: string;
  title?: string;
  subject?: string;
  keywords?: string;
  category?: string;
  description?: string;
  company?: string;
  manager?: string;
  contentStatus?: string;
  language?: string;
  properties: {
    date1904: boolean;
    fullCalcOnLoad?: boolean;
  };
  definedNames: Array<{
    name: string;
    ranges: string[];
  }>;
  views: JsonValue[];
};

/** Describes which row was treated as headers and how confident auto-detection was. */
export type ExcelHeaderMetadata = {
  rowNumber: number | null;
  dataStartRow: number;
  hasHeader: boolean;
  confidence: number;
  detectionMethod: "auto" | "explicit" | "none";
  searchedRows: number;
  blankHeaderCount: number;
  duplicateHeaders: Array<{
    header: string;
    occurrences: number;
    columnIndexes: number[];
  }>;
};

/** Column-level profile used by data-science and LLM routing code. */
export type ExcelColumnMetadata = {
  index: number;
  letter: string;
  header: string;
  columnKey: string;
  headerIsBlank: boolean;
  headerIsGenerated: boolean;
  hidden: boolean;
  width?: number;
  outlineLevel?: number;
  numFmt?: string;
  inferredType: InferredColumnType;
  semanticHints: string[];
  profiledRowCount: number;
  nonEmptyCount: number;
  missingCount: number;
  completeness: number;
  nativeTypeCounts: Record<MetadataValueKind, number>;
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
  errors?: Record<string, number>;
  formulaCount: number;
  hyperlinkCount: number;
  commentCount: number;
  dataValidationCount: number;
  firstNonEmptyValue: JsonValue | null;
  lastNonEmptyValue: JsonValue | null;
};

/** Complete metadata profile for one worksheet. */
export type ExcelSheetMetadata = {
  filePath: string;
  workbook: ExcelWorkbookMetadata;
  sheetId: number;
  sheetIndex: number;
  sheetName: string;
  state: ExcelJS.WorksheetState;
  headers: string[];
  rawHeaders: string[];
  columnKeys: string[];
  header: ExcelHeaderMetadata;
  dataRowCount: number;
  firstRows: Array<Record<string, JsonValue>>;
  lastRows: Array<Record<string, JsonValue>>;
  sampleRows: Array<{
    rowNumber: number;
    values: Record<string, JsonValue>;
  }>;
  dimensions: {
    usedRange: string | null;
    top: number | null;
    left: number | null;
    bottom: number | null;
    right: number | null;
    rowCount: number;
    actualRowCount: number;
    columnCount: number;
    actualColumnCount: number;
  };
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
    hiddenRowCount: number;
    hiddenColumnCount: number;
    formulaCellCount: number;
    hyperlinkCellCount: number;
    errorCellCount: number;
    commentCellCount: number;
    dataValidationCellCount: number;
    styledCellCount: number;
  };
  columns: ExcelColumnMetadata[];
  structure: {
    autoFilter: JsonValue | null;
    frozenPanes: JsonValue[];
    mergedRangeCount: number;
    mergedRanges: string[];
    tableCount: number;
    tables: Array<{
      name: string;
      displayName?: string;
      ref?: string;
      tableRef?: string;
      autoFilterRef?: string;
      headerRow?: boolean;
      totalsRow?: boolean;
      columnCount?: number;
      rowCount?: number;
      columns?: string[];
    }>;
    imageCount: number;
    conditionalFormattingCount: number;
    dataValidationCount: number;
  };
  formulas: Array<{
    address: string;
    formula: string;
    result: JsonValue;
  }>;
  errors: Array<{
    address: string;
    error: string;
  }>;
  comments: Array<{
    address: string;
    text: string;
  }>;
  dataValidations: Array<{
    address: string;
    type: string;
    operator?: string;
    allowBlank?: boolean;
    formulae?: JsonValue[];
  }>;
};

export type ExtractExcelMetadataResult = ExcelSheetMetadata[];

export type NormalizedOptions = Required<
  Omit<ExtractExcelMetadataOptions, "headerRow" | "scanRows">
> & {
  headerRow: number | "auto" | null;
  scanRows: number | "all";
};

export type HeaderCandidate = {
  rowNumber: number;
  confidence: number;
  nonEmptyCount: number;
  uniqueRatio: number;
  labelLikeRatio: number;
  transitionRatio: number;
};

export type NumericAccumulator = {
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

export type TextAccumulator = {
  count: number;
  minLength: number;
  maxLength: number;
  totalLength: number;
  blankStringCount: number;
  longestValuePreview: string;
};

export type DateAccumulator = {
  count: number;
  minTime: number;
  maxTime: number;
};

export type ColumnAccumulator = {
  index: number;
  letter: string;
  header: string;
  columnKey: string;
  headerIsBlank: boolean;
  headerIsGenerated: boolean;
  hidden: boolean;
  width?: number;
  outlineLevel?: number;
  numFmt?: string;
  nonEmptyCount: number;
  missingCount: number;
  nativeTypeCounts: Record<MetadataValueKind, number>;
  distinctValues: Map<string, { value: JsonValue; count: number }>;
  distinctOverflow: boolean;
  numeric: NumericAccumulator;
  text: TextAccumulator;
  date: DateAccumulator;
  trueCount: number;
  falseCount: number;
  errorCounts: Map<string, number>;
  formulaCount: number;
  hyperlinkCount: number;
  commentCount: number;
  dataValidationCount: number;
  emailCount: number;
  urlCount: number;
  numericStringCount: number;
  dateStringCount: number;
  booleanStringCount: number;
  firstNonEmptyValue: JsonValue | null;
  lastNonEmptyValue: JsonValue | null;
};

export type CellObservation = {
  isMissing: boolean;
  kind: MetadataValueKind;
  formula: string | null;
  hyperlink: string | null;
  error: string | null;
  comment: string | null;
  hasDataValidation: boolean;
  isStyled: boolean;
};

export type SheetMetadataContext = {
  filePath: string;
  workbookMetadata: ExcelWorkbookMetadata;
  worksheet: ExcelJS.Worksheet;
  sheetIndex: number;
  options: NormalizedOptions;
  header: ExcelHeaderMetadata;
  columnCount: number;
  rawHeaders: string[];
  headers: string[];
  columnKeys: string[];
  dataRowCount: number;
  scanRowCount: number;
  scanEndRow: number | null;
};

export type SheetScanResult = {
  columnAccumulators: ColumnAccumulator[];
  profiledCellCount: number;
  nonEmptyCellCount: number;
  formulaCellCount: number;
  hyperlinkCellCount: number;
  errorCellCount: number;
  commentCellCount: number;
  dataValidationCellCount: number;
  styledCellCount: number;
  profiledEmptyRowCount: number;
  formulas: ExcelSheetMetadata["formulas"];
  errors: ExcelSheetMetadata["errors"];
  comments: ExcelSheetMetadata["comments"];
  dataValidations: ExcelSheetMetadata["dataValidations"];
};
