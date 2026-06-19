import type ExcelJS from "exceljs";
import type {
  CellObservation,
  ColumnAccumulator,
  DateAccumulator,
  ExcelColumnMetadata,
  InferredColumnType,
  JsonValue,
  MetadataValueKind,
  NormalizedOptions,
  NumericAccumulator,
  TextAccumulator,
} from "./types.ts";
import {
  VALUE_KINDS,
  extractScalarText,
  normalizeExcelValue,
  parseBooleanString,
  parseDateString,
  parseNumericString,
  truncateString,
} from "./values.ts";

/** Creates the mutable profile state for one worksheet column. */
export function createColumnAccumulator(
  worksheet: ExcelJS.Worksheet,
  index: number,
  header: string,
  columnKey: string,
  headerIsGenerated: boolean,
): ColumnAccumulator {
  const column = worksheet.getColumn(index);
  const width = typeof column.width === "number" ? column.width : undefined;
  const outlineLevel =
    typeof column.outlineLevel === "number" ? column.outlineLevel : undefined;
  const numFmt = typeof column.numFmt === "string" ? column.numFmt : undefined;

  return {
    index,
    letter: column.letter,
    header,
    columnKey,
    headerIsBlank: header.trim() === "",
    headerIsGenerated,
    hidden: column.hidden === true,
    width,
    outlineLevel,
    numFmt,
    nonEmptyCount: 0,
    missingCount: 0,
    nativeTypeCounts: createValueKindCounts(),
    distinctValues: new Map(),
    distinctOverflow: false,
    numeric: createNumericAccumulator(),
    text: createTextAccumulator(),
    date: createDateAccumulator(),
    trueCount: 0,
    falseCount: 0,
    errorCounts: new Map(),
    formulaCount: 0,
    hyperlinkCount: 0,
    commentCount: 0,
    dataValidationCount: 0,
    emailCount: 0,
    urlCount: 0,
    numericStringCount: 0,
    dateStringCount: 0,
    booleanStringCount: 0,
    firstNonEmptyValue: null,
    lastNonEmptyValue: null,
  };
}

/** Incorporates one observed cell into a column profile accumulator. */
export function updateColumnAccumulator(
  accumulator: ColumnAccumulator,
  cell: ExcelJS.Cell,
  observation: CellObservation,
  options: NormalizedOptions,
): void {
  accumulator.nativeTypeCounts[observation.kind] += 1;

  if (observation.isMissing) {
    accumulator.missingCount += 1;
    return;
  }

  const normalizedValue = normalizeExcelValue(
    cell.value,
    options.maxTextPreviewLength,
  );

  accumulator.nonEmptyCount += 1;
  accumulator.firstNonEmptyValue ??= normalizedValue;
  accumulator.lastNonEmptyValue = normalizedValue;
  updateDistinctValues(accumulator, normalizedValue, options.maxDistinctValues);

  if (observation.formula) {
    accumulator.formulaCount += 1;
  }

  if (observation.hyperlink) {
    accumulator.hyperlinkCount += 1;
  }

  if (observation.comment) {
    accumulator.commentCount += 1;
  }

  if (observation.hasDataValidation) {
    accumulator.dataValidationCount += 1;
  }

  if (observation.error) {
    accumulator.errorCounts.set(
      observation.error,
      (accumulator.errorCounts.get(observation.error) ?? 0) + 1,
    );
  }

  const scalarText = extractScalarText(cell.value);
  if (scalarText !== null) {
    updateTextAccumulator(
      accumulator.text,
      scalarText,
      options.maxTextPreviewLength,
    );

    if (/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(scalarText.trim())) {
      accumulator.emailCount += 1;
    }

    if (/^(?:https?:\/\/|www\.)/i.test(scalarText.trim())) {
      accumulator.urlCount += 1;
    }

    const numericString = parseNumericString(scalarText);
    if (numericString !== null && typeof cell.value === "string") {
      accumulator.numericStringCount += 1;
      updateNumericAccumulator(accumulator.numeric, numericString);
    }

    const dateString = parseDateString(scalarText);
    if (dateString !== null && typeof cell.value === "string") {
      accumulator.dateStringCount += 1;
      updateDateAccumulator(accumulator.date, dateString);
    }

    const booleanString = parseBooleanString(scalarText);
    if (booleanString !== null && typeof cell.value === "string") {
      accumulator.booleanStringCount += 1;
      if (booleanString) {
        accumulator.trueCount += 1;
      } else {
        accumulator.falseCount += 1;
      }
    }
  }

  if (typeof cell.value === "number" && Number.isFinite(cell.value)) {
    updateNumericAccumulator(accumulator.numeric, cell.value);
  }

  if (cell.value instanceof Date) {
    updateDateAccumulator(accumulator.date, cell.value);
  }

  if (typeof cell.value === "boolean") {
    if (cell.value) {
      accumulator.trueCount += 1;
    } else {
      accumulator.falseCount += 1;
    }
  }
}

/** Converts mutable scan state into the serializable column metadata contract. */
export function finalizeColumnMetadata(
  accumulator: ColumnAccumulator,
  profiledRowCount: number,
  options: NormalizedOptions,
): ExcelColumnMetadata {
  const topValues = Array.from(accumulator.distinctValues.values())
    .sort((left, right) => right.count - left.count)
    .slice(0, options.maxTopValues)
    .map(({ value, count }) => ({ value, count }));
  const uniqueCount = accumulator.distinctOverflow
    ? null
    : accumulator.distinctValues.size;
  const inferredType = inferColumnType(accumulator);
  const metadata: ExcelColumnMetadata = {
    index: accumulator.index,
    letter: accumulator.letter,
    header: accumulator.header,
    columnKey: accumulator.columnKey,
    headerIsBlank: accumulator.headerIsBlank,
    headerIsGenerated: accumulator.headerIsGenerated,
    hidden: accumulator.hidden,
    width: accumulator.width,
    outlineLevel: accumulator.outlineLevel,
    numFmt: accumulator.numFmt,
    inferredType,
    semanticHints: inferSemanticHints(accumulator, inferredType),
    profiledRowCount,
    nonEmptyCount: accumulator.nonEmptyCount,
    missingCount: accumulator.missingCount,
    completeness: roundRatio(accumulator.nonEmptyCount, profiledRowCount),
    nativeTypeCounts: accumulator.nativeTypeCounts,
    unique: {
      count: uniqueCount,
      observedCount:
        accumulator.distinctValues.size + (accumulator.distinctOverflow ? 1 : 0),
      isExact: !accumulator.distinctOverflow,
      ratio:
        uniqueCount === null
          ? null
          : roundRatio(uniqueCount, Math.max(1, accumulator.nonEmptyCount)),
      examples: Array.from(accumulator.distinctValues.values())
        .slice(0, options.maxTopValues)
        .map(({ value }) => value),
      topValues,
    },
    formulaCount: accumulator.formulaCount,
    hyperlinkCount: accumulator.hyperlinkCount,
    commentCount: accumulator.commentCount,
    dataValidationCount: accumulator.dataValidationCount,
    firstNonEmptyValue: accumulator.firstNonEmptyValue,
    lastNonEmptyValue: accumulator.lastNonEmptyValue,
  };

  if (accumulator.numeric.count > 0) {
    metadata.numeric = {
      count: accumulator.numeric.count,
      min: accumulator.numeric.min,
      max: accumulator.numeric.max,
      sum: accumulator.numeric.sum,
      mean: accumulator.numeric.mean,
      standardDeviation:
        accumulator.numeric.count > 1
          ? Math.sqrt(accumulator.numeric.m2 / (accumulator.numeric.count - 1))
          : null,
      zeroCount: accumulator.numeric.zeroCount,
      negativeCount: accumulator.numeric.negativeCount,
      positiveCount: accumulator.numeric.positiveCount,
      integerCount: accumulator.numeric.integerCount,
    };
  }

  if (accumulator.text.count > 0) {
    metadata.text = {
      count: accumulator.text.count,
      minLength:
        accumulator.text.minLength === Number.POSITIVE_INFINITY
          ? 0
          : accumulator.text.minLength,
      maxLength: accumulator.text.maxLength,
      averageLength: roundRatio(
        accumulator.text.totalLength,
        accumulator.text.count,
      ),
      blankStringCount: accumulator.text.blankStringCount,
      longestValuePreview: accumulator.text.longestValuePreview,
    };
  }

  if (accumulator.date.count > 0) {
    metadata.date = {
      count: accumulator.date.count,
      min: new Date(accumulator.date.minTime).toISOString(),
      max: new Date(accumulator.date.maxTime).toISOString(),
      rangeDays: roundRatio(
        accumulator.date.maxTime - accumulator.date.minTime,
        1000 * 60 * 60 * 24,
      ),
    };
  }

  if (accumulator.trueCount + accumulator.falseCount > 0) {
    metadata.boolean = {
      trueCount: accumulator.trueCount,
      falseCount: accumulator.falseCount,
    };
  }

  if (accumulator.errorCounts.size > 0) {
    metadata.errors = Object.fromEntries(accumulator.errorCounts);
  }

  return metadata;
}

/** Produces stable six-decimal ratios while avoiding divide-by-zero noise. */
export function roundRatio(numerator: number, denominator: number): number {
  if (denominator === 0) {
    return 0;
  }

  return Number((numerator / denominator).toFixed(6));
}

/** Infers the column's dominant analytical type from accumulated evidence. */
export function inferColumnType(
  accumulator: ColumnAccumulator,
): InferredColumnType {
  const nonEmpty = accumulator.nonEmptyCount;

  if (nonEmpty === 0) {
    return "empty";
  }

  if (
    accumulator.errorCounts.size > 0 &&
    totalMapValues(accumulator.errorCounts) / nonEmpty > 0.8
  ) {
    return "error";
  }

  if (accumulator.formulaCount / nonEmpty > 0.8) {
    return "formula";
  }

  const booleanLike = accumulator.trueCount + accumulator.falseCount;
  if (booleanLike === nonEmpty) {
    return "boolean";
  }

  if (accumulator.date.count === nonEmpty) {
    return dateHasTimeComponent(accumulator.date) ? "datetime" : "date";
  }

  if (accumulator.numeric.count === nonEmpty) {
    return accumulator.numeric.integerCount === accumulator.numeric.count
      ? "integer"
      : "decimal";
  }

  const uniqueCount = accumulator.distinctOverflow
    ? null
    : accumulator.distinctValues.size;
  const textLikeCount =
    accumulator.nativeTypeCounts.string +
    accumulator.nativeTypeCounts.hyperlink +
    accumulator.nativeTypeCounts.richText;

  if (isIdentifierHeader(accumulator.header) && textLikeCount === nonEmpty) {
    return "text";
  }

  if (
    uniqueCount !== null &&
    uniqueCount > 0 &&
    uniqueCount <= Math.min(50, Math.max(20, nonEmpty * 0.2))
  ) {
    return "categorical";
  }

  if (textLikeCount === nonEmpty) {
    return "text";
  }

  if (
    accumulator.numeric.count / nonEmpty >= 0.8 ||
    accumulator.date.count / nonEmpty >= 0.8 ||
    booleanLike / nonEmpty >= 0.8
  ) {
    return "mixed";
  }

  return "text";
}

/** Adds semantic hints useful for LLM routing, PII awareness, and data science prep. */
export function inferSemanticHints(
  accumulator: ColumnAccumulator,
  inferredType: InferredColumnType,
): string[] {
  const hints = new Set<string>();
  const header = accumulator.header.toLowerCase();
  const nonEmpty = accumulator.nonEmptyCount;
  const uniqueCount = accumulator.distinctOverflow
    ? null
    : accumulator.distinctValues.size;
  const uniqueRatio =
    uniqueCount === null ? null : uniqueCount / Math.max(1, nonEmpty);
  const numFmt = accumulator.numFmt?.toLowerCase() ?? "";

  if (
    isIdentifierHeader(header) ||
    (nonEmpty >= 10 &&
      uniqueRatio !== null &&
      uniqueRatio > 0.95 &&
      inferredType !== "date" &&
      inferredType !== "datetime")
  ) {
    hints.add("identifier");
  }

  if (/\b(name|email|phone|address|ssn|dob|birth)\b/.test(header)) {
    hints.add("possible_pii");
  }

  if (nonEmpty > 0 && accumulator.emailCount / nonEmpty > 0.6) {
    hints.add("email");
    hints.add("possible_pii");
  }

  if (
    nonEmpty > 0 &&
    (accumulator.urlCount / nonEmpty > 0.6 ||
      accumulator.hyperlinkCount / nonEmpty > 0.6)
  ) {
    hints.add("url");
  }

  if (
    /\b(amount|revenue|sales|cost|price|profit|loss|budget|expense|salary|wage|currency)\b/.test(
      header,
    ) ||
    /[$€£¥₹]/.test(numFmt)
  ) {
    hints.add("currency");
  }

  if (
    /\b(percent|percentage|pct|rate|ratio|discount)\b/.test(header) ||
    header.includes("%") ||
    numFmt.includes("%")
  ) {
    hints.add("percentage");
  }

  if (
    inferredType === "date" ||
    inferredType === "datetime" ||
    /\b(date|time|timestamp|created|updated|modified|period|month|year)\b/.test(
      header,
    )
  ) {
    hints.add("temporal");
  }

  if (
    /\b(lat|latitude|lon|lng|longitude|country|state|city|zip|postal|region)\b/.test(
      header,
    )
  ) {
    hints.add("geospatial");
  }

  if (inferredType === "categorical") {
    hints.add("categorical");
  }

  if (
    (accumulator.text.count > 0 &&
      accumulator.text.totalLength / accumulator.text.count > 80) ||
    /\b(description|notes|comment|summary|text)\b/.test(header)
  ) {
    hints.add("free_text");
  }

  if (
    accumulator.missingCount > 0 &&
    accumulator.missingCount /
      Math.max(1, accumulator.missingCount + nonEmpty) >
      0.2
  ) {
    hints.add("sparse");
  }

  if (accumulator.formulaCount > 0) {
    hints.add("computed");
  }

  return Array.from(hints);
}

function createValueKindCounts(): Record<MetadataValueKind, number> {
  return Object.fromEntries(VALUE_KINDS.map((kind) => [kind, 0])) as Record<
    MetadataValueKind,
    number
  >;
}

function createNumericAccumulator(): NumericAccumulator {
  return {
    count: 0,
    min: Number.POSITIVE_INFINITY,
    max: Number.NEGATIVE_INFINITY,
    sum: 0,
    mean: 0,
    m2: 0,
    zeroCount: 0,
    negativeCount: 0,
    positiveCount: 0,
    integerCount: 0,
  };
}

function createTextAccumulator(): TextAccumulator {
  return {
    count: 0,
    minLength: Number.POSITIVE_INFINITY,
    maxLength: 0,
    totalLength: 0,
    blankStringCount: 0,
    longestValuePreview: "",
  };
}

function createDateAccumulator(): DateAccumulator {
  return {
    count: 0,
    minTime: Number.POSITIVE_INFINITY,
    maxTime: Number.NEGATIVE_INFINITY,
  };
}

function updateNumericAccumulator(
  accumulator: NumericAccumulator,
  value: number,
): void {
  accumulator.count += 1;
  accumulator.min = Math.min(accumulator.min, value);
  accumulator.max = Math.max(accumulator.max, value);
  accumulator.sum += value;

  const delta = value - accumulator.mean;
  accumulator.mean += delta / accumulator.count;
  accumulator.m2 += delta * (value - accumulator.mean);

  if (value === 0) {
    accumulator.zeroCount += 1;
  } else if (value < 0) {
    accumulator.negativeCount += 1;
  } else {
    accumulator.positiveCount += 1;
  }

  if (Number.isInteger(value)) {
    accumulator.integerCount += 1;
  }
}

function updateTextAccumulator(
  accumulator: TextAccumulator,
  value: string,
  maxTextLength: number,
): void {
  const length = value.length;
  accumulator.count += 1;
  accumulator.minLength = Math.min(accumulator.minLength, length);
  accumulator.maxLength = Math.max(accumulator.maxLength, length);
  accumulator.totalLength += length;

  if (value.trim() === "") {
    accumulator.blankStringCount += 1;
  }

  if (length >= accumulator.longestValuePreview.length) {
    accumulator.longestValuePreview = truncateString(value, maxTextLength);
  }
}

function updateDateAccumulator(accumulator: DateAccumulator, value: Date): void {
  const time = value.getTime();

  if (Number.isNaN(time)) {
    return;
  }

  accumulator.count += 1;
  accumulator.minTime = Math.min(accumulator.minTime, time);
  accumulator.maxTime = Math.max(accumulator.maxTime, time);
}

function updateDistinctValues(
  accumulator: ColumnAccumulator,
  value: JsonValue,
  maxDistinctValues: number,
): void {
  const key = JSON.stringify(value);
  const existing = accumulator.distinctValues.get(key);

  if (existing) {
    existing.count += 1;
    return;
  }

  if (accumulator.distinctValues.size >= maxDistinctValues) {
    accumulator.distinctOverflow = true;
    return;
  }

  accumulator.distinctValues.set(key, { value, count: 1 });
}

function isIdentifierHeader(header: string): boolean {
  return /\b(id|identifier|uuid|guid|sku|code|key|account|invoice|order)\b/.test(
    header.toLowerCase(),
  );
}

function dateHasTimeComponent(accumulator: DateAccumulator): boolean {
  if (accumulator.count === 0) {
    return false;
  }

  return [accumulator.minTime, accumulator.maxTime].some((time) => {
    const date = new Date(time);
    return (
      date.getUTCHours() !== 0 ||
      date.getUTCMinutes() !== 0 ||
      date.getUTCSeconds() !== 0 ||
      date.getUTCMilliseconds() !== 0
    );
  });
}

function totalMapValues(map: Map<string, number>): number {
  let total = 0;
  for (const value of map.values()) {
    total += value;
  }

  return total;
}
