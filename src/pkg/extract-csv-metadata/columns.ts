import type {
  CsvColumnAccumulator,
  CsvColumnMetadata,
  CsvValueKind,
  InferredCsvColumnType,
  JsonValue,
  NormalizedCsvOptions,
} from "./types.ts";
import {
  CSV_VALUE_KINDS,
  getCsvValueKind,
  parseBooleanString,
  parseDateString,
  parseNumericString,
  truncateString,
  valueForDistinct,
} from "./values.ts";

export function createCsvColumnAccumulator(
  index: number,
  header: string,
  columnKey: string,
  headerIsGenerated: boolean,
): CsvColumnAccumulator {
  return {
    index,
    header,
    columnKey,
    headerIsBlank: header.trim() === "",
    headerIsGenerated,
    nonEmptyCount: 0,
    missingCount: 0,
    nativeTypeCounts: createValueKindCounts(),
    distinctValues: new Map(),
    distinctOverflow: false,
    numeric: {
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
    },
    text: {
      count: 0,
      minLength: Number.POSITIVE_INFINITY,
      maxLength: 0,
      totalLength: 0,
      blankStringCount: 0,
      longestValuePreview: "",
    },
    date: {
      count: 0,
      minTime: Number.POSITIVE_INFINITY,
      maxTime: Number.NEGATIVE_INFINITY,
    },
    trueCount: 0,
    falseCount: 0,
    emailCount: 0,
    urlCount: 0,
    firstNonEmptyValue: null,
    lastNonEmptyValue: null,
  };
}

export function updateCsvColumnAccumulator(
  accumulator: CsvColumnAccumulator,
  rawValue: string | undefined,
  options: NormalizedCsvOptions,
): boolean {
  const value = rawValue ?? "";
  const kind = getCsvValueKind(value);
  accumulator.nativeTypeCounts[kind] += 1;

  if (kind === "blank") {
    accumulator.missingCount += 1;
    updateTextAccumulator(accumulator, value, options.maxTextPreviewLength);
    return false;
  }

  const distinctValue = valueForDistinct(value, kind, options.maxTextPreviewLength);
  accumulator.nonEmptyCount += 1;
  accumulator.firstNonEmptyValue ??= distinctValue;
  accumulator.lastNonEmptyValue = distinctValue;
  updateDistinctValues(accumulator, distinctValue, options.maxDistinctValues);
  updateTextAccumulator(accumulator, value, options.maxTextPreviewLength);

  if (/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(value.trim())) {
    accumulator.emailCount += 1;
  }

  if (/^(?:https?:\/\/|www\.)/i.test(value.trim())) {
    accumulator.urlCount += 1;
  }

  const numericValue = parseNumericString(value);
  if (numericValue !== null) {
    updateNumericAccumulator(accumulator, numericValue);
  }

  const dateValue = parseDateString(value);
  if (dateValue !== null) {
    updateDateAccumulator(accumulator, dateValue);
  }

  const booleanValue = parseBooleanString(value);
  if (booleanValue !== null) {
    if (booleanValue) {
      accumulator.trueCount += 1;
    } else {
      accumulator.falseCount += 1;
    }
  }

  return true;
}

export function finalizeCsvColumnMetadata(
  accumulator: CsvColumnAccumulator,
  profiledRowCount: number,
  options: NormalizedCsvOptions,
): CsvColumnMetadata {
  const inferredType = inferCsvColumnType(accumulator);
  const uniqueCount = accumulator.distinctOverflow
    ? null
    : accumulator.distinctValues.size;
  const topValues = Array.from(accumulator.distinctValues.values())
    .sort((left, right) => right.count - left.count)
    .slice(0, options.maxTopValues)
    .map(({ value, count }) => ({ value, count }));
  const metadata: CsvColumnMetadata = {
    index: accumulator.index,
    header: accumulator.header,
    columnKey: accumulator.columnKey,
    headerIsBlank: accumulator.headerIsBlank,
    headerIsGenerated: accumulator.headerIsGenerated,
    inferredType,
    semanticHints: inferCsvSemanticHints(accumulator, inferredType),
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

  return metadata;
}

export function inferCsvColumnType(
  accumulator: CsvColumnAccumulator,
): InferredCsvColumnType {
  const nonEmpty = accumulator.nonEmptyCount;

  if (nonEmpty === 0) {
    return "empty";
  }

  const booleanLike = accumulator.trueCount + accumulator.falseCount;
  if (booleanLike === nonEmpty) {
    return "boolean";
  }

  if (accumulator.date.count === nonEmpty) {
    return dateHasTimeComponent(accumulator) ? "datetime" : "date";
  }

  if (accumulator.numeric.count === nonEmpty) {
    return accumulator.numeric.integerCount === accumulator.numeric.count
      ? "integer"
      : "decimal";
  }

  const uniqueCount = accumulator.distinctOverflow
    ? null
    : accumulator.distinctValues.size;

  if (isIdentifierHeader(accumulator.header)) {
    return "text";
  }

  if (
    uniqueCount !== null &&
    uniqueCount > 0 &&
    uniqueCount <= Math.min(50, Math.max(20, nonEmpty * 0.2))
  ) {
    return "categorical";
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

export function inferCsvSemanticHints(
  accumulator: CsvColumnAccumulator,
  inferredType: InferredCsvColumnType,
): string[] {
  const hints = new Set<string>();
  const header = accumulator.header.toLowerCase();
  const nonEmpty = accumulator.nonEmptyCount;
  const uniqueCount = accumulator.distinctOverflow
    ? null
    : accumulator.distinctValues.size;
  const uniqueRatio =
    uniqueCount === null ? null : uniqueCount / Math.max(1, nonEmpty);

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

  if (nonEmpty > 0 && accumulator.urlCount / nonEmpty > 0.6) {
    hints.add("url");
  }

  if (
    /\b(amount|revenue|sales|cost|price|profit|loss|budget|expense|salary|wage|currency)\b/.test(
      header,
    )
  ) {
    hints.add("currency");
  }

  if (
    /\b(percent|percentage|pct|rate|ratio|discount)\b/.test(header) ||
    header.includes("%")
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

  return Array.from(hints);
}

export function roundRatio(numerator: number, denominator: number): number {
  if (denominator === 0) {
    return 0;
  }

  return Number((numerator / denominator).toFixed(6));
}

function createValueKindCounts(): Record<CsvValueKind, number> {
  return Object.fromEntries(CSV_VALUE_KINDS.map((kind) => [kind, 0])) as Record<
    CsvValueKind,
    number
  >;
}

function updateTextAccumulator(
  accumulator: CsvColumnAccumulator,
  value: string,
  maxTextLength: number,
): void {
  const length = value.length;
  accumulator.text.count += 1;
  accumulator.text.minLength = Math.min(accumulator.text.minLength, length);
  accumulator.text.maxLength = Math.max(accumulator.text.maxLength, length);
  accumulator.text.totalLength += length;

  if (value.trim() === "") {
    accumulator.text.blankStringCount += 1;
  }

  if (length >= accumulator.text.longestValuePreview.length) {
    accumulator.text.longestValuePreview = truncateString(value, maxTextLength);
  }
}

function updateNumericAccumulator(
  accumulator: CsvColumnAccumulator,
  value: number,
): void {
  accumulator.numeric.count += 1;
  accumulator.numeric.min = Math.min(accumulator.numeric.min, value);
  accumulator.numeric.max = Math.max(accumulator.numeric.max, value);
  accumulator.numeric.sum += value;

  const delta = value - accumulator.numeric.mean;
  accumulator.numeric.mean += delta / accumulator.numeric.count;
  accumulator.numeric.m2 += delta * (value - accumulator.numeric.mean);

  if (value === 0) {
    accumulator.numeric.zeroCount += 1;
  } else if (value < 0) {
    accumulator.numeric.negativeCount += 1;
  } else {
    accumulator.numeric.positiveCount += 1;
  }

  if (Number.isInteger(value)) {
    accumulator.numeric.integerCount += 1;
  }
}

function updateDateAccumulator(
  accumulator: CsvColumnAccumulator,
  value: Date,
): void {
  const time = value.getTime();

  if (Number.isNaN(time)) {
    return;
  }

  accumulator.date.count += 1;
  accumulator.date.minTime = Math.min(accumulator.date.minTime, time);
  accumulator.date.maxTime = Math.max(accumulator.date.maxTime, time);
}

function updateDistinctValues(
  accumulator: CsvColumnAccumulator,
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
  return /\b(id|uuid|guid|key|code|number|no|invoice|sku)\b/i.test(header);
}

function dateHasTimeComponent(accumulator: CsvColumnAccumulator): boolean {
  if (accumulator.date.count === 0) {
    return false;
  }

  const min = new Date(accumulator.date.minTime);
  const max = new Date(accumulator.date.maxTime);
  return (
    min.getUTCHours() !== 0 ||
    min.getUTCMinutes() !== 0 ||
    min.getUTCSeconds() !== 0 ||
    max.getUTCHours() !== 0 ||
    max.getUTCMinutes() !== 0 ||
    max.getUTCSeconds() !== 0
  );
}
