// Advanced worksheet functions: regular expressions, GROUPBY/PIVOTBY/PERCENTOF/
// TRIMRANGE, the FORECAST.ETS family, odd-period bonds, French depreciation,
// GETPIVOTDATA, INFO and PHONETIC.
//
// Everything here is evaluated through one hook, `installAdvancedFunctions`,
// which wraps the formula engine's function dispatcher, plus one hook for the
// functions that take a LAMBDA or an eta-reduced function name
// (`evaluateClosureAwareFunction`, called by the reusable-formula evaluator).
// The module imports only from lower-numbered files.
import {
  dateToSerial,
  serialToDateParts,
  daysInExcelMonth,
  dateSystemMaxSerial,
  parseDateText,
} from "./01-schemas-date-functions-and-validation.js";
import { coerceValueToText, flattenNestedValues } from "./02-text-and-financial-functions.js";

const regexFunctionNames = ["REGEXTEST", "REGEXEXTRACT", "REGEXREPLACE"],
  aggregationFunctionNames = ["GROUPBY", "PIVOTBY", "PERCENTOF", "TRIMRANGE"],
  forecastFunctionNames = [
    "FORECAST.ETS",
    "FORECAST.ETS.SEASONALITY",
    "FORECAST.ETS.CONFINT",
    "FORECAST.ETS.STAT",
  ],
  bondFunctionNames = [
    "ODDFPRICE",
    "ODDFYIELD",
    "ODDLPRICE",
    "ODDLYIELD",
    "AMORLINC",
    "AMORDEGRC",
  ],
  otherAdvancedFunctionNames = ["GETPIVOTDATA", "INFO", "PHONETIC"],
  advancedFunctionNames = [
    ...regexFunctionNames,
    ...aggregationFunctionNames,
    ...forecastFunctionNames,
    ...bondFunctionNames,
    ...otherAdvancedFunctionNames,
  ],
  advancedFunctionNameSet = new Set(advancedFunctionNames),
  // Functions whose result is an array and so may spill.
  advancedMatrixFunctionNames = [
    "GROUPBY",
    "PIVOTBY",
    "REGEXEXTRACT",
    "REGEXREPLACE",
    "REGEXTEST",
    "TRIMRANGE",
  ],
  // Functions that receive a LAMBDA or an eta-reduced function name.
  closureAwareFunctionNames = new Set(["GROUPBY", "PIVOTBY"]),
  advancedFunctionSignatures = {
    REGEXTEST: "text, pattern, [case_sensitivity]",
    REGEXEXTRACT: "text, pattern, [return_mode], [case_sensitivity]",
    REGEXREPLACE:
      "text, pattern, replacement, [occurrence], [case_sensitivity]",
    GROUPBY:
      "row_fields, values, function, [field_headers], [total_depth], [sort_order], [filter_array], [field_relationship]",
    PIVOTBY:
      "row_fields, col_fields, values, function, [field_headers], [row_total_depth], [row_sort_order], [col_total_depth], [col_sort_order], [filter_array], [relative_to]",
    PERCENTOF: "data_subset, data_all",
    TRIMRANGE: "range, [trim_rows], [trim_cols]",
    "FORECAST.ETS":
      "target_date, values, timeline, [seasonality], [data_completion], [aggregation]",
    "FORECAST.ETS.SEASONALITY":
      "values, timeline, [data_completion], [aggregation]",
    "FORECAST.ETS.CONFINT":
      "target_date, values, timeline, [confidence_level], [seasonality], [data_completion], [aggregation]",
    "FORECAST.ETS.STAT":
      "values, timeline, statistic_type, [seasonality], [data_completion], [aggregation]",
    ODDFPRICE:
      "settlement, maturity, issue, first_coupon, rate, yld, redemption, frequency, [basis]",
    ODDFYIELD:
      "settlement, maturity, issue, first_coupon, rate, pr, redemption, frequency, [basis]",
    ODDLPRICE:
      "settlement, maturity, last_interest, rate, yld, redemption, frequency, [basis]",
    ODDLYIELD:
      "settlement, maturity, last_interest, rate, pr, redemption, frequency, [basis]",
    AMORLINC:
      "cost, date_purchased, first_period, salvage, period, rate, [basis]",
    AMORDEGRC:
      "cost, date_purchased, first_period, salvage, period, rate, [basis]",
    GETPIVOTDATA: "data_field, pivot_table, [field1, item1], …",
    INFO: "type_text",
    PHONETIC: "reference",
  },
  advancedFunctionDescriptions = {
    REGEXTEST: "Tests whether text matches a regular expression",
    REGEXEXTRACT: "Extracts matches or capture groups of a regular expression",
    REGEXREPLACE: "Replaces text matched by a regular expression",
    GROUPBY: "Groups rows by fields and aggregates values with a function",
    PIVOTBY: "Groups rows and columns by fields and aggregates values",
    PERCENTOF: "Returns a subset's share of the total as a fraction",
    TRIMRANGE: "Removes empty rows and columns from the edges of a range",
    "FORECAST.ETS": "Forecasts a value with AAA exponential triple smoothing",
    "FORECAST.ETS.SEASONALITY": "Detects the length of the seasonal pattern",
    "FORECAST.ETS.CONFINT": "Returns the forecast confidence interval half-width",
    "FORECAST.ETS.STAT": "Returns a statistic of the exponential smoothing fit",
    ODDFPRICE: "Price of a security with an odd first period",
    ODDFYIELD: "Yield of a security with an odd first period",
    ODDLPRICE: "Price of a security with an odd last period",
    ODDLYIELD: "Yield of a security with an odd last period",
    AMORLINC: "French linear depreciation for an accounting period",
    AMORDEGRC: "French degressive depreciation for an accounting period",
    GETPIVOTDATA: "Reads a value from a PivotTable report",
    INFO: "Returns information about the environment",
    PHONETIC: "Returns the text of a reference (no furigana data)",
  };

/* ------------------------------------------------------------------ */
/* Shared helpers                                                      */
/* ------------------------------------------------------------------ */

const toMatrix = (value) =>
    Array.isArray(value)
      ? value.every(Array.isArray)
        ? value
        : [value]
      : [[value]],
  isBlank = (value) => value === null || value === undefined,
  maxResultCells = 1e5;

function makeThrower(ctx) {
  const fail = (code = "#VALUE!") => {
    throw ctx.issue(code);
  };
  const assertNotError = (value) => {
    if (ctx.isIssue(value)) throw value;
    return value;
  };
  const scalar = (value) => {
    assertNotError(value);
    if (Array.isArray(value)) {
      const flat = flattenNestedValues(value);
      if (flat.length !== 1) return fail("#VALUE!");
      return assertNotError(flat[0]);
    }
    return value;
  };
  const num = (value, fallback) => {
    value = scalar(value);
    if (isBlank(value)) return fallback ?? 0;
    if (typeof value === "boolean") return Number(value);
    if (typeof value === "number") return Number.isFinite(value) ? value : fail("#NUM!");
    if (typeof value === "string" && /^\s*[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?\s*$/i.test(value))
      return Number(value);
    return fail("#VALUE!");
  };
  const int = (value, fallback) => Math.trunc(num(value, fallback));
  const text = (value) => {
    value = scalar(value);
    return isBlank(value) ? "" : coerceValueToText(value);
  };
  return { fail, assertNotError, scalar, num, int, text };
}

function compareValues(left, right) {
  if (isBlank(left) || isBlank(right))
    return isBlank(left) ? (isBlank(right) ? 0 : 1) : -1;
  const rank = (value) => (typeof value === "number" ? 0 : typeof value === "string" ? 1 : 2);
  if (rank(left) !== rank(right)) return rank(left) - rank(right);
  if (typeof left === "number") return left - right;
  if (typeof left === "string")
    return left.toLowerCase().localeCompare(right.toLowerCase(), "en-US", { numeric: false });
  return Number(left) - Number(right);
}

/* ------------------------------------------------------------------ */
/* Regular expressions                                                 */
/* ------------------------------------------------------------------ */

const posixClasses = {
  alpha: "A-Za-z",
  digit: "0-9",
  alnum: "A-Za-z0-9",
  upper: "A-Z",
  lower: "a-z",
  space: " \\t\\n\\r\\f\\v",
  blank: " \\t",
  punct: "!-\\/:-@\\[-`{-~",
  print: " -~",
  graph: "!-~",
  cntrl: "\\x00-\\x1f\\x7f",
  xdigit: "0-9A-Fa-f",
  word: "A-Za-z0-9_",
};

/**
 * Translates the PCRE2 subset that has a JavaScript equivalent. Returns
 * { source, flags } or throws Error(message) for syntax that cannot be
 * translated. Differences that remain are listed in docs/functions notes in the
 * report: no atomic groups or possessive quantifiers, no recursion, no
 * conditionals, no \G, no callouts, no inline (?x), no variable-length look
 * behind beyond what V8 accepts.
 */
function translatePcre(pattern, caseInsensitive) {
  let flags = caseInsensitive ? "i" : "",
    index = 0,
    source = "",
    inClass = false,
    useUnicode = false,
    multiline = false;
  // Leading inline option groups such as (?i), (?s), (?im).
  for (;;) {
    const option = /^\(\?([imsx]+)\)/.exec(pattern.slice(index));
    if (!option) break;
    for (const letter of option[1]) {
      if (letter === "x") throw Error("Extended (?x) mode is not supported.");
      if (letter === "m") multiline = true;
      if (!flags.includes(letter)) flags += letter;
    }
    index += option[0].length;
  }
  if (/\\[pP]\{|\\[pP][A-Za-z]|\\x\{/.test(pattern)) useUnicode = true;
  while (index < pattern.length) {
    const ch = pattern[index];
    if (ch === "\\") {
      const next = pattern[index + 1];
      if (next === undefined) throw Error("Pattern ends with a backslash.");
      if (next === "Q") {
        const end = pattern.indexOf("\\E", index + 2),
          literal = pattern.slice(index + 2, end < 0 ? pattern.length : end);
        source += literal.replace(/[.*+?^${}()|[\]\\\/-]/g, "\\$&");
        index = end < 0 ? pattern.length : end + 2;
        continue;
      }
      if (!inClass) {
        if (next === "A") { source += "(?<![\\s\\S])"; index += 2; continue; }
        if (next === "z") { source += "(?![\\s\\S])"; index += 2; continue; }
        if (next === "Z") { source += "(?=\\n?(?![\\s\\S]))"; index += 2; continue; }
        if (next === "R") { source += "(?:\\r\\n|\\n|\\r|\\f|\\v)"; index += 2; continue; }
        if (next === "h") { source += "[ \\t]"; index += 2; continue; }
        if (next === "H") { source += "[^ \\t]"; index += 2; continue; }
        if (next === "G" || next === "K" || next === "C")
          throw Error(`\\${next} is not supported.`);
      } else if (next === "h") {
        source += " \\t";
        index += 2;
        continue;
      }
      if (next === "x" && pattern[index + 2] === "{") {
        const close = pattern.indexOf("}", index);
        if (close < 0) throw Error("Malformed \\x{...} escape.");
        source += `\\u{${pattern.slice(index + 3, close)}}`;
        index = close + 1;
        continue;
      }
      if (next === "e") { source += "\\x1b"; index += 2; continue; }
      if (next === "a") { source += "\\x07"; index += 2; continue; }
      source += ch + next;
      index += 2;
      continue;
    }
    if (inClass) {
      if (ch === "[" && pattern[index + 1] === ":") {
        const close = pattern.indexOf(":]", index + 2);
        if (close > 0) {
          let name = pattern.slice(index + 2, close),
            negate = false;
          if (name.startsWith("^")) { negate = true; name = name.slice(1); }
          // Own entries only, so that an inherited name such as "constructor" is not a class.
          if (!Object.hasOwn(posixClasses, name) || negate)
            throw Error(`POSIX class [:${negate ? "^" : ""}${name}:] is not supported.`);
          source += posixClasses[name];
          index = close + 2;
          continue;
        }
      }
      if (ch === "]") inClass = false;
      if (ch === "[") { source += "\\["; index++; continue; }
      source += ch;
      index++;
      continue;
    }
    if (ch === "[") {
      inClass = true;
      source += ch;
      index++;
      // A leading ] (or ^]) is a literal in PCRE.
      if (pattern[index] === "^") { source += "^"; index++; }
      if (pattern[index] === "]") { source += "\\]"; index++; }
      continue;
    }
    if (ch === "(" && pattern[index + 1] === "?") {
      if (pattern.startsWith("(?>", index)) throw Error("Atomic groups are not supported.");
      if (pattern.startsWith("(?P<", index)) { source += "(?<"; index += 4; continue; }
      if (pattern.startsWith("(?P=", index)) {
        const close = pattern.indexOf(")", index);
        source += `\\k<${pattern.slice(index + 4, close)}>`;
        index = close + 1;
        continue;
      }
      if (/^\(\?(?:R|\d|&|P>|\+|-\d|\||\()/.test(pattern.slice(index)))
        throw Error("Recursion, subroutine calls and conditionals are not supported.");
      const inlineFlag = /^\(\?[imsx-]+[:)]/.exec(pattern.slice(index));
      if (inlineFlag) throw Error("Inline options other than a leading (?i) are not supported.");
    }
    if ((ch === "+" || ch === "*" || ch === "?" || ch === "}") && pattern[index + 1] === "+") {
      // Possessive quantifier, e.g. a++ or a*+.
      const quantified = ch === "}" || ch === "+" || ch === "*" || ch === "?";
      if (quantified) throw Error("Possessive quantifiers are not supported.");
    }
    if (ch === "$" && !multiline) {
      source += "(?=\\n?(?![\\s\\S]))";
      index++;
      continue;
    }
    source += ch;
    index++;
  }
  if (inClass) throw Error("Unterminated character class.");
  if (useUnicode) flags += "u";
  return { source, flags };
}

// Rejects the most common catastrophic-backtracking shapes before running a
// pattern, because JavaScript cannot interrupt a running RegExp. This is a
// heuristic, not a proof; see the report.
function looksCatastrophic(pattern) {
  // A quantified group that itself contains an unbounded quantifier, e.g. (a+)+ or (.*)*.
  return /\((?:[^()\\]|\\.)*(?:[+*]|\{\d+,\d*\})(?:[^()\\]|\\.)*\)(?:[+*]|\{\d+,\d*\})/.test(pattern);
}

const maxRegexTextLength = 32767,
  maxRegexPatternLength = 2048;

function compileRegex(patternText, caseMode, ctx, extraFlags = "") {
  const { fail } = makeThrower(ctx);
  if (patternText.length > maxRegexPatternLength) return fail("#VALUE!");
  if (looksCatastrophic(patternText)) return fail("#VALUE!");
  let translated;
  try {
    translated = translatePcre(patternText, caseMode === 1);
    return new RegExp(translated.source, translated.flags + extraFlags);
  } catch {
    return fail("#VALUE!");
  }
}

function readCaseMode(value, ctx) {
  const { num, fail } = makeThrower(ctx);
  if (value === undefined) return 0;
  const mode = num(value, 0);
  return mode === 0 || mode === 1 ? mode : fail("#VALUE!");
}

function expandReplacement(replacement, match) {
  // $0/$& whole match, $1..$99 and ${n} groups, $$ literal $.
  return replacement.replace(
    /\$(\$|&|0|\{(\d+)\}|(\d{1,2}))/g,
    (whole, kind, braced, plain) => {
      if (kind === "$") return "$";
      if (kind === "&" || kind === "0") return match[0];
      const groupIndex = Number(braced ?? plain);
      return groupIndex < match.length ? (match[groupIndex] ?? "") : "";
    },
  );
}

function evaluateRegexFunction(name, args, ctx) {
  const { fail, scalar, num, text } = makeThrower(ctx),
    values = args.map(ctx.retrieve);
  const arity = { REGEXTEST: [2, 3], REGEXEXTRACT: [2, 4], REGEXREPLACE: [3, 5] }[name];
  if (args.length < arity[0] || args.length > arity[1]) return fail("#VALUE!");
  const textArg = values[0];
  const run = (inputText, regexSource) => {
    if (inputText.length > maxRegexTextLength) return fail("#VALUE!");
    return regexSource(inputText);
  };
  if (name === "REGEXTEST") {
    const regex = compileRegex(text(values[1]), readCaseMode(values[2], ctx), ctx),
      testOne = (cell) =>
        ctx.isIssue(cell) ? cell : run(isBlank(cell) ? "" : coerceValueToText(cell), (t) => regex.test(t));
    return Array.isArray(textArg)
      ? toMatrix(textArg).map((row) => row.map(testOne))
      : testOne(scalar(textArg));
  }
  if (name === "REGEXREPLACE") {
    const regex = compileRegex(text(values[1]), readCaseMode(values[4], ctx), ctx, "g"),
      replacement = text(values[2]),
      occurrence = values[3] === undefined ? 0 : Math.trunc(num(values[3], 0)),
      replaceOne = (cell) => {
        if (ctx.isIssue(cell)) return cell;
        const input = isBlank(cell) ? "" : coerceValueToText(cell);
        return run(input, (t) => {
          const matches = [...t.matchAll(regex)];
          if (!matches.length) return t;
          const chosen =
            occurrence === 0
              ? matches
              : occurrence > 0
                ? matches.slice(occurrence - 1, occurrence)
                : matches.slice(matches.length + occurrence, matches.length + occurrence + 1);
          if (!chosen.length || (occurrence < 0 && matches.length + occurrence < 0)) return t;
          let output = "",
            cursor = 0;
          for (const match of chosen) {
            output += t.slice(cursor, match.index) + expandReplacement(replacement, match);
            cursor = match.index + match[0].length;
          }
          return output + t.slice(cursor);
        });
      };
    return Array.isArray(textArg)
      ? toMatrix(textArg).map((row) => row.map(replaceOne))
      : replaceOne(scalar(textArg));
  }
  // REGEXEXTRACT
  const mode = values[2] === undefined ? 0 : Math.trunc(num(values[2], 0)),
    caseMode = readCaseMode(values[3], ctx);
  if (![0, 1, 2].includes(mode)) return fail("#VALUE!");
  const regex = compileRegex(text(values[1]), caseMode, ctx, mode === 1 ? "g" : ""),
    extractOne = (cell) => {
      if (ctx.isIssue(cell)) return cell;
      const input = isBlank(cell) ? "" : coerceValueToText(cell);
      return run(input, (t) => {
        if (mode === 1) {
          const all = [...t.matchAll(regex)].map((match) => match[0]);
          return all.length ? [all] : ctx.issue("#N/A");
        }
        const match = regex.exec(t);
        if (!match) return ctx.issue("#N/A");
        if (mode === 0) return match[0];
        if (match.length < 2) return ctx.issue("#VALUE!");
        return [match.slice(1).map((group) => group ?? "")];
      });
    };
  if (Array.isArray(textArg)) {
    if (mode !== 0) return fail("#VALUE!");
    return toMatrix(textArg).map((row) => row.map(extractOne));
  }
  return extractOne(scalar(textArg));
}

/* ------------------------------------------------------------------ */
/* PERCENTOF, TRIMRANGE                                                */
/* ------------------------------------------------------------------ */

const numbersIn = (value) =>
  flattenNestedValues(value).filter((entry) => typeof entry === "number");

function percentOfValues(subset, all) {
  const sum = (values) => numbersIn(values).reduce((total, entry) => total + entry, 0),
    denominator = sum(all);
  return denominator === 0 ? Number.NaN : sum(subset) / denominator;
}

function evaluateTrimRange(args, ctx) {
  const { fail, int } = makeThrower(ctx);
  if (args.length < 1 || args.length > 3) return fail("#VALUE!");
  const source = ctx.retrieve(args[0]);
  if (ctx.isIssue(source)) return source;
  const grid = toMatrix(source),
    trimRows = args[1] == null ? 3 : int(ctx.retrieve(args[1])),
    trimCols = args[2] == null ? 3 : int(ctx.retrieve(args[2]));
  if (![0, 1, 2, 3].includes(trimRows) || ![0, 1, 2, 3].includes(trimCols))
    return fail("#VALUE!");
  let top = 0,
    bottom = grid.length - 1,
    left = 0,
    right = (grid[0]?.length ?? 0) - 1;
  const rowEmpty = (row) => grid[row].every((cell, col) => col < left || col > right || isBlank(cell)),
    colEmpty = (col) => grid.every((row, r) => r < top || r > bottom || isBlank(row[col]));
  // Rows and columns are trimmed against each other until stable.
  for (let changed = true; changed;) {
    changed = false;
    if (trimRows & 1) while (top <= bottom && rowEmpty(top)) { top++; changed = true; }
    if (trimRows & 2) while (bottom >= top && rowEmpty(bottom)) { bottom--; changed = true; }
    if (trimCols & 1) while (left <= right && colEmpty(left)) { left++; changed = true; }
    if (trimCols & 2) while (right >= left && colEmpty(right)) { right--; changed = true; }
  }
  if (top > bottom || left > right) return fail("#CALC!");
  return grid.slice(top, bottom + 1).map((row) => row.slice(left, right + 1));
}

/* ------------------------------------------------------------------ */
/* GROUPBY and PIVOTBY                                                 */
/* ------------------------------------------------------------------ */

function buildAggregator(functionArg, ctx, helpers) {
  const { fail } = helpers;
  if (functionArg === undefined || functionArg === null) return fail("#CALC!");
  const isBuiltin = functionArg && typeof functionArg === "object" && functionArg.kind === "builtin-function",
    isClosure = functionArg && typeof functionArg === "object" && functionArg.kind === "formula-closure";
  if (!isBuiltin && !isClosure) return fail("#VALUE!");
  const name = isBuiltin ? functionArg.name : "";
  const nativeNumbers = (column) => numbersIn(column);
  const natives = {
    SUM: (column) => nativeNumbers(column).reduce((total, entry) => total + entry, 0),
    AVERAGE: (column) => {
      const entries = nativeNumbers(column);
      return entries.length ? entries.reduce((a, b) => a + b, 0) / entries.length : ctx.issue("#DIV/0!");
    },
    COUNT: (column) => nativeNumbers(column).length,
    COUNTA: (column) => flattenNestedValues(column).filter((entry) => !isBlank(entry)).length,
    MIN: (column) => (nativeNumbers(column).length ? Math.min(...nativeNumbers(column)) : 0),
    MAX: (column) => (nativeNumbers(column).length ? Math.max(...nativeNumbers(column)) : 0),
  };
  return (column, allColumn) => {
    let result;
    if (isBuiltin && name === "PERCENTOF") {
      const ratio = percentOfValues(column, allColumn);
      result = Number.isNaN(ratio) ? ctx.issue("#DIV/0!") : ratio;
    } else if (
      isBuiltin &&
      // Own entries only: the name comes from the formula, and a plain lookup would also find
      // what every object inherits, such as "constructor".
      Object.hasOwn(natives, name) &&
      !flattenNestedValues(column).some(ctx.isIssue)
    )
      result = natives[name](column);
    else result = ctx.callFunction(functionArg, [column.map((cell) => [cell])]);
    if (Array.isArray(result)) {
      const flat = flattenNestedValues(result);
      result = flat.length === 1 ? flat[0] : ctx.issue("#CALC!");
    }
    return result === undefined ? null : result;
  };
}

function groupKeyOf(value) {
  return isBlank(value) ? "b:" : `${typeof value}:${String(value).toLowerCase()}`;
}

function readSortOrder(sortArg, columnCount, helpers) {
  const { fail, num } = helpers;
  if (sortArg === undefined || sortArg === null) return [];
  const entries = flattenNestedValues(sortArg).map((entry) => Math.trunc(num(entry)));
  for (const entry of entries)
    if (entry === 0 || Math.abs(entry) > columnCount) return fail("#VALUE!");
  return entries;
}

// A tree of groups over the label columns. Each node holds the row indexes it
// covers; leaves are the deepest level.
function buildGroupTree(labelRows, rowIndexes, levels) {
  const root = { parts: [], rows: rowIndexes, children: [] };
  const build = (node, level) => {
    if (level >= levels) return;
    const byKey = new Map();
    for (const rowIndex of node.rows) {
      const label = labelRows[rowIndex][level],
        key = groupKeyOf(label);
      if (!byKey.has(key))
        byKey.set(key, { parts: [...node.parts, label], rows: [], children: [] });
      byKey.get(key).rows.push(rowIndex);
    }
    node.children = [...byKey.values()];
    for (const child of node.children) build(child, level + 1);
  };
  build(root, 0);
  return root;
}

function sortTree(node, level, sortKeys, labelColumnCount, aggregate) {
  if (!node.children.length) return;
  for (const child of node.children) child.agg = aggregate(child);
  const comparators = sortKeys.length ? sortKeys : [level + 1];
  node.children.sort((left, right) => {
    for (const key of comparators) {
      const column = Math.abs(key) - 1,
        direction = key < 0 ? -1 : 1;
      const pick = (candidate) =>
        column < labelColumnCount ? candidate.parts[column] : candidate.agg?.[column - labelColumnCount];
      const leftValue = pick(left),
        rightValue = pick(right);
      // A label column deeper than this level cannot order siblings.
      if (column < labelColumnCount && (column > level)) continue;
      const comparison = compareValues(leftValue, rightValue) * direction;
      if (comparison) return comparison;
    }
    return 0;
  });
  for (const child of node.children) sortTree(child, level + 1, sortKeys, labelColumnCount, aggregate);
}

// Emits groups in output order with totals. depth: 0 none, n>0 grand total at
// the bottom and subtotals for prefixes shorter than n, n<0 totals on top.
function emitTree(root, levels, totalDepth) {
  const entries = [],
    atTop = totalDepth < 0,
    depth = Math.abs(totalDepth);
  const visit = (node, level) => {
    if (level === levels) {
      entries.push({ type: "group", node });
      return;
    }
    const showSubtotal = level > 0 && level < depth && levels > 1 && level < levels;
    if (showSubtotal && atTop) entries.push({ type: "subtotal", node, level });
    for (const child of node.children) visit(child, level + 1);
    if (showSubtotal && !atTop) entries.push({ type: "subtotal", node, level });
  };
  if (depth >= 1 && atTop) entries.push({ type: "grand", node: root });
  visit(root, 0);
  if (depth >= 1 && !atTop) entries.push({ type: "grand", node: root });
  return entries;
}

function detectHeaders(headerArg, valueGrid, helpers) {
  const { num } = helpers;
  let mode;
  if (headerArg === undefined || headerArg === null) {
    const first = valueGrid[0] ?? [],
      second = valueGrid[1] ?? [];
    mode =
      valueGrid.length > 1 &&
      first.length &&
      first.every((cell) => typeof cell === "string") &&
      second.some((cell) => typeof cell === "number")
        ? 3
        : 0;
  } else mode = Math.trunc(num(headerArg));
  if (![0, 1, 2, 3].includes(mode)) return helpers.fail("#VALUE!");
  return { hasHeaders: mode === 1 || mode === 3, showHeaders: mode === 2 || mode === 3 };
}

function evaluateGroupBy(args, ctx, helpers) {
  const { fail, num } = helpers;
  if (args.length < 3 || args.length > 8) return fail("#VALUE!");
  for (const arg of args) if (ctx.isIssue(arg)) return arg;
  const labelGrid = toMatrix(args[0]),
    valueGrid = toMatrix(args[1]);
  if (!labelGrid.length || !valueGrid.length) return fail("#CALC!");
  const headers = detectHeaders(args[3], valueGrid, helpers),
    labelCount = labelGrid[0].length,
    valueCount = valueGrid[0].length,
    skip = headers.hasHeaders ? 1 : 0;
  if (labelGrid.length !== valueGrid.length) return fail("#VALUE!");
  const labelRows = labelGrid.slice(skip),
    dataRows = valueGrid.slice(skip),
    aggregator = buildAggregator(args[2], ctx, helpers),
    totalDepth = args[4] === undefined || args[4] === null ? 1 : Math.trunc(num(args[4])),
    sortKeys = readSortOrder(args[5], labelCount + valueCount, helpers);
  let included = labelRows.map((row, index) => index);
  if (args[6] !== undefined && args[6] !== null) {
    const filter = flattenNestedValues(args[6]);
    if (filter.length !== labelRows.length) return fail("#VALUE!");
    included = included.filter((index) => {
      const flag = filter[index];
      if (ctx.isIssue(flag)) throw flag;
      return typeof flag === "string" ? flag.toUpperCase() === "TRUE" : !!flag;
    });
  }
  if (!included.length) return fail("#CALC!");
  const allColumns = Array.from({ length: valueCount }, (unused, column) =>
      included.map((rowIndex) => dataRows[rowIndex][column]),
    ),
    aggregateNode = (node) =>
      allColumns.map((all, column) =>
        aggregator(
          node.rows.map((rowIndex) => dataRows[rowIndex][column]),
          all,
        ),
      ),
    root = buildGroupTree(labelRows, included, labelCount);
  root.agg = aggregateNode(root);
  sortTree(root, 0, sortKeys, labelCount, aggregateNode);
  const output = [];
  if (headers.showHeaders) {
    const headerRow = [];
    for (let column = 0; column < labelCount; column++)
      headerRow.push(headers.hasHeaders ? labelGrid[0][column] : `Field ${column + 1}`);
    for (let column = 0; column < valueCount; column++)
      headerRow.push(headers.hasHeaders ? valueGrid[0][column] : `Value ${column + 1}`);
    output.push(headerRow);
  }
  for (const entry of emitTree(root, labelCount, totalDepth)) {
    const agg = entry.node.agg ?? aggregateNode(entry.node);
    if (entry.type === "group")
      output.push([...entry.node.parts, ...agg]);
    else if (entry.type === "grand")
      output.push(["Total", ...Array(labelCount - 1).fill(""), ...agg]);
    else {
      const label = [...entry.node.parts, ...Array(labelCount - entry.node.parts.length).fill("")];
      label[entry.node.parts.length - 1] = `${entry.node.parts.at(-1)} Total`;
      output.push([...label, ...agg]);
    }
  }
  if (output.length * (labelCount + valueCount) > maxResultCells) return fail("#LIMIT!");
  return output;
}

function evaluatePivotBy(args, ctx, helpers) {
  const { fail, num } = helpers;
  if (args.length < 4 || args.length > 11) return fail("#VALUE!");
  for (const arg of args) if (ctx.isIssue(arg)) return arg;
  const rowGrid = toMatrix(args[0]),
    colGrid = toMatrix(args[1]),
    valueGrid = toMatrix(args[2]);
  if (!rowGrid.length || !colGrid.length || !valueGrid.length) return fail("#CALC!");
  if (colGrid[0].length !== 1 || valueGrid[0].length !== 1) return fail("#VALUE!");
  const headers = detectHeaders(args[4], valueGrid, helpers),
    skip = headers.hasHeaders ? 1 : 0,
    rowLabelCount = rowGrid[0].length;
  if (rowGrid.length !== valueGrid.length || colGrid.length !== valueGrid.length)
    return fail("#VALUE!");
  const labelRows = rowGrid.slice(skip),
    colLabels = colGrid.slice(skip).map((row) => row[0]),
    data = valueGrid.slice(skip).map((row) => row[0]),
    aggregator = buildAggregator(args[3], ctx, helpers),
    rowTotalDepth = args[5] === undefined || args[5] === null ? 1 : Math.trunc(num(args[5])),
    colTotalDepth = args[7] === undefined || args[7] === null ? 1 : Math.trunc(num(args[7])),
    rowSort = readSortOrder(args[6], rowLabelCount + 1, helpers),
    colSort = readSortOrder(args[8], 2, helpers),
    relativeTo = args[10] === undefined || args[10] === null ? 0 : Math.trunc(num(args[10]));
  if (![0, 1, 2].includes(relativeTo)) return fail("#VALUE!");
  let included = labelRows.map((row, index) => index);
  if (args[9] !== undefined && args[9] !== null) {
    const filter = flattenNestedValues(args[9]);
    if (filter.length !== labelRows.length) return fail("#VALUE!");
    included = included.filter((index) => {
      const flag = filter[index];
      if (ctx.isIssue(flag)) throw flag;
      return typeof flag === "string" ? flag.toUpperCase() === "TRUE" : !!flag;
    });
  }
  if (!included.length) return fail("#CALC!");
  const colTree = buildGroupTree(colLabels.map((label) => [label]), included, 1),
    rowTree = buildGroupTree(labelRows, included, rowLabelCount),
    valuesOf = (rows) => rows.map((rowIndex) => data[rowIndex]),
    grandValues = valuesOf(included),
    colRows = new Map(colTree.children.map((child) => [groupKeyOf(child.parts[0]), child.rows])),
    intersect = (rows, colKey) => {
      const set = new Set(colRows.get(colKey) ?? []);
      return rows.filter((rowIndex) => set.has(rowIndex));
    },
    // The reference population for PERCENTOF, per relative_to.
    reference = (rows, colKey) =>
      relativeTo === 2
        ? grandValues
        : relativeTo === 1
          ? valuesOf(rows)
          : colKey === null
            ? grandValues
            : valuesOf(colRows.get(colKey));
  colTree.children.forEach((child) => (child.agg = [aggregator(valuesOf(child.rows), reference(child.rows, groupKeyOf(child.parts[0])))]));
  colTree.agg = [aggregator(grandValues, grandValues)];
  // Column order: sort keys are 1 = column label, 2 = column total.
  colTree.children.sort((left, right) => {
    for (const key of colSort.length ? colSort : [1]) {
      const direction = key < 0 ? -1 : 1,
        comparison =
          Math.abs(key) === 1
            ? compareValues(left.parts[0], right.parts[0])
            : compareValues(left.agg[0], right.agg[0]);
      if (comparison) return comparison * direction;
    }
    return 0;
  });
  const aggregateRow = (node) => [aggregator(valuesOf(node.rows), reference(node.rows, null))];
  rowTree.agg = aggregateRow(rowTree);
  sortTree(rowTree, 0, rowSort, rowLabelCount, aggregateRow);
  const showColTotal = colTotalDepth !== 0,
    totalOnLeft = colTotalDepth < 0,
    colKeys = colTree.children.map((child) => groupKeyOf(child.parts[0])),
    cellValue = (rows, colKey) => {
      const rowsHere = colKey === null ? rows : intersect(rows, colKey);
      if (!rowsHere.length) return "";
      return aggregator(valuesOf(rowsHere), reference(rows, colKey));
    },
    header = [];
  for (let column = 0; column < rowLabelCount; column++)
    header.push(headers.hasHeaders && headers.showHeaders ? rowGrid[0][column] : "");
  if (showColTotal && totalOnLeft) header.push("Total");
  for (const child of colTree.children) header.push(child.parts[0]);
  if (showColTotal && !totalOnLeft) header.push("Total");
  const output = [header];
  for (const entry of emitTree(rowTree, rowLabelCount, rowTotalDepth)) {
    const rows = entry.node.rows,
      label =
        entry.type === "group"
          ? [...entry.node.parts]
          : entry.type === "grand"
            ? ["Total", ...Array(rowLabelCount - 1).fill("")]
            : (() => {
                const parts = [...entry.node.parts, ...Array(rowLabelCount - entry.node.parts.length).fill("")];
                parts[entry.node.parts.length - 1] = `${entry.node.parts.at(-1)} Total`;
                return parts;
              })(),
      cells = colKeys.map((key) => cellValue(rows, key)),
      total = showColTotal ? [cellValue(rows, null)] : [];
    output.push([...label, ...(totalOnLeft ? total : []), ...cells, ...(totalOnLeft ? [] : total)]);
  }
  if (output.length * output[0].length > maxResultCells) return fail("#LIMIT!");
  return output;
}

function evaluateClosureAwareFunction(name, args, ctx) {
  const helpers = makeThrower(ctx);
  try {
    return name === "GROUPBY" ? evaluateGroupBy(args, ctx, helpers) : evaluatePivotBy(args, ctx, helpers);
  } catch (error) {
    if (ctx.isIssue(error)) return error;
    throw error;
  }
}

/* ------------------------------------------------------------------ */
/* FORECAST.ETS family (additive error, trend and seasonality)         */
/* ------------------------------------------------------------------ */

const etsLimits = { points: 50000 };

// Inverse standard normal CDF (Acklam's rational approximation, relative error
// about 1.2e-9).
function normalInverse(p) {
  const a = [-3.969683028665376e1, 2.209460984245205e2, -2.759285104469687e2, 1.38357751867269e2, -3.066479806614716e1, 2.506628277459239],
    b = [-5.447609879822406e1, 1.615858368580409e2, -1.556989798598866e2, 6.680131188771972e1, -1.328068155288572e1],
    c = [-7.784894002430293e-3, -3.223964580411365e-1, -2.400758277161838, -2.549732539343734, 4.374664141464968, 2.938163982698783],
    d = [7.784695709041462e-3, 3.224671290700398e-1, 2.445134137142996, 3.754408661907416];
  if (p <= 0 || p >= 1) return Number.NaN;
  const low = 0.02425;
  if (p < low) {
    const q = Math.sqrt(-2 * Math.log(p));
    return (((((c[0] * q + c[1]) * q + c[2]) * q + c[3]) * q + c[4]) * q + c[5]) / ((((d[0] * q + d[1]) * q + d[2]) * q + d[3]) * q + 1);
  }
  if (p > 1 - low) return -normalInverse(1 - p);
  const q = p - 0.5,
    r = q * q;
  return ((((((a[0] * r + a[1]) * r + a[2]) * r + a[3]) * r + a[4]) * r + a[5]) * q) / (((((b[0] * r + b[1]) * r + b[2]) * r + b[3]) * r + b[4]) * r + 1);
}

// Aggregation codes for duplicate timestamps: 1 AVERAGE, 2 COUNT, 3 COUNTA,
// 4 MAX, 5 MEDIAN, 6 MIN, 7 SUM.
function aggregateDuplicates(entries, mode) {
  const sorted = [...entries].sort((a, b) => a - b);
  switch (mode) {
    case 1: return entries.reduce((a, b) => a + b, 0) / entries.length;
    case 2:
    case 3: return entries.length;
    case 4: return Math.max(...entries);
    case 5: {
      const middle = sorted.length >> 1;
      return sorted.length % 2 ? sorted[middle] : (sorted[middle - 1] + sorted[middle]) / 2;
    }
    case 6: return Math.min(...entries);
    default: return entries.reduce((a, b) => a + b, 0);
  }
}

/** Turns (values, timeline) into an evenly spaced series. */
function prepareSeries(valueGrid, timelineGrid, completion, aggregation, ctx) {
  const { fail } = makeThrower(ctx),
    values = flattenNestedValues(valueGrid),
    times = flattenNestedValues(timelineGrid);
  if (values.length !== times.length) return fail("#N/A");
  const pairs = [];
  for (let index = 0; index < values.length; index++) {
    const time = times[index],
      value = values[index];
    if (ctx.isIssue(time)) throw time;
    if (ctx.isIssue(value)) throw value;
    if (typeof time !== "number" || !Number.isFinite(time)) return fail("#VALUE!");
    if (isBlank(value)) continue;
    if (typeof value !== "number") return fail("#VALUE!");
    pairs.push([time, value]);
  }
  if (pairs.length < 2) return fail("#VALUE!");
  pairs.sort((left, right) => left[0] - right[0]);
  const byTime = [];
  for (const [time, value] of pairs) {
    const last = byTime.at(-1);
    if (last && last.time === time) last.values.push(value);
    else byTime.push({ time, values: [value] });
  }
  if (byTime.length < 2) return fail("#NUM!");
  const unique = byTime.map((entry) => ({
    time: entry.time,
    value: aggregateDuplicates(entry.values, aggregation),
  }));
  let step = Infinity;
  for (let index = 1; index < unique.length; index++)
    step = Math.min(step, unique[index].time - unique[index - 1].time);
  if (!(step > 0)) return fail("#NUM!");
  const tolerance = 1e-7 * Math.max(1, Math.abs(step));
  const gridSize = Math.round((unique.at(-1).time - unique[0].time) / step) + 1;
  if (gridSize > etsLimits.points) return fail("#LIMIT!");
  const series = new Array(gridSize).fill(null);
  for (const entry of unique) {
    const position = (entry.time - unique[0].time) / step;
    if (Math.abs(position - Math.round(position)) * step > tolerance * 10) return fail("#NUM!");
    series[Math.round(position)] = entry.value;
  }
  // Fill gaps: completion 1 interpolates linearly, 0 treats gaps as zero.
  for (let index = 0; index < series.length; index++) {
    if (series[index] !== null) continue;
    if (completion === 0) { series[index] = 0; continue; }
    let before = index - 1;
    while (series[before] === null) before--;
    let after = index + 1;
    while (series[after] === null) after++;
    // Interpolate from original anchors only.
    const fraction = (index - before) / (after - before);
    series[index] = series[before] + (series[after] - series[before]) * fraction;
  }
  return { start: unique[0].time, step, series };
}

// Autocorrelation with each lag normalised by its own overlap, so a series
// that repeats exactly with period p scores close to 1 at p.
function autocorrelation(values, lag) {
  const n = values.length,
    mean = values.reduce((a, b) => a + b, 0) / n;
  let numerator = 0,
    denominator = 0;
  for (let index = 0; index < n; index++) {
    denominator += (values[index] - mean) ** 2;
    if (index + lag < n) numerator += (values[index] - mean) * (values[index + lag] - mean);
  }
  return denominator === 0 ? 0 : (numerator / (n - lag)) / (denominator / n);
}

/**
 * Detects a seasonal period from the autocorrelation of the detrended series.
 * Returns 1 when no seasonality is found (the value Excel reports).
 */
function detectSeasonality(series) {
  const n = series.length;
  if (n < 6) return 1;
  // Remove a least-squares line first so a trend is not mistaken for a season.
  const meanIndex = (n - 1) / 2,
    meanValue = series.reduce((a, b) => a + b, 0) / n;
  let covariance = 0,
    variance = 0;
  for (let index = 0; index < n; index++) {
    covariance += (index - meanIndex) * (series[index] - meanValue);
    variance += (index - meanIndex) ** 2;
  }
  const slope = covariance / variance,
    detrended = series.map((value, index) => value - slope * (index - meanIndex));
  const maxLag = Math.floor(n / 2),
    scores = [0, 0];
  for (let lag = 2; lag <= maxLag; lag++) scores[lag] = autocorrelation(detrended, lag);
  let best = 0;
  for (let lag = 2; lag <= maxLag; lag++) {
    const isPeak = (scores[lag] >= (scores[lag - 1] ?? -1)) && (lag === maxLag || scores[lag] >= scores[lag + 1]);
    if (isPeak && scores[lag] > (scores[best] ?? 0)) best = lag;
  }
  if (best === 0 || scores[best] < 0.4) return 1;
  // Prefer the shortest period whose score is nearly as high (avoids reporting
  // a multiple of the true period).
  for (let lag = 2; lag < best; lag++)
    if (best % lag === 0 && scores[lag] >= 0.9 * scores[best]) return lag;
  return best;
}

function runSmoothing(series, period, alpha, beta, gamma, start, keep) {
  let level = start.level,
    trend = start.trend;
  const seasonal = [...start.seasonal],
    n = series.length,
    fitted = keep ? new Array(n) : null;
  let sse = 0;
  for (let index = 0; index < n; index++) {
    const seasonIndex = period > 1 ? index % period : 0,
      season = period > 1 ? seasonal[seasonIndex] : 0,
      predicted = level + trend + season,
      error = series[index] - predicted;
    sse += error * error;
    if (fitted) fitted[index] = predicted;
    const newLevel = alpha * (series[index] - season) + (1 - alpha) * (level + trend);
    trend = beta * (newLevel - level) + (1 - beta) * trend;
    if (period > 1)
      seasonal[seasonIndex] = gamma * (series[index] - newLevel) + (1 - gamma) * season;
    level = newLevel;
  }
  return { sse, level, trend, seasonal, fitted };
}

function initialState(series, period) {
  const n = series.length;
  if (period > 1 && n >= 2 * period) {
    const mean = (from, to) => series.slice(from, to).reduce((a, b) => a + b, 0) / (to - from),
      first = mean(0, period),
      second = mean(period, 2 * period),
      trend = (second - first) / period,
      seasonal = Array.from({ length: period }, (unused, index) => series[index] - (first + trend * (index - (period - 1) / 2)));
    const seasonalMean = seasonal.reduce((a, b) => a + b, 0) / period;
    return {
      level: first - trend * ((period + 1) / 2),
      trend,
      seasonal: seasonal.map((value) => value - seasonalMean),
    };
  }
  const count = Math.min(n, Math.max(3, Math.min(10, n))),
    meanIndex = (count - 1) / 2,
    meanValue = series.slice(0, count).reduce((a, b) => a + b, 0) / count;
  let covariance = 0,
    variance = 0;
  for (let index = 0; index < count; index++) {
    covariance += (index - meanIndex) * (series[index] - meanValue);
    variance += (index - meanIndex) ** 2;
  }
  const trend = variance ? covariance / variance : 0,
    intercept = meanValue - trend * meanIndex;
  return { level: intercept - trend, trend, seasonal: new Array(Math.max(period, 1)).fill(0) };
}

// Small deterministic Nelder-Mead over the unit cube.
function minimizeUnitCube(objective, starts, dimensions, iterations = 160) {
  const clamp = (point) => point.map((value) => Math.min(1, Math.max(0, value)));
  let best = null;
  for (const startPoint of starts) {
    let simplex = [startPoint];
    for (let axis = 0; axis < dimensions; axis++) {
      const vertex = [...startPoint];
      vertex[axis] = vertex[axis] > 0.5 ? vertex[axis] - 0.25 : vertex[axis] + 0.25;
      simplex.push(vertex);
    }
    let scored = simplex.map((point) => ({ point: clamp(point), value: objective(clamp(point)) }));
    for (let iteration = 0; iteration < iterations; iteration++) {
      scored.sort((a, b) => a.value - b.value);
      const worst = scored[dimensions],
        centroid = Array.from({ length: dimensions }, (unused, axis) =>
          scored.slice(0, dimensions).reduce((total, entry) => total + entry.point[axis], 0) / dimensions);
      const along = (factor) => clamp(centroid.map((value, axis) => value + factor * (worst.point[axis] - value)));
      const reflected = along(-1),
        reflectedValue = objective(reflected);
      if (reflectedValue < scored[0].value) {
        const expanded = along(-2),
          expandedValue = objective(expanded);
        scored[dimensions] = expandedValue < reflectedValue ? { point: expanded, value: expandedValue } : { point: reflected, value: reflectedValue };
      } else if (reflectedValue < scored[dimensions - 1].value) {
        scored[dimensions] = { point: reflected, value: reflectedValue };
      } else {
        const contracted = along(0.5),
          contractedValue = objective(contracted);
        if (contractedValue < worst.value) scored[dimensions] = { point: contracted, value: contractedValue };
        else
          scored = scored.map((entry, index) => {
            if (index === 0) return entry;
            const shrunk = clamp(entry.point.map((value, axis) => scored[0].point[axis] + 0.5 * (value - scored[0].point[axis])));
            return { point: shrunk, value: objective(shrunk) };
          });
      }
      if (Math.abs(scored[dimensions].value - scored[0].value) < 1e-12 * (1 + Math.abs(scored[0].value))) break;
    }
    scored.sort((a, b) => a.value - b.value);
    if (!best || scored[0].value < best.value) best = scored[0];
  }
  return best;
}

/**
 * Fits additive-error, additive-trend, additive-seasonality smoothing
 * (Holt-Winters form) by minimising the one-step-ahead squared error with a
 * deterministic multi-start Nelder-Mead search. Excel's optimiser is not
 * published, so parameters can differ from Excel's in the later digits.
 */
function fitSmoothing(series, period) {
  const start = initialState(series, period),
    usesSeason = period > 1,
    dimensions = usesSeason ? 3 : 2,
    objective = (point) =>
      runSmoothing(series, period, point[0], point[1], usesSeason ? point[2] : 0, start, false).sse;
  const starts = [
    [0.3, 0.1, 0.1],
    [0.8, 0.2, 0.3],
    [0.1, 0.02, 0.5],
    [0.5, 0.5, 0.05],
  ].map((point) => point.slice(0, dimensions));
  const best = minimizeUnitCube(objective, starts, dimensions),
    [alpha, beta] = best.point,
    gamma = usesSeason ? best.point[2] : 0,
    run = runSmoothing(series, period, alpha, beta, gamma, start, true);
  return { alpha, beta, gamma, period, n: series.length, ...run };
}

function forecastAt(fit, stepsAhead) {
  const season = fit.period > 1 ? fit.seasonal[(fit.n - 1 + stepsAhead) % fit.period] : 0;
  return fit.level + stepsAhead * fit.trend + season;
}

function errorStatistics(series, fit) {
  const n = series.length;
  let absolute = 0,
    squared = 0,
    smape = 0,
    smapeCount = 0;
  for (let index = 0; index < n; index++) {
    const error = series[index] - fit.fitted[index];
    absolute += Math.abs(error);
    squared += error * error;
    const denominator = Math.abs(series[index]) + Math.abs(fit.fitted[index]);
    if (denominator > 0) { smape += (2 * Math.abs(error)) / denominator; smapeCount++; }
  }
  const lag = fit.period > 1 ? fit.period : 1;
  let naive = 0,
    naiveCount = 0;
  for (let index = lag; index < n; index++) { naive += Math.abs(series[index] - series[index - lag]); naiveCount++; }
  const mae = absolute / n;
  return {
    mae,
    rmse: Math.sqrt(squared / n),
    smape: smapeCount ? smape / smapeCount : 0,
    mase: naiveCount && naive > 0 ? mae / (naive / naiveCount) : 0,
  };
}

function resolveSeasonality(arg, series, helpers) {
  const { num, fail } = helpers;
  if (arg === undefined || arg === null) return detectSeasonality(series);
  const requested = Math.trunc(num(arg));
  if (requested < 0 || requested > 8760) return fail("#NUM!");
  if (requested === 1) return detectSeasonality(series);
  if (requested === 0) return 1;
  if (series.length < 2 * requested) return fail("#NUM!");
  return requested;
}

function evaluateForecast(name, args, ctx) {
  const helpers = makeThrower(ctx),
    { fail, num, int } = helpers,
    values = args.map(ctx.retrieve),
    read = (index) => values[index];
  for (const value of values) if (ctx.isIssue(value)) return value;
  const layout = {
    "FORECAST.ETS": { target: 0, values: 1, timeline: 2, season: 3, completion: 4, aggregation: 5, min: 3, max: 6 },
    "FORECAST.ETS.CONFINT": { target: 0, values: 1, timeline: 2, level: 3, season: 4, completion: 5, aggregation: 6, min: 3, max: 7 },
    "FORECAST.ETS.SEASONALITY": { values: 0, timeline: 1, completion: 2, aggregation: 3, min: 2, max: 4 },
    "FORECAST.ETS.STAT": { values: 0, timeline: 1, stat: 2, season: 3, completion: 4, aggregation: 5, min: 3, max: 6 },
  }[name];
  if (args.length < layout.min || args.length > layout.max) return fail("#VALUE!");
  const completion = layout.completion !== undefined && read(layout.completion) !== undefined ? int(read(layout.completion)) : 1,
    aggregation = layout.aggregation !== undefined && read(layout.aggregation) !== undefined ? int(read(layout.aggregation)) : 1;
  if (![0, 1].includes(completion) || aggregation < 1 || aggregation > 7) return fail("#NUM!");
  const prepared = prepareSeries(read(layout.values), read(layout.timeline), completion, aggregation, ctx),
    { series, start, step } = prepared;
  if (name === "FORECAST.ETS.SEASONALITY") return detectSeasonality(series);
  const period = resolveSeasonality(layout.season !== undefined ? read(layout.season) : undefined, series, helpers);
  if (name === "FORECAST.ETS.STAT") {
    const type = int(read(layout.stat));
    if (type < 1 || type > 8) return fail("#NUM!");
    if (type === 8) return step;
    const fit = fitSmoothing(series, period);
    if (type === 1) return fit.alpha;
    if (type === 2) return fit.beta;
    if (type === 3) return fit.gamma;
    const stats = errorStatistics(series, fit);
    return [stats.mase, stats.smape, stats.mae, stats.rmse][type - 4];
  }
  const target = num(read(layout.target)),
    position = (target - start) / step;
  if (Math.abs(position - Math.round(position)) > 1e-6 || position < 0) return fail("#NUM!");
  const index = Math.round(position),
    fit = fitSmoothing(series, period);
  const last = series.length - 1;
  if (name === "FORECAST.ETS") return index <= last ? fit.fitted[index] : forecastAt(fit, index - last);
  // CONFINT
  const confidence = layout.level !== undefined && read(layout.level) !== undefined ? num(read(layout.level)) : 0.95;
  if (!(confidence > 0 && confidence < 1)) return fail("#NUM!");
  const horizon = Math.max(1, index - last),
    parameters = period > 1 ? 3 + period : 3,
    degrees = Math.max(1, series.length - parameters),
    sigma = Math.sqrt(fit.sse / degrees),
    alpha = fit.alpha,
    betaEc = fit.alpha * fit.beta,
    gammaEc = fit.gamma * (1 - fit.alpha);
  let multiplier = 1;
  for (let j = 1; j < horizon; j++) {
    const coefficient = alpha + betaEc * j + (period > 1 && j % period === 0 ? gammaEc : 0);
    multiplier += coefficient * coefficient;
  }
  return normalInverse((1 + confidence) / 2) * sigma * Math.sqrt(multiplier);
}

/* ------------------------------------------------------------------ */
/* Odd-period bonds and French depreciation                            */
/* ------------------------------------------------------------------ */

function dateHelpers(clock) {
  const system = clock?.dateSystem ?? "1900",
    parts = (serial) => serialToDateParts(serial, system),
    toSerial = (year, month, day) => dateToSerial(year, month, day, system),
    monthLength = (year, month) => daysInExcelMonth(year, month),
    isLastDay = ({ year, month, day }) => day === monthLength(year, month);
  // Adds whole months keeping the anchor day, or the last day when the anchor
  // is a month end (the convention Excel uses for coupon dates).
  const addMonths = (serial, months, anchorSerial = serial) => {
    const { year, month } = parts(serial),
      anchor = parts(anchorSerial),
      zeroBased = year * 12 + (month - 1) + months,
      newYear = Math.floor(zeroBased / 12),
      newMonth = (zeroBased % 12) + 1,
      length = monthLength(newYear, newMonth),
      day = isLastDay(anchor) ? length : Math.min(anchor.day, length);
    return toSerial(newYear, newMonth, day);
  };
  const days30360 = (from, to, european) => {
    let a = parts(from),
      b = parts(to);
    let d1 = a.day,
      d2 = b.day;
    if (european) {
      if (d1 === 31) d1 = 30;
      if (d2 === 31) d2 = 30;
    } else {
      const febLast = (p) => p.month === 2 && p.day === monthLength(p.year, 2);
      if (febLast(a) && febLast(b)) d2 = 30;
      if (febLast(a)) d1 = 30;
      if (d2 === 31 && d1 >= 30) d2 = 30;
      if (d1 === 31) d1 = 30;
    }
    return (b.year - a.year) * 360 + (b.month - a.month) * 30 + (d2 - d1);
  };
  const dayDiff = (from, to, basis) =>
    basis === 0 ? days30360(from, to, false) : basis === 4 ? days30360(from, to, true) : to - from;
  const periodLength = (from, to, frequency, basis) =>
    basis === 1 ? to - from : basis === 3 ? 365 / frequency : 360 / frequency;
  const yearFraction = (from, to, basis) => {
    if (from > to) [from, to] = [to, from];
    if (basis === 0) return days30360(from, to, false) / 360;
    if (basis === 4) return days30360(from, to, true) / 360;
    if (basis === 2) return (to - from) / 360;
    if (basis === 3) return (to - from) / 365;
    const a = parts(from),
      b = parts(to),
      leap = (year) => (year % 4 === 0 && (year % 100 !== 0 || year % 400 === 0));
    const withinOneYear = a.year === b.year || (b.year === a.year + 1 && (a.month > b.month || (a.month === b.month && a.day >= b.day)));
    if (withinOneYear) {
      let denominator = 365;
      if (a.year === b.year) denominator = leap(a.year) ? 366 : 365;
      else {
        const feb29Of = (year) => toSerial(year, 2, 29);
        denominator =
          (leap(a.year) && from <= feb29Of(a.year) && to >= feb29Of(a.year)) ||
          (leap(b.year) && from <= feb29Of(b.year) && to >= feb29Of(b.year))
            ? 366
            : 365;
      }
      return (to - from) / denominator;
    }
    let total = 0;
    for (let year = a.year; year <= b.year; year++) total += leap(year) ? 366 : 365;
    return (to - from) / (total / (b.year - a.year + 1));
  };
  return { addMonths, dayDiff, periodLength, yearFraction, parts };
}

function readBondDate(value, ctx, helpers, clock) {
  const { fail, scalar } = helpers;
  let raw = scalar(value);
  if (typeof raw === "string") {
    const parsed = parseDateText(raw, clock);
    if (parsed === undefined) return fail("#VALUE!");
    raw = parsed;
  }
  if (typeof raw === "boolean" || isBlank(raw)) return fail("#VALUE!");
  if (typeof raw !== "number" || !Number.isFinite(raw)) return fail("#VALUE!");
  const serial = Math.floor(raw);
  if (serial < 0 || serial > dateSystemMaxSerial(clock?.dateSystem ?? "1900")) return fail("#NUM!");
  return serial;
}

// Present value (per 100 face) of a security with an odd first period.
function oddFirstPriceValue(input, dates) {
  const { settlement, maturity, issue, firstCoupon, rate, yld, redemption, frequency, basis } = input,
    monthsPerPeriod = 12 / frequency,
    coupon = (100 * rate) / frequency,
    perPeriod = yld / frequency;
  // Quasi-coupon dates stepping back from the first coupon until one falls on or before issue.
  const quasi = [firstCoupon];
  while (quasi[0] > issue) quasi.unshift(dates.addMonths(firstCoupon, -monthsPerPeriod * quasi.length, firstCoupon));
  let accruedFraction = 0,
    oddCouponFraction = 0,
    timeToFirst = 0;
  for (let index = 1; index < quasi.length; index++) {
    const periodStart = quasi[index - 1],
      periodEnd = quasi[index],
      length = dates.periodLength(periodStart, periodEnd, frequency, basis),
      from = Math.max(periodStart, issue);
    oddCouponFraction += dates.dayDiff(from, periodEnd, basis) / length;
    const accruedTo = Math.min(Math.max(settlement, from), periodEnd);
    accruedFraction += dates.dayDiff(from, accruedTo, basis) / length;
    const remainingFrom = Math.max(settlement, periodStart);
    if (periodEnd > settlement) timeToFirst += dates.dayDiff(remainingFrom, periodEnd, basis) / length;
  }
  // Regular coupons after the first: first coupon + k periods, rounded up to maturity.
  let regular = 0;
  while (dates.addMonths(firstCoupon, monthsPerPeriod * regular, firstCoupon) < maturity) regular++;
  let price = redemption / (1 + perPeriod) ** (timeToFirst + regular);
  price += (coupon * oddCouponFraction) / (1 + perPeriod) ** timeToFirst;
  for (let k = 1; k <= regular; k++) price += coupon / (1 + perPeriod) ** (timeToFirst + k);
  return price - coupon * accruedFraction;
}

// Price (per 100 face) of a security with an odd last period.
function oddLastPriceValue(input, dates) {
  const { settlement, maturity, lastInterest, rate, yld, redemption, frequency, basis } = input,
    monthsPerPeriod = 12 / frequency,
    coupon = (100 * rate) / frequency,
    perPeriod = yld / frequency;
  const quasi = [lastInterest];
  while (quasi.at(-1) < maturity)
    quasi.push(dates.addMonths(lastInterest, monthsPerPeriod * quasi.length, lastInterest));
  let couponFraction = 0,
    accruedFraction = 0,
    discountFraction = 0;
  for (let index = 1; index < quasi.length; index++) {
    const periodStart = quasi[index - 1],
      periodEnd = Math.min(quasi[index], maturity),
      length = dates.periodLength(periodStart, quasi[index], frequency, basis);
    couponFraction += dates.dayDiff(periodStart, periodEnd, basis) / length;
    const accruedTo = Math.min(Math.max(settlement, periodStart), periodEnd);
    accruedFraction += dates.dayDiff(periodStart, accruedTo, basis) / length;
    const discountFrom = Math.max(settlement, periodStart);
    if (periodEnd > settlement) discountFraction += dates.dayDiff(discountFrom, periodEnd, basis) / length;
  }
  return (redemption + coupon * couponFraction) / (1 + perPeriod * discountFraction) - coupon * accruedFraction;
}

// Solves price(yield) = target for a price that falls as the yield rises.
function solveYield(priceOf, target) {
  let low = -0.999,
    high = 10;
  const lowPrice = priceOf(low),
    highPrice = priceOf(high);
  if (![lowPrice, highPrice].every(Number.isFinite) || target > lowPrice || target < highPrice) return Number.NaN;
  for (let iteration = 0; iteration < 200; iteration++) {
    const middle = (low + high) / 2,
      price = priceOf(middle);
    if (!Number.isFinite(price)) return Number.NaN;
    if (price > target) low = middle;
    else high = middle;
    if (high - low < 1e-14) break;
  }
  return (low + high) / 2;
}

function evaluateBondFunction(name, args, ctx) {
  const helpers = makeThrower(ctx),
    { fail, num, int } = helpers,
    dates = dateHelpers(ctx.clock),
    values = args.map(ctx.retrieve);
  for (const value of values) if (ctx.isIssue(value)) return value;
  const isFirst = name.startsWith("ODDF"),
    isLast = name.startsWith("ODDL");
  if (isFirst || isLast) {
    const required = isFirst ? 8 : 7;
    if (args.length < required || args.length > required + 1) return fail("#VALUE!");
    const readDate = (value) => readBondDate(value, ctx, helpers, ctx.clock),
      settlement = readDate(values[0]),
      maturity = readDate(values[1]),
      anchor = readDate(values[2]);
    let firstCoupon, offset;
    if (isFirst) { firstCoupon = readDate(values[3]); offset = 4; } else offset = 3;
    const rate = num(values[offset]),
      priceOrYield = num(values[offset + 1]),
      redemption = num(values[offset + 2]),
      frequency = int(values[offset + 3]),
      basis = values[offset + 4] === undefined ? 0 : int(values[offset + 4]);
    if (![1, 2, 4].includes(frequency) || basis < 0 || basis > 4) return fail("#NUM!");
    if (rate < 0 || redemption <= 0) return fail("#NUM!");
    const isPrice = name.endsWith("PRICE");
    if (isPrice ? priceOrYield < 0 : priceOrYield <= 0) return fail("#NUM!");
    if (isFirst ? !(maturity > firstCoupon && firstCoupon > settlement && settlement > anchor)
                : !(maturity > settlement && settlement > anchor)) return fail("#NUM!");
    const base = { settlement, maturity, rate, redemption, frequency, basis },
      priceFor = isFirst
        ? (yld) => oddFirstPriceValue({ ...base, issue: anchor, firstCoupon, yld }, dates)
        : (yld) => oddLastPriceValue({ ...base, lastInterest: anchor, yld }, dates);
    if (isPrice) {
      const price = priceFor(priceOrYield);
      return Number.isFinite(price) ? price : fail("#NUM!");
    }
    const solved = solveYield(priceFor, priceOrYield);
    return Number.isNaN(solved) ? fail("#NUM!") : solved;
  }
  // AMORLINC / AMORDEGRC
  if (args.length < 6 || args.length > 7) return fail("#VALUE!");
  const cost = num(values[0]),
    purchased = readBondDate(values[1], ctx, helpers, ctx.clock),
    firstPeriod = readBondDate(values[2], ctx, helpers, ctx.clock),
    salvage = num(values[3]),
    period = num(values[4]),
    rate = num(values[5]),
    basis = values[6] === undefined ? 0 : int(values[6]);
  if (cost <= 0 || salvage < 0 || salvage > cost || period < 0 || rate <= 0 || basis < 0 || basis > 4 || basis === 2 || firstPeriod < purchased)
    return fail("#NUM!");
  const periodIndex = Math.trunc(period),
    firstFraction = dates.yearFraction(purchased, firstPeriod, basis);
  if (name === "AMORLINC") {
    const fullPeriodDepreciation = cost * rate,
      firstDepreciation = firstFraction * rate * cost,
      fullPeriods = Math.floor((cost - salvage - firstDepreciation) / fullPeriodDepreciation);
    if (periodIndex === 0) return firstDepreciation;
    if (periodIndex <= fullPeriods) return fullPeriodDepreciation;
    if (periodIndex === fullPeriods + 1)
      return cost - salvage - fullPeriodDepreciation * fullPeriods - firstDepreciation;
    return 0;
  }
  const life = 1 / rate;
  if ((life > 0 && life < 1) || (life > 1 && life < 2) || (life > 2 && life < 3) || (life > 3 && life < 4))
    return fail("#NUM!");
  const coefficient = life < 3 ? 1 : life < 5 ? 1.5 : life <= 6 ? 2 : 2.5,
    degressiveRate = rate * coefficient,
    roundHalfUp = (value) => Math.floor(value + 0.5 + 1e-9);
  let remainingCost = cost,
    depreciation = roundHalfUp(firstFraction * degressiveRate * remainingCost);
  remainingCost -= depreciation;
  let remainder = remainingCost - salvage;
  for (let index = 0; index < periodIndex; index++) {
    depreciation = roundHalfUp(degressiveRate * remainingCost);
    remainder -= depreciation;
    if (remainder < 0)
      return periodIndex - index <= 1 ? roundHalfUp(remainingCost * 0.5) : 0;
    remainingCost -= depreciation;
  }
  return periodIndex === 0 ? roundHalfUp(firstFraction * degressiveRate * cost) : depreciation;
}

/* ------------------------------------------------------------------ */
/* GETPIVOTDATA, INFO, PHONETIC                                        */
/* ------------------------------------------------------------------ */

function parseOutputRange(range) {
  const match = /^\$?([A-Z]{1,3})\$?(\d+):\$?([A-Z]{1,3})\$?(\d+)$/i.exec(range);
  if (!match) return null;
  const column = (letters) => letters.toUpperCase().split("").reduce((total, letter) => total * 26 + letter.charCodeAt(0) - 64, 0);
  return { col1: column(match[1]), row1: Number(match[2]), col2: column(match[3]), row2: Number(match[4]) };
}

const columnLetters = (column) => {
  let letters = "";
  for (let value = column; value > 0; value = Math.floor((value - 1) / 26))
    letters = String.fromCharCode(65 + ((value - 1) % 26)) + letters;
  return letters;
};

function evaluatePivotData(args, ctx) {
  const { fail, text } = makeThrower(ctx);
  if (args.length < 2 || args.length % 2 !== 0) return fail("#VALUE!");
  const dataField = text(ctx.retrieve(args[0])).toLowerCase(),
    location = ctx.resolveRef?.(args[1]);
  if (!location) return fail("#REF!");
  const sheet = location.sheet,
    pivot = (sheet.pivots ?? []).find((candidate) => {
      const bounds = parseOutputRange(candidate.outputRange);
      return bounds && location.row >= bounds.row1 && location.row <= bounds.row2 && location.col >= bounds.col1 && location.col <= bounds.col2;
    });
  if (!pivot) return fail("#REF!");
  const bounds = parseOutputRange(pivot.outputRange),
    rowFields = pivot.rowFields ?? [],
    columnFields = pivot.columnFields ?? [],
    firstValueColumn = bounds.col1 + Math.max(1, rowFields.length),
    cellAt = (row, col) => ctx.readCell(sheet.id, `${columnLetters(col)}${row}`),
    label = (value) => (isBlank(value) ? "(blank)" : String(value)).toLowerCase();
  const pairs = [];
  for (let index = 2; index < args.length; index += 2)
    pairs.push([text(ctx.retrieve(args[index])).toLowerCase(), label(makeThrower(ctx).scalar(ctx.retrieve(args[index + 1])))]);
  const rowItems = [],
    columnItems = new Map();
  for (const [field, item] of pairs) {
    const rowIndex = rowFields.findIndex((name) => name.toLowerCase() === field),
      columnIndex = columnFields.findIndex((name) => name.toLowerCase() === field);
    if (rowIndex >= 0) rowItems[rowIndex] = item;
    else if (columnIndex >= 0) columnItems.set(columnIndex, item);
    else return fail("#REF!");
  }
  // Row: items must cover a prefix of the row fields; a shorter prefix reads a subtotal row.
  const specifiedRows = rowItems.filter((item) => item !== undefined).length;
  for (let index = 0; index < specifiedRows; index++) if (rowItems[index] === undefined) return fail("#REF!");
  let rowNumber = -1;
  for (let row = bounds.row1 + 1; row <= bounds.row2 && rowNumber < 0; row++) {
    const labels = Array.from({ length: Math.max(1, rowFields.length) }, (unused, index) => cellAt(row, bounds.col1 + index));
    if (!rowFields.length || specifiedRows === 0) {
      if (/^(grand total|total)$/i.test(String(labels[0] ?? ""))) rowNumber = row;
      continue;
    }
    const prefixMatches = rowItems.slice(0, specifiedRows).every((item, index) => label(labels[index]) === item);
    if (!prefixMatches) continue;
    if (specifiedRows === rowFields.length) {
      if (String(labels[specifiedRows - 1] ?? "") !== "" && !/subtotal/i.test(String(labels[specifiedRows] ?? ""))) rowNumber = row;
    } else if (/^subtotal$/i.test(String(labels[specifiedRows] ?? ""))) rowNumber = row;
  }
  if (rowNumber < 0) return fail("#REF!");
  // Column: header text is "<items> / <measure>".
  let wantedPrefix = "";
  if (columnFields.length) {
    if (columnItems.size === 0) wantedPrefix = "grand total";
    else if (columnItems.size === columnFields.length)
      wantedPrefix = columnFields.map((unused, index) => columnItems.get(index)).join(" / ");
    else return fail("#REF!");
  }
  for (let col = firstValueColumn; col <= bounds.col2; col++) {
    const header = String(cellAt(bounds.row1, col) ?? "").toLowerCase(),
      measureMatches = (measure) =>
        measure === dataField ||
        pivot.values?.some((valueSpec) => (valueSpec.name ?? "").toLowerCase() === dataField && (valueSpec.name ?? "").toLowerCase() === measure) ||
        measure.endsWith(` of ${dataField}`) ||
        measure.replace(/\s*\(% of .* total\)$/, "") === dataField;
    let measure = header;
    if (columnFields.length) {
      if (!header.startsWith(`${wantedPrefix} / `)) continue;
      measure = header.slice(wantedPrefix.length + 3);
    }
    if (measureMatches(measure)) {
      const value = cellAt(rowNumber, col);
      return isBlank(value) ? fail("#REF!") : value;
    }
  }
  return fail("#REF!");
}

function evaluateInfo(args, ctx) {
  const { fail, text } = makeThrower(ctx);
  if (args.length !== 1) return fail("#VALUE!");
  const type = text(ctx.retrieve(args[0])).toLowerCase();
  switch (type) {
    case "numfile": return ctx.workbook?.sheets?.length ?? 1;
    case "recalc": return ctx.workbook?.calculation?.mode === "manual" ? "Manual" : "Automatic";
    case "release": return "16.0";
    case "system": return "pcdos";
    // directory, memavail, memused, origin, osversion, totmem and any other
    // value describe the host machine or the Excel window, which this
    // workbook engine does not have.
    default: return ctx.issue("#N/A");
  }
}

function evaluatePhonetic(args, ctx) {
  const { fail } = makeThrower(ctx);
  if (args.length !== 1) return fail("#VALUE!");
  const value = ctx.retrieve(args[0]);
  if (ctx.isIssue(value)) return value;
  const cells = flattenNestedValues(value);
  for (const cell of cells) if (ctx.isIssue(cell)) return cell;
  return cells.filter((cell) => !isBlank(cell)).map((cell) => coerceValueToText(cell)).join("");
}

/* ------------------------------------------------------------------ */
/* Dispatch                                                            */
/* ------------------------------------------------------------------ */

function evaluateAdvancedFunction(name, args, ctx) {
  const helpers = makeThrower(ctx);
  try {
    if (regexFunctionNames.includes(name)) return evaluateRegexFunction(name, args, ctx);
    if (forecastFunctionNames.includes(name)) return evaluateForecast(name, args, ctx);
    if (bondFunctionNames.includes(name)) return evaluateBondFunction(name, args, ctx);
    switch (name) {
      case "PERCENTOF": {
        if (args.length !== 2) return helpers.fail("#VALUE!");
        const subset = ctx.retrieve(args[0]),
          all = ctx.retrieve(args[1]);
        for (const value of [...flattenNestedValues(subset), ...flattenNestedValues(all)])
          if (ctx.isIssue(value)) return value;
        const ratio = percentOfValues(subset, all);
        return Number.isNaN(ratio) ? ctx.issue("#DIV/0!") : ratio;
      }
      case "TRIMRANGE": return evaluateTrimRange(args, ctx);
      case "GETPIVOTDATA": return evaluatePivotData(args, ctx);
      case "INFO": return evaluateInfo(args, ctx);
      case "PHONETIC": return evaluatePhonetic(args, ctx);
      // GROUPBY and PIVOTBY need a LAMBDA or function name; they are handled by
      // evaluateClosureAwareFunction. Reaching here means the call was not
      // routed through the reusable-formula evaluator.
      case "GROUPBY":
      case "PIVOTBY": return ctx.issue("#CALC!");
      default: return helpers.fail("#NAME?");
    }
  } catch (error) {
    if (ctx.isIssue(error)) return error;
    throw error;
  }
}

/**
 * Wraps `engine._callFunction` so the functions in this module are answered
 * first. `host` supplies { workbook, issue, isIssue, clock, readCell,
 * resolveRef }.
 */
function installAdvancedFunctions(engine, host) {
  const original = engine._callFunction.bind(engine);
  engine._callFunction = (functionName, args) => {
    const name = functionName.replace(/^_xlfn\./i, "").replace(/^_xlws\./i, "").toUpperCase();
    if (!advancedFunctionNameSet.has(name)) return original(functionName, args);
    return evaluateAdvancedFunction(name, args, {
      ...host,
      retrieve: (reference) => (reference == null ? undefined : engine.retrieveRef(reference)),
      resolveRef: (reference) => host.resolveRef?.(reference, engine),
    });
  };
  return engine;
}

const advancedFunctionTestHooks = {
  translatePcre,
  detectSeasonality,
  fitSmoothing,
  prepareSeries,
  normalInverse,
  dateHelpers,
  oddFirstPriceValue,
  oddLastPriceValue,
};

export {
  advancedFunctionNames,
  advancedMatrixFunctionNames,
  advancedFunctionSignatures,
  advancedFunctionDescriptions,
  closureAwareFunctionNames,
  evaluateAdvancedFunction,
  evaluateClosureAwareFunction,
  installAdvancedFunctions,
  advancedFunctionTestHooks,
};
