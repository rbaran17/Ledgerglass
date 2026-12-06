// Additional worksheet functions: legacy statistics names, information and
// text helpers, dynamic-array helpers, simple statistics, engineering and
// financial (security, depreciation and coupon) functions.
//
// This module only depends on the date helpers (01) and text helpers (02). The
// engine (03-workbook-model/05) calls `evaluateAdditionalFunction` for every
// function in `additionalFunctionNames`; the LAMBDA helpers (MAP, REDUCE, ...)
// are evaluated by the reusable-formula evaluator (03-workbook-model/03) with
// `evaluateLambdaHelper`, because they need to call LAMBDA closures.

import {
  dateToSerial,
  daysInExcelMonth,
  dateSystemMaxSerial,
  evaluateDateFunction,
  parseDateText,
  serialToDateParts,
} from "./01-schemas-date-functions-and-validation.js";
import {
  broadcastOverArrays,
  coerceValueToText,
  fileImportLimits,
} from "./02-text-and-financial-functions.js";

const notAdditionalFunction = Symbol("not-additional-function");

/* ------------------------------------------------------------------ */
/* Names, signatures and descriptions                                  */
/* ------------------------------------------------------------------ */

// Legacy statistics functions that are exact aliases of a modern function.
// `to` is the modern name, `arity` the legacy argument-count range, and
// `extra` appends fixed arguments (for legacy functions that only offer one
// form of the modern function).
const legacyAliases = {
  BETADIST: { to: "BETA.DIST", arity: [3, 5], family: "distribution" },
  BETAINV: { to: "BETA.INV", arity: [3, 5], family: "distribution" },
  BINOMDIST: { to: "BINOM.DIST", arity: [4, 4], family: "distribution" },
  CHIDIST: { to: "CHISQ.DIST.RT", arity: [2, 2], family: "distribution" },
  CHIINV: { to: "CHISQ.INV.RT", arity: [2, 2], family: "distribution" },
  CHITEST: { to: "CHISQ.TEST", arity: [2, 2], family: "distribution" },
  CONFIDENCE: { to: "CONFIDENCE.NORM", arity: [3, 3], family: "distribution" },
  COVAR: { to: "COVARIANCE.P", arity: [2, 2], family: "statistical" },
  CRITBINOM: { to: "BINOM.INV", arity: [3, 3], family: "distribution" },
  EXPONDIST: { to: "EXPON.DIST", arity: [3, 3], family: "distribution" },
  FDIST: { to: "F.DIST.RT", arity: [3, 3], family: "distribution" },
  FINV: { to: "F.INV.RT", arity: [3, 3], family: "distribution" },
  FTEST: { to: "F.TEST", arity: [2, 2], family: "distribution" },
  GAMMADIST: { to: "GAMMA.DIST", arity: [4, 4], family: "distribution" },
  GAMMAINV: { to: "GAMMA.INV", arity: [3, 3], family: "distribution" },
  HYPGEOMDIST: {
    to: "HYPGEOM.DIST",
    arity: [4, 4],
    extra: [false],
    family: "distribution",
  },
  LENB: { to: "LEN", arity: [1, 1], family: "text" },
  LOGINV: { to: "LOGNORM.INV", arity: [3, 3], family: "distribution" },
  LOGNORMDIST: {
    to: "LOGNORM.DIST",
    arity: [3, 3],
    extra: [true],
    family: "distribution",
  },
  NEGBINOMDIST: {
    to: "NEGBINOM.DIST",
    arity: [3, 3],
    extra: [false],
    family: "distribution",
  },
  NORMDIST: { to: "NORM.DIST", arity: [4, 4], family: "distribution" },
  NORMINV: { to: "NORM.INV", arity: [3, 3], family: "distribution" },
  NORMSDIST: {
    to: "NORM.S.DIST",
    arity: [1, 1],
    extra: [true],
    family: "distribution",
  },
  NORMSINV: { to: "NORM.S.INV", arity: [1, 1], family: "distribution" },
  PERCENTRANK: { to: "PERCENTRANK.INC", arity: [2, 3], family: "statistical" },
  POISSON: { to: "POISSON.DIST", arity: [3, 3], family: "distribution" },
  STDEV: { to: "STDEV.S", arity: [1, 255], family: "distribution" },
  STDEVP: { to: "STDEV.P", arity: [1, 255], family: "distribution" },
  TTEST: { to: "T.TEST", arity: [4, 4], family: "distribution" },
  VAR: { to: "VAR.S", arity: [1, 255], family: "distribution" },
  VARP: { to: "VAR.P", arity: [1, 255], family: "distribution" },
  WEIBULL: { to: "WEIBULL.DIST", arity: [4, 4], family: "distribution" },
  ZTEST: { to: "Z.TEST", arity: [2, 3], family: "distribution" },
  "ERF.PRECISE": { to: "ERF", arity: [1, 1], family: "engineering" },
  "ERFC.PRECISE": { to: "ERFC", arity: [1, 1], family: "engineering" },
};

const lambdaHelperFunctionNames = [
  "MAP",
  "REDUCE",
  "SCAN",
  "BYROW",
  "BYCOL",
  "MAKEARRAY",
];

const functionSpecs = {
  // name: [family, signature, description]
  BETADIST: [
    "distribution",
    "x, alpha, beta, [A], [B]",
    "Legacy cumulative beta distribution (same as BETA.DIST with cumulative TRUE)",
  ],
  BETAINV: [
    "distribution",
    "probability, alpha, beta, [A], [B]",
    "Legacy inverse of the cumulative beta distribution (same as BETA.INV)",
  ],
  BINOMDIST: [
    "distribution",
    "number_s, trials, probability_s, cumulative",
    "Legacy binomial distribution (same as BINOM.DIST)",
  ],
  CHIDIST: [
    "distribution",
    "x, deg_freedom",
    "Legacy right-tailed chi-square probability (same as CHISQ.DIST.RT)",
  ],
  CHIINV: [
    "distribution",
    "probability, deg_freedom",
    "Legacy inverse of the right-tailed chi-square distribution (same as CHISQ.INV.RT)",
  ],
  CHITEST: [
    "distribution",
    "actual_range, expected_range",
    "Legacy chi-square test for independence (same as CHISQ.TEST)",
  ],
  CONFIDENCE: [
    "distribution",
    "alpha, standard_dev, size",
    "Legacy confidence interval half-width for a mean (same as CONFIDENCE.NORM)",
  ],
  COVAR: [
    "statistical",
    "array1, array2",
    "Legacy population covariance (same as COVARIANCE.P)",
  ],
  CRITBINOM: [
    "distribution",
    "trials, probability_s, alpha",
    "Legacy smallest value whose cumulative binomial probability reaches alpha (same as BINOM.INV)",
  ],
  EXPONDIST: [
    "distribution",
    "x, lambda, cumulative",
    "Legacy exponential distribution (same as EXPON.DIST)",
  ],
  FDIST: [
    "distribution",
    "x, deg_freedom1, deg_freedom2",
    "Legacy right-tailed F probability (same as F.DIST.RT)",
  ],
  FINV: [
    "distribution",
    "probability, deg_freedom1, deg_freedom2",
    "Legacy inverse of the right-tailed F distribution (same as F.INV.RT)",
  ],
  FTEST: [
    "distribution",
    "array1, array2",
    "Legacy two-tailed F-test probability (same as F.TEST)",
  ],
  GAMMADIST: [
    "distribution",
    "x, alpha, beta, cumulative",
    "Legacy gamma distribution (same as GAMMA.DIST)",
  ],
  GAMMAINV: [
    "distribution",
    "probability, alpha, beta",
    "Legacy inverse of the gamma distribution (same as GAMMA.INV)",
  ],
  HYPGEOMDIST: [
    "distribution",
    "sample_s, number_sample, population_s, number_pop",
    "Legacy hypergeometric probability mass (HYPGEOM.DIST with cumulative FALSE)",
  ],
  LOGINV: [
    "distribution",
    "probability, mean, standard_dev",
    "Legacy inverse of the lognormal distribution (same as LOGNORM.INV)",
  ],
  LOGNORMDIST: [
    "distribution",
    "x, mean, standard_dev",
    "Legacy cumulative lognormal distribution (LOGNORM.DIST with cumulative TRUE)",
  ],
  NEGBINOMDIST: [
    "distribution",
    "number_f, number_s, probability_s",
    "Legacy negative binomial probability mass (NEGBINOM.DIST with cumulative FALSE)",
  ],
  NORMDIST: [
    "distribution",
    "x, mean, standard_dev, cumulative",
    "Legacy normal distribution (same as NORM.DIST)",
  ],
  NORMINV: [
    "distribution",
    "probability, mean, standard_dev",
    "Legacy inverse of the normal distribution (same as NORM.INV)",
  ],
  NORMSDIST: [
    "distribution",
    "z",
    "Legacy cumulative standard normal distribution (NORM.S.DIST with cumulative TRUE)",
  ],
  NORMSINV: [
    "distribution",
    "probability",
    "Legacy inverse of the standard normal distribution (same as NORM.S.INV)",
  ],
  PERCENTRANK: [
    "statistical",
    "array, x, [significance]",
    "Legacy inclusive percentile rank (same as PERCENTRANK.INC)",
  ],
  "PERCENTRANK.INC": [
    "statistical",
    "array, x, [significance]",
    "Inclusive percentile rank of a value, interpolated and truncated to the requested digits",
  ],
  "PERCENTRANK.EXC": [
    "statistical",
    "array, x, [significance]",
    "Exclusive percentile rank of a value, interpolated and truncated to the requested digits",
  ],
  POISSON: [
    "distribution",
    "x, mean, cumulative",
    "Legacy Poisson distribution (same as POISSON.DIST)",
  ],
  PROB: [
    "statistical",
    "x_range, prob_range, lower_limit, [upper_limit]",
    "Probability that values in a range fall between two limits",
  ],
  STDEV: [
    "distribution",
    "number1, [number2], …",
    "Legacy sample standard deviation (same as STDEV.S)",
  ],
  STDEVP: [
    "distribution",
    "number1, [number2], …",
    "Legacy population standard deviation (same as STDEV.P)",
  ],
  TDIST: [
    "distribution",
    "x, deg_freedom, tails",
    "Legacy Student t probability for one or two tails; x must not be negative",
  ],
  TINV: [
    "distribution",
    "probability, deg_freedom",
    "Legacy two-tailed inverse of the Student t distribution (same as T.INV.2T)",
  ],
  TTEST: [
    "distribution",
    "array1, array2, tails, type",
    "Legacy Student t-test probability (same as T.TEST)",
  ],
  VAR: [
    "distribution",
    "number1, [number2], …",
    "Legacy sample variance (same as VAR.S)",
  ],
  VARP: [
    "distribution",
    "number1, [number2], …",
    "Legacy population variance (same as VAR.P)",
  ],
  WEIBULL: [
    "distribution",
    "x, alpha, beta, cumulative",
    "Legacy Weibull distribution (same as WEIBULL.DIST)",
  ],
  ZTEST: [
    "distribution",
    "array, x, [sigma]",
    "Legacy one-tailed z-test probability (same as Z.TEST)",
  ],
  "ERF.PRECISE": ["engineering", "x", "Error function integrated from 0 to x"],
  "ERFC.PRECISE": [
    "engineering",
    "x",
    "Complementary error function integrated from x to infinity",
  ],
  ISODD: ["information", "number", "TRUE when the truncated number is odd"],
  ISOMITTED: [
    "information",
    "argument",
    "TRUE when a LAMBDA argument was omitted in the call",
  ],
  SHEET: [
    "information",
    "[value]",
    "Position of a sheet in the workbook; the current sheet when omitted",
  ],
  SHEETS: [
    "information",
    "[reference]",
    "Number of sheets in the workbook, or in a reference",
  ],
  CELL: [
    "information",
    "info_type, [reference]",
    "Information about a cell: address, col, row, contents and type are supported",
  ],
  HYPERLINK: [
    "text",
    "link_location, [friendly_name]",
    "Returns the friendly name, or the link text when omitted; nothing is opened",
  ],
  WRAPCOLS: [
    "array",
    "vector, wrap_count, [pad_with]",
    "Wraps a row or column of values into columns of a given height",
  ],
  WRAPROWS: [
    "array",
    "vector, wrap_count, [pad_with]",
    "Wraps a row or column of values into rows of a given width",
  ],
  ARRAYTOTEXT: [
    "text",
    "array, [format]",
    "Converts an array to text; format 0 is concise and 1 is strict",
  ],
  VALUETOTEXT: [
    "text",
    "value, [format]",
    "Converts a value to text; format 0 is concise and 1 is strict",
  ],
  LENB: [
    "text",
    "text",
    "Length of text; counts one byte per character (same as LEN)",
  ],
  RANDARRAY: [
    "array",
    "[rows], [columns], [min], [max], [integer]",
    "Array of random numbers; recalculates with the workbook",
  ],
  MAP: [
    "array",
    "array1, [array2], …, lambda",
    "Applies a LAMBDA to each element of one or more arrays",
  ],
  REDUCE: [
    "array",
    "[initial_value], array, lambda",
    "Reduces an array to one value by applying a LAMBDA accumulator",
  ],
  SCAN: [
    "array",
    "[initial_value], array, lambda",
    "Returns every intermediate accumulator value of a LAMBDA scan",
  ],
  BYROW: [
    "array",
    "array, lambda",
    "Applies a LAMBDA to each row and returns one value per row",
  ],
  BYCOL: [
    "array",
    "array, lambda",
    "Applies a LAMBDA to each column and returns one value per column",
  ],
  MAKEARRAY: [
    "array",
    "rows, cols, lambda",
    "Builds an array by calling a LAMBDA with each row and column index",
  ],
  EFFECT: [
    "financial",
    "nominal_rate, npery",
    "Effective annual interest rate",
  ],
  NOMINAL: ["financial", "effect_rate, npery", "Nominal annual interest rate"],
  CUMIPMT: [
    "financial",
    "rate, nper, pv, start_period, end_period, type",
    "Cumulative interest paid between two periods",
  ],
  CUMPRINC: [
    "financial",
    "rate, nper, pv, start_period, end_period, type",
    "Cumulative principal paid between two periods",
  ],
  FVSCHEDULE: [
    "financial",
    "principal, schedule",
    "Future value of a principal after a series of interest rates",
  ],
  ISPMT: [
    "financial",
    "rate, per, nper, pv",
    "Interest paid during a period of an even-principal loan",
  ],
  PDURATION: [
    "financial",
    "rate, pv, fv",
    "Periods needed for an investment to reach a value",
  ],
  RRI: [
    "financial",
    "nper, pv, fv",
    "Equivalent interest rate for the growth of an investment",
  ],
  DOLLARDE: [
    "financial",
    "fractional_dollar, fraction",
    "Converts a fractional dollar price to a decimal",
  ],
  DOLLARFR: [
    "financial",
    "decimal_dollar, fraction",
    "Converts a decimal dollar price to a fractional price",
  ],
  DISC: [
    "financial",
    "settlement, maturity, pr, redemption, [basis]",
    "Discount rate of a security",
  ],
  INTRATE: [
    "financial",
    "settlement, maturity, investment, redemption, [basis]",
    "Interest rate of a fully invested security",
  ],
  RECEIVED: [
    "financial",
    "settlement, maturity, investment, discount, [basis]",
    "Amount received at maturity of a fully invested security",
  ],
  PRICEDISC: [
    "financial",
    "settlement, maturity, discount, redemption, [basis]",
    "Price per 100 of a discounted security",
  ],
  PRICEMAT: [
    "financial",
    "settlement, maturity, issue, rate, yld, [basis]",
    "Price per 100 of a security that pays interest at maturity",
  ],
  YIELDDISC: [
    "financial",
    "settlement, maturity, pr, redemption, [basis]",
    "Annual yield of a discounted security",
  ],
  YIELDMAT: [
    "financial",
    "settlement, maturity, issue, rate, pr, [basis]",
    "Annual yield of a security that pays interest at maturity",
  ],
  TBILLEQ: [
    "financial",
    "settlement, maturity, discount",
    "Bond-equivalent yield of a Treasury bill",
  ],
  TBILLPRICE: [
    "financial",
    "settlement, maturity, discount",
    "Price per 100 of a Treasury bill",
  ],
  TBILLYIELD: [
    "financial",
    "settlement, maturity, pr",
    "Yield of a Treasury bill",
  ],
  VDB: [
    "financial",
    "cost, salvage, life, start_period, end_period, [factor], [no_switch]",
    "Variable declining-balance depreciation for any period range",
  ],
  DURATION: [
    "financial",
    "settlement, maturity, coupon, yld, frequency, [basis]",
    "Macaulay duration of a security with periodic interest",
  ],
  MDURATION: [
    "financial",
    "settlement, maturity, coupon, yld, frequency, [basis]",
    "Modified duration of a security with periodic interest",
  ],
  COUPDAYBS: [
    "financial",
    "settlement, maturity, frequency, [basis]",
    "Days from the coupon period start to settlement",
  ],
  COUPDAYS: [
    "financial",
    "settlement, maturity, frequency, [basis]",
    "Days in the coupon period that contains settlement",
  ],
  COUPDAYSNC: [
    "financial",
    "settlement, maturity, frequency, [basis]",
    "Days from settlement to the next coupon date",
  ],
  COUPNCD: [
    "financial",
    "settlement, maturity, frequency, [basis]",
    "Next coupon date after settlement",
  ],
  COUPNUM: [
    "financial",
    "settlement, maturity, frequency, [basis]",
    "Number of coupons payable between settlement and maturity",
  ],
  COUPPCD: [
    "financial",
    "settlement, maturity, frequency, [basis]",
    "Previous coupon date before settlement",
  ],
};
const additionalFunctionNames = [
  ...new Set([...Object.keys(legacyAliases), ...Object.keys(functionSpecs)]),
].sort();

// Functions that can return arrays and therefore may spill.
const additionalMatrixFunctionNames = [
  "WRAPCOLS",
  "WRAPROWS",
  "RANDARRAY",
  "MAP",
  "REDUCE",
  "SCAN",
  "BYROW",
  "BYCOL",
  "MAKEARRAY",
];

const additionalFunctionSignatures = Object.fromEntries(
  Object.entries(functionSpecs).map(([name, spec]) => [name, spec[1]]),
);
const additionalFunctionDescriptions = Object.fromEntries(
  Object.entries(functionSpecs).map(([name, spec]) => [name, spec[2]]),
);
const additionalFunctionSpecs = Object.fromEntries(
  Object.entries(functionSpecs).map(([name, spec]) => [
    name,
    { family: spec[0], signature: spec[1] },
  ]),
);

/* ------------------------------------------------------------------ */
/* Shared helpers                                                      */
/* ------------------------------------------------------------------ */

const asGrid = (value) =>
  Array.isArray(value)
    ? value.every(Array.isArray)
      ? value
      : [value]
    : [[value]];

const numericText = /^\s*[+-]?(?:\d+\.?\d*|\.\d+)(?:E[+-]?\d+)?\s*$/i;

function createHelpers(context) {
  const { issue, isIssue, clock } = context;
  const fail = (code = "#VALUE!") => {
    throw issue(code);
  };
  const scalar = (value) => {
    if (isIssue(value)) throw value;
    if (Array.isArray(value)) {
      const grid = asGrid(value);
      if (grid.length === 1 && grid[0].length === 1) return scalar(grid[0][0]);
      return fail("#VALUE!");
    }
    return value;
  };
  const num = (value, fallback) => {
    value = scalar(value);
    if (value === undefined && fallback !== undefined) return fallback;
    if (value == null) return 0;
    if (typeof value === "boolean") return Number(value);
    if (typeof value === "number")
      return Number.isFinite(value) ? value : fail("#NUM!");
    if (typeof value === "string" && numericText.test(value)) {
      const parsed = Number(value);
      return Number.isFinite(parsed) ? parsed : fail("#NUM!");
    }
    return fail("#VALUE!");
  };
  const bool = (value, fallback = false) => {
    value = scalar(value);
    if (value === undefined || value === null) return fallback;
    if (typeof value === "boolean") return value;
    if (typeof value === "number") return value !== 0;
    if (typeof value === "string" && /^(true|false)$/i.test(value))
      return value.toLowerCase() === "true";
    return fail("#VALUE!");
  };
  const date = (value) => {
    value = scalar(value);
    if (value == null || typeof value === "boolean") return fail("#VALUE!");
    let serial;
    if (typeof value === "string" && !numericText.test(value)) {
      serial = parseDateText(value, clock);
      if (serial === undefined) return fail("#VALUE!");
    } else serial = num(value);
    serial = Math.floor(serial);
    return serial < 0 || serial > dateSystemMaxSerial(clock.dateSystem)
      ? fail("#NUM!")
      : serial;
  };
  const basis = (value) => {
    if (value === undefined || value === null) return 0;
    const parsed = Math.trunc(num(value));
    return parsed >= 0 && parsed <= 4 ? parsed : fail("#NUM!");
  };
  const dateContext = { retrieve: (v) => v, issue, isIssue, clock };
  const callDate = (name, args) => {
    const result = evaluateDateFunction(name, args, dateContext);
    if (isIssue(result)) throw result;
    return result;
  };
  const yearFraction = (start, end, dayBasis) =>
    callDate("YEARFRAC", [start, end, dayBasis]);
  const days360 = (start, end, european) =>
    callDate("DAYS360", [start, end, european]);
  const addMonths = (anchorSerial, monthOffset) => {
    const parts = serialToDateParts(anchorSerial, clock.dateSystem),
      totalMonths = parts.year * 12 + parts.month - 1 + monthOffset,
      year = Math.floor(totalMonths / 12),
      month = (((totalMonths % 12) + 12) % 12) + 1;
    if (year < (clock.dateSystem === "1904" ? 1904 : 1900) || year > 9999)
      return fail("#NUM!");
    return dateToSerial(
      year,
      month,
      parts.day === daysInExcelMonth(parts.year, parts.month)
        ? daysInExcelMonth(year, month)
        : Math.min(parts.day, daysInExcelMonth(year, month)),
      clock.dateSystem,
    );
  };
  return {
    fail,
    scalar,
    num,
    bool,
    date,
    basis,
    yearFraction,
    days360,
    addMonths,
    issue,
    isIssue,
    clock,
  };
}

// Applies `implementation` to scalar arguments, broadcasting over arrays.
function lifted(h, retrievedArgs, implementation) {
  const run = (values) => {
    try {
      return implementation(values);
    } catch (error) {
      if (h.isIssue(error)) return error;
      throw error;
    }
  };
  for (const value of retrievedArgs) if (h.isIssue(value)) return value;
  return broadcastOverArrays(retrievedArgs, run, h.issue);
}

function numbersFrom(h, value, { requireNumbers = false } = {}) {
  const numbers = [];
  for (const entry of asGrid(value).flat()) {
    if (h.isIssue(entry)) throw entry;
    if (typeof entry === "number") numbers.push(entry);
    else if (requireNumbers && entry != null && entry !== "") h.fail("#VALUE!");
  }
  return numbers;
}

/* ------------------------------------------------------------------ */
/* Coupon schedule                                                     */
/* ------------------------------------------------------------------ */

function frequencyOf(h, value) {
  const frequency = Math.trunc(h.num(value));
  return [1, 2, 4].includes(frequency) ? frequency : h.fail("#NUM!");
}

function couponSchedule(h, settlement, maturity, frequency) {
  if (settlement >= maturity) h.fail("#NUM!");
  const months = 12 / frequency,
    anchor = h.addMonths,
    previous = (k) => anchor(maturity, -k * months);
  const settleParts = serialToDateParts(settlement, h.clock.dateSystem),
    maturityParts = serialToDateParts(maturity, h.clock.dateSystem);
  const monthSpan =
    (maturityParts.year - settleParts.year) * 12 +
    maturityParts.month -
    settleParts.month;
  let k = Math.max(1, Math.floor(monthSpan / months) - 1);
  while (previous(k) > settlement) k++;
  while (k > 1 && previous(k - 1) <= settlement) k--;
  return {
    pcd: previous(k),
    ncd: k === 1 ? maturity : previous(k - 1),
    num: k,
  };
}

function couponDays(h, settlement, maturity, frequency, basis) {
  const schedule = couponSchedule(h, settlement, maturity, frequency);
  const { pcd, ncd } = schedule;
  const daysBS =
    basis === 0 || basis === 4
      ? h.days360(pcd, settlement, basis === 4)
      : settlement - pcd;
  const daysPeriod =
    basis === 1 ? ncd - pcd : (basis === 3 ? 365 : 360) / frequency;
  const daysNC =
    basis === 0 || basis === 4 ? daysPeriod - daysBS : ncd - settlement;
  return { ...schedule, daysBS, daysPeriod, daysNC };
}

/* ------------------------------------------------------------------ */
/* Handlers                                                            */
/* ------------------------------------------------------------------ */

function percentRank(h, args, retrieve, exclusive) {
  if (args.length < 2 || args.length > 3) h.fail("#VALUE!");
  const arrayValue = retrieve(args[0]);
  if (h.isIssue(arrayValue)) return arrayValue;
  const xValue = retrieve(args[1]),
    significanceValue = args.length > 2 ? retrieve(args[2]) : undefined;
  const sorted = numbersFrom(h, arrayValue).sort((a, b) => a - b);
  const x = h.num(xValue);
  const significance =
    significanceValue === undefined ? 3 : Math.trunc(h.num(significanceValue));
  if (significance < 1) h.fail("#NUM!");
  const count = sorted.length;
  if (!count) h.fail("#NUM!");
  if (x < sorted[0] || x > sorted[count - 1]) h.fail("#N/A");
  let rank;
  if (count === 1) rank = exclusive ? 0.5 : 1;
  else {
    // First index at or above x.
    let upper = 0;
    while (sorted[upper] < x) upper++;
    const firstIndexOf = (value) => sorted.indexOf(value);
    const offset = exclusive ? 1 : 0,
      denominator = exclusive ? count + 1 : count - 1;
    if (sorted[upper] === x) rank = (firstIndexOf(x) + offset) / denominator;
    else {
      const lowerValue = sorted[upper - 1],
        fraction = (x - lowerValue) / (sorted[upper] - lowerValue);
      rank = (firstIndexOf(lowerValue) + offset + fraction) / denominator;
    }
  }
  const scale = 10 ** Math.min(significance, 15);
  return Math.floor(rank * scale + 1e-9) / scale;
}

function probability(h, args, retrieve) {
  if (args.length < 3 || args.length > 4) h.fail("#VALUE!");
  const xValues = retrieve(args[0]),
    probabilities = retrieve(args[1]);
  if (h.isIssue(xValues)) return xValues;
  if (h.isIssue(probabilities)) return probabilities;
  const lower = h.num(retrieve(args[2])),
    upper =
      args.length > 3 && args[3] != null ? h.num(retrieve(args[3])) : lower;
  const xs = asGrid(xValues).flat(),
    ps = asGrid(probabilities).flat();
  if (xs.length !== ps.length) h.fail("#N/A");
  let total = 0,
    selected = 0;
  xs.forEach((xEntry, index) => {
    if (h.isIssue(xEntry)) throw xEntry;
    if (h.isIssue(ps[index])) throw ps[index];
    if (typeof xEntry !== "number" || typeof ps[index] !== "number")
      h.fail("#VALUE!");
    const p = ps[index];
    if (p <= 0 || p > 1) h.fail("#NUM!");
    total += p;
    if (xEntry >= lower && xEntry <= upper) selected += p;
  });
  if (Math.abs(total - 1) > 1e-9) h.fail("#NUM!");
  return args.length > 3 && args[3] != null && lower > upper ? 0 : selected;
}

function cumulativeLoan(h, v, wantInterest) {
  const rate = h.num(v[0]),
    nper = Math.trunc(h.num(v[1])),
    pv = h.num(v[2]),
    start = Math.trunc(h.num(v[3])),
    end = Math.trunc(h.num(v[4])),
    type = h.num(v[5]);
  if (
    rate <= 0 ||
    nper <= 0 ||
    pv <= 0 ||
    start < 1 ||
    end < start ||
    end > nper ||
    (type !== 0 && type !== 1)
  )
    h.fail("#NUM!");
  const growth = (k) => (1 + rate) ** k,
    paymentEnd = (pv * rate) / (1 - growth(-nper)),
    payment = type === 1 ? paymentEnd / (1 + rate) : paymentEnd,
    balance = (k) => pv * growth(k) - (paymentEnd * (growth(k) - 1)) / rate;
  let total = 0;
  for (let period = start; period <= end; period++) {
    let interest = rate * balance(period - 1);
    if (type === 1) interest = period === 1 ? 0 : interest / (1 + rate);
    total += wantInterest ? -interest : -(payment - interest);
  }
  return total;
}

// Variable declining balance. Periods may be fractional.
function variableDecliningBalance(h, v) {
  const cost = h.num(v[0]),
    salvage = h.num(v[1]),
    life = h.num(v[2]),
    start = h.num(v[3]),
    end = h.num(v[4]),
    factor = v[5] === undefined || v[5] === null ? 2 : h.num(v[5]),
    noSwitch = h.bool(v[6], false);
  if (
    cost < 0 ||
    salvage < 0 ||
    life <= 0 ||
    start < 0 ||
    end < start ||
    end > life ||
    factor <= 0
  )
    h.fail("#NUM!");
  const lastPeriod = Math.ceil(end);
  if (lastPeriod > 1e5) h.fail("#LIMIT!");
  let book = cost,
    useStraightLine = false,
    total = 0,
    straightLineAmount = 0;
  for (let period = 1; period <= lastPeriod; period++) {
    const remainingLife = life - (period - 1);
    let depreciation;
    if (useStraightLine) depreciation = straightLineAmount;
    else {
      const declining = Math.max(
        0,
        Math.min((book * factor) / life, book - salvage),
      );
      const straight =
        remainingLife >= 1
          ? Math.max(0, (book - salvage) / remainingLife)
          : Math.max(0, book - salvage);
      if (!noSwitch && straight > declining) {
        useStraightLine = true;
        straightLineAmount = straight;
        depreciation = straight;
      } else depreciation = declining;
    }
    if (period - 1 < end && period > start) {
      const overlap = Math.min(period, end) - Math.max(period - 1, start);
      total += depreciation * overlap;
    }
    book -= depreciation;
  }
  return total;
}

function duration(h, v, modified) {
  const settlement = h.date(v[0]),
    maturity = h.date(v[1]),
    coupon = h.num(v[2]),
    yld = h.num(v[3]),
    frequency = frequencyOf(h, v[4]),
    basis = h.basis(v[5]);
  if (coupon < 0 || yld < 0 || settlement >= maturity) h.fail("#NUM!");
  const info = couponDays(h, settlement, maturity, frequency, basis);
  if (info.num > 10000) h.fail("#LIMIT!");
  const fraction = info.daysNC / info.daysPeriod,
    periodYield = 1 + yld / frequency,
    couponPayment = (100 * coupon) / frequency;
  let weighted = 0,
    present = 0;
  for (let k = 1; k <= info.num; k++) {
    const time = k - 1 + fraction,
      flow = couponPayment + (k === info.num ? 100 : 0),
      discounted = flow / periodYield ** time;
    weighted += time * discounted;
    present += discounted;
  }
  const macaulay = weighted / present / frequency;
  return modified ? macaulay / periodYield : macaulay;
}

function cellInfo(h, args, retrieve, context) {
  if (args.length < 1 || args.length > 2) h.fail("#VALUE!");
  const infoType = h.scalar(retrieve(args[0]));
  if (typeof infoType !== "string") h.fail("#VALUE!");
  const kind = infoType.toLowerCase();
  if (!["address", "col", "row", "contents", "type"].includes(kind))
    h.fail("#VALUE!");
  const position = context.position;
  let row, col, sheetName;
  if (args.length < 2 || args[1] == null) {
    if (!position) h.fail("#VALUE!");
    ({ row, col } = position);
    sheetName = position.sheet;
  } else {
    const reference = args[1]?.ref;
    if (!reference) h.fail("#VALUE!");
    ({ row, col } = reference.from ?? reference);
    sheetName = reference.sheet ?? position?.sheet;
  }
  if (!Number.isInteger(row) || !Number.isInteger(col)) h.fail("#VALUE!");
  if (kind === "row") return row;
  if (kind === "col") return col;
  if (kind === "address") {
    let letters = "";
    for (let n = col; n > 0; n = Math.floor((n - 1) / 26))
      letters = String.fromCharCode(65 + ((n - 1) % 26)) + letters;
    const address = `$${letters}$${row}`;
    return sheetName && position && sheetName !== position.sheet
      ? `${/^[A-Za-z_][A-Za-z0-9_.]*$/.test(sheetName) ? sheetName : `'${sheetName.replace(/'/g, "''")}'`}!${address}`
      : address;
  }
  // Without a reference Excel reports on the last changed cell, which has no
  // meaning during recalculation.
  if (args.length < 2 || args[1] == null) h.fail("#VALUE!");
  const raw = retrieve(args[1]);
  if (h.isIssue(raw)) return raw;
  const cellValue = Array.isArray(raw) ? asGrid(raw)[0][0] : raw;
  if (kind === "contents") return cellValue ?? 0;
  return cellValue == null ? "b" : typeof cellValue === "string" ? "l" : "v";
}

function sheetInfo(h, name, args, retrieve, context) {
  const names = context.sheetNames ?? [],
    current = context.position?.sheet;
  if (args.length > 1) h.fail("#VALUE!");
  if (name === "SHEETS") {
    if (args.length && args[0] != null) {
      if (!args[0]?.ref) h.fail("#VALUE!");
      return 1;
    }
    return names.length;
  }
  if (!args.length || args[0] == null) {
    const index = names.indexOf(current);
    return index < 0 ? h.fail("#N/A") : index + 1;
  }
  if (args[0]?.ref) {
    const sheet = args[0].ref.sheet ?? current,
      index = names.findIndex(
        (candidate) => candidate.toLowerCase() === String(sheet).toLowerCase(),
      );
    return index < 0 ? h.fail("#REF!") : index + 1;
  }
  const value = retrieve(args[0]);
  if (h.isIssue(value)) return value;
  if (typeof value !== "string") h.fail("#VALUE!");
  const index = names.findIndex(
    (candidate) => candidate.toLowerCase() === value.trim().toLowerCase(),
  );
  return index < 0 ? h.fail("#N/A") : index + 1;
}

function wrapVector(h, args, retrieve, byRows) {
  if (args.length < 2 || args.length > 3) h.fail("#VALUE!");
  const vector = retrieve(args[0]);
  if (h.isIssue(vector)) return vector;
  const wrapValue = h.scalar(retrieve(args[1]));
  const wrapCount = Math.trunc(h.num(wrapValue));
  if (wrapCount < 1) h.fail("#NUM!");
  const grid = asGrid(vector);
  if (grid.length > 1 && grid[0].length > 1) h.fail("#VALUE!");
  const cells = grid.flat();
  const pad =
    args.length > 2 && args[2] != null
      ? (h.scalar(retrieve(args[2])) ?? 0)
      : h.issue("#N/A");
  const chunks = Math.ceil(cells.length / wrapCount);
  if (chunks * wrapCount > fileImportLimits.maxSpillCells) h.fail("#LIMIT!");
  const rows = Array.from({ length: chunks }, (_, chunk) =>
    Array.from({ length: wrapCount }, (__, offset) => {
      const index = chunk * wrapCount + offset;
      return index < cells.length ? (cells[index] ?? 0) : pad;
    }),
  );
  return byRows
    ? rows
    : Array.from({ length: wrapCount }, (_, row) =>
        rows.map((chunk) => chunk[row]),
      );
}

function textOfValue(h, value, strict) {
  if (h.isIssue(value)) return value.error ?? String(value);
  if (value == null) return strict ? "" : "";
  if (typeof value === "string")
    return strict ? `"${value.replace(/"/g, '""')}"` : value;
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  return coerceValueToText(value);
}

function arrayToText(h, args, retrieve) {
  if (args.length < 1 || args.length > 2) h.fail("#VALUE!");
  const value = retrieve(args[0]);
  const format =
    args.length > 1 && args[1] != null ? h.num(retrieve(args[1])) : 0;
  if (format !== 0 && format !== 1) h.fail("#VALUE!");
  const strict = format === 1,
    grid = asGrid(value);
  if (!strict)
    return grid
      .flat()
      .map((entry) => textOfValue(h, entry, false))
      .join(", ");
  return `{${grid
    .map((row) => row.map((entry) => textOfValue(h, entry, true)).join(","))
    .join(";")}}`;
}

function valueToText(h, args, retrieve) {
  if (args.length < 1 || args.length > 2) h.fail("#VALUE!");
  const value = retrieve(args[0]);
  const format =
    args.length > 1 && args[1] != null ? h.num(retrieve(args[1])) : 0;
  if (format !== 0 && format !== 1) h.fail("#VALUE!");
  const strict = format === 1;
  return Array.isArray(value)
    ? asGrid(value).map((row) =>
        row.map((entry) => textOfValue(h, entry, strict)),
      )
    : textOfValue(h, value, strict);
}

function randomArray(h, args, retrieve) {
  if (args.length > 5) h.fail("#VALUE!");
  const read = (index, fallback) =>
    args.length > index && args[index] != null
      ? retrieve(args[index])
      : fallback;
  const rows = Math.trunc(h.num(read(0, 1))),
    cols = Math.trunc(h.num(read(1, 1))),
    min = h.num(read(2, 0)),
    max = h.num(read(3, 1)),
    integer = h.bool(read(4, false), false);
  if (rows < 1 || cols < 1 || min > max) h.fail("#VALUE!");
  if (rows * cols > fileImportLimits.maxSpillCells) h.fail("#LIMIT!");
  let low = min,
    high = max;
  if (integer) {
    low = Math.ceil(min);
    high = Math.floor(max);
    if (low > high) h.fail("#VALUE!");
  }
  return Array.from({ length: rows }, () =>
    Array.from({ length: cols }, () =>
      integer
        ? low + Math.floor(Math.random() * (high - low + 1))
        : min + Math.random() * (max - min),
    ),
  );
}

const securityArgumentCounts = {
  DISC: [4, 5],
  INTRATE: [4, 5],
  RECEIVED: [4, 5],
  PRICEDISC: [4, 5],
  YIELDDISC: [4, 5],
  PRICEMAT: [5, 6],
  YIELDMAT: [5, 6],
};

const scalarFinancial = {
  EFFECT: [
    2,
    2,
    (h, v) => {
      const rate = h.num(v[0]),
        periods = Math.trunc(h.num(v[1]));
      if (rate <= 0 || periods < 1) h.fail("#NUM!");
      return (1 + rate / periods) ** periods - 1;
    },
  ],
  NOMINAL: [
    2,
    2,
    (h, v) => {
      const rate = h.num(v[0]),
        periods = Math.trunc(h.num(v[1]));
      if (rate <= 0 || periods < 1) h.fail("#NUM!");
      return periods * ((1 + rate) ** (1 / periods) - 1);
    },
  ],
  CUMIPMT: [6, 6, (h, v) => cumulativeLoan(h, v, true)],
  CUMPRINC: [6, 6, (h, v) => cumulativeLoan(h, v, false)],
  ISPMT: [
    4,
    4,
    (h, v) => {
      const rate = h.num(v[0]),
        period = h.num(v[1]),
        nper = h.num(v[2]),
        pv = h.num(v[3]);
      if (nper === 0) h.fail("#DIV/0!");
      return pv * rate * (period / nper - 1);
    },
  ],
  PDURATION: [
    3,
    3,
    (h, v) => {
      const rate = h.num(v[0]),
        pv = h.num(v[1]),
        fv = h.num(v[2]);
      if (rate <= 0 || pv <= 0 || fv <= 0) h.fail("#NUM!");
      return (Math.log(fv) - Math.log(pv)) / Math.log1p(rate);
    },
  ],
  RRI: [
    3,
    3,
    (h, v) => {
      const nper = h.num(v[0]),
        pv = h.num(v[1]),
        fv = h.num(v[2]);
      if (nper <= 0) h.fail("#NUM!");
      if (pv === 0) h.fail("#DIV/0!");
      const ratio = fv / pv;
      if (ratio < 0) h.fail("#NUM!");
      return ratio ** (1 / nper) - 1;
    },
  ],
  DOLLARDE: [
    2,
    2,
    (h, v) => {
      const price = h.num(v[0]),
        fraction = Math.trunc(h.num(v[1]));
      if (fraction < 0) h.fail("#NUM!");
      if (fraction === 0) h.fail("#DIV/0!");
      const whole = Math.trunc(price),
        digits = Math.ceil(Math.log10(fraction)),
        fractional = Math.round((price - whole) * 1e12) / 1e12;
      return whole + (fractional * 10 ** digits) / fraction;
    },
  ],
  DOLLARFR: [
    2,
    2,
    (h, v) => {
      const price = h.num(v[0]),
        fraction = Math.trunc(h.num(v[1]));
      if (fraction < 0) h.fail("#NUM!");
      if (fraction === 0) h.fail("#DIV/0!");
      const whole = Math.trunc(price),
        digits = Math.ceil(Math.log10(fraction));
      return whole + ((price - whole) * fraction) / 10 ** digits;
    },
  ],
  DISC: [
    4,
    5,
    (h, v) => {
      const settlement = h.date(v[0]),
        maturity = h.date(v[1]),
        price = h.num(v[2]),
        redemption = h.num(v[3]),
        basis = h.basis(v[4]);
      if (settlement >= maturity || price <= 0 || redemption <= 0)
        h.fail("#NUM!");
      return (
        (redemption - price) /
        redemption /
        h.yearFraction(settlement, maturity, basis)
      );
    },
  ],
  INTRATE: [
    4,
    5,
    (h, v) => {
      const settlement = h.date(v[0]),
        maturity = h.date(v[1]),
        investment = h.num(v[2]),
        redemption = h.num(v[3]),
        basis = h.basis(v[4]);
      if (settlement >= maturity || investment <= 0 || redemption <= 0)
        h.fail("#NUM!");
      return (
        (redemption - investment) /
        investment /
        h.yearFraction(settlement, maturity, basis)
      );
    },
  ],
  RECEIVED: [
    4,
    5,
    (h, v) => {
      const settlement = h.date(v[0]),
        maturity = h.date(v[1]),
        investment = h.num(v[2]),
        discount = h.num(v[3]),
        basis = h.basis(v[4]);
      if (settlement >= maturity || investment <= 0 || discount <= 0)
        h.fail("#NUM!");
      const denominator =
        1 - discount * h.yearFraction(settlement, maturity, basis);
      return denominator <= 0 ? h.fail("#NUM!") : investment / denominator;
    },
  ],
  PRICEDISC: [
    4,
    5,
    (h, v) => {
      const settlement = h.date(v[0]),
        maturity = h.date(v[1]),
        discount = h.num(v[2]),
        redemption = h.num(v[3]),
        basis = h.basis(v[4]);
      if (settlement >= maturity || discount <= 0 || redemption <= 0)
        h.fail("#NUM!");
      return (
        redemption -
        discount * redemption * h.yearFraction(settlement, maturity, basis)
      );
    },
  ],
  PRICEMAT: [
    5,
    6,
    (h, v) => {
      const settlement = h.date(v[0]),
        maturity = h.date(v[1]),
        issue = h.date(v[2]),
        rate = h.num(v[3]),
        yld = h.num(v[4]),
        basis = h.basis(v[5]);
      if (settlement >= maturity || rate < 0 || yld < 0) h.fail("#NUM!");
      const issueToMaturity = h.yearFraction(issue, maturity, basis),
        settleToMaturity = h.yearFraction(settlement, maturity, basis),
        issueToSettle = h.yearFraction(issue, settlement, basis);
      return (
        (100 + issueToMaturity * rate * 100) / (1 + settleToMaturity * yld) -
        issueToSettle * rate * 100
      );
    },
  ],
  YIELDDISC: [
    4,
    5,
    (h, v) => {
      const settlement = h.date(v[0]),
        maturity = h.date(v[1]),
        price = h.num(v[2]),
        redemption = h.num(v[3]),
        basis = h.basis(v[4]);
      if (settlement >= maturity || price <= 0 || redemption <= 0)
        h.fail("#NUM!");
      return (
        (redemption - price) /
        price /
        h.yearFraction(settlement, maturity, basis)
      );
    },
  ],
  YIELDMAT: [
    5,
    6,
    (h, v) => {
      const settlement = h.date(v[0]),
        maturity = h.date(v[1]),
        issue = h.date(v[2]),
        rate = h.num(v[3]),
        price = h.num(v[4]),
        basis = h.basis(v[5]);
      if (settlement >= maturity || rate < 0 || price <= 0) h.fail("#NUM!");
      const issueToMaturity = h.yearFraction(issue, maturity, basis),
        issueToSettle = h.yearFraction(issue, settlement, basis),
        settleToMaturity = h.yearFraction(settlement, maturity, basis),
        invested = price / 100 + issueToSettle * rate;
      return (
        (1 + issueToMaturity * rate - invested) / invested / settleToMaturity
      );
    },
  ],
  TBILLEQ: [
    3,
    3,
    (h, v) => {
      const settlement = h.date(v[0]),
        maturity = h.date(v[1]),
        discount = h.num(v[2]),
        days = maturity - settlement;
      if (settlement >= maturity || days > 365 || discount <= 0)
        h.fail("#NUM!");
      return (365 * discount) / (360 - discount * days);
    },
  ],
  TBILLPRICE: [
    3,
    3,
    (h, v) => {
      const settlement = h.date(v[0]),
        maturity = h.date(v[1]),
        discount = h.num(v[2]),
        days = maturity - settlement;
      if (settlement >= maturity || days > 365 || discount <= 0)
        h.fail("#NUM!");
      const price = 100 * (1 - (discount * days) / 360);
      return price <= 0 ? h.fail("#NUM!") : price;
    },
  ],
  TBILLYIELD: [
    3,
    3,
    (h, v) => {
      const settlement = h.date(v[0]),
        maturity = h.date(v[1]),
        price = h.num(v[2]),
        days = maturity - settlement;
      if (settlement >= maturity || days > 365 || price <= 0) h.fail("#NUM!");
      return ((100 - price) / price) * (360 / days);
    },
  ],
  VDB: [5, 7, variableDecliningBalance],
  DURATION: [5, 6, (h, v) => duration(h, v, false)],
  MDURATION: [5, 6, (h, v) => duration(h, v, true)],
  COUPDAYBS: [3, 4, (h, v) => couponResult(h, v, "daysBS")],
  COUPDAYS: [3, 4, (h, v) => couponResult(h, v, "daysPeriod")],
  COUPDAYSNC: [3, 4, (h, v) => couponResult(h, v, "daysNC")],
  COUPNCD: [3, 4, (h, v) => couponResult(h, v, "ncd")],
  COUPNUM: [3, 4, (h, v) => couponResult(h, v, "num")],
  COUPPCD: [3, 4, (h, v) => couponResult(h, v, "pcd")],
};

function couponResult(h, v, field) {
  const settlement = h.date(v[0]),
    maturity = h.date(v[1]),
    frequency = frequencyOf(h, v[2]),
    basis = h.basis(v[3]);
  return couponDays(h, settlement, maturity, frequency, basis)[field];
}

/* ------------------------------------------------------------------ */
/* Entry point                                                         */
/* ------------------------------------------------------------------ */

function evaluateAdditionalFunction(functionName, args, context) {
  if (!additionalFunctionNames.includes(functionName))
    return notAdditionalFunction;
  const h = createHelpers(context),
    { retrieve } = context;
  try {
    const alias = legacyAliases[functionName];
    if (alias) {
      if (args.length < alias.arity[0] || args.length > alias.arity[1])
        return h.issue("#VALUE!");
      const forwarded = [...args];
      if (functionName === "BETADIST" || functionName === "BETAINV") {
        // BETA.DIST takes `cumulative` before A and B; A and B default to 0 and 1.
        const bounds = [forwarded[3] ?? 0, forwarded[4] ?? 1];
        forwarded.length = 3;
        if (functionName === "BETADIST") forwarded.push(true);
        forwarded.push(...bounds);
      } else if (alias.extra) forwarded.push(...alias.extra);
      return context.call(alias.to, forwarded);
    }
    switch (functionName) {
      case "TDIST": {
        if (args.length !== 3) return h.issue("#VALUE!");
        const values = args.map(retrieve);
        for (const value of values) if (h.isIssue(value)) return value;
        return lifted(h, values, (v) => {
          const x = h.num(v[0]),
            degrees = Math.trunc(h.num(v[1])),
            tails = Math.trunc(h.num(v[2]));
          if (degrees < 1 || x < 0 || (tails !== 1 && tails !== 2))
            h.fail("#NUM!");
          const result = context.call(tails === 1 ? "T.DIST.RT" : "T.DIST.2T", [
            x,
            degrees,
          ]);
          if (h.isIssue(result)) throw result;
          return result;
        });
      }
      case "TINV": {
        if (args.length !== 2) return h.issue("#VALUE!");
        return context.call("T.INV.2T", [...args]);
      }
      case "PERCENTRANK.INC":
        return percentRank(h, args, retrieve, false);
      case "PERCENTRANK.EXC":
        return percentRank(h, args, retrieve, true);
      case "PROB":
        return probability(h, args, retrieve);
      case "ISODD": {
        if (args.length !== 1) return h.issue("#VALUE!");
        const value = retrieve(args[0]);
        return lifted(h, [value], ([entry]) => {
          entry = h.scalar(entry);
          if (
            typeof entry === "boolean" ||
            (typeof entry === "string" && !numericText.test(entry))
          )
            h.fail("#VALUE!");
          const number = Math.trunc(h.num(entry));
          return Math.abs(number) % 2 === 1;
        });
      }
      case "ISOMITTED":
        // Outside a LAMBDA body there is no argument to test.
        return h.issue("#VALUE!");
      case "SHEET":
      case "SHEETS":
        return sheetInfo(h, functionName, args, retrieve, context);
      case "CELL":
        return cellInfo(h, args, retrieve, context);
      case "HYPERLINK": {
        if (args.length < 1 || args.length > 2) return h.issue("#VALUE!");
        const link = retrieve(args[0]);
        if (h.isIssue(link)) return link;
        if (args.length < 2 || args[1] == null) return h.scalar(link) ?? 0;
        const friendly = retrieve(args[1]);
        return h.isIssue(friendly) ? friendly : (h.scalar(friendly) ?? 0);
      }
      case "WRAPROWS":
        return wrapVector(h, args, retrieve, true);
      case "WRAPCOLS":
        return wrapVector(h, args, retrieve, false);
      case "ARRAYTOTEXT":
        return arrayToText(h, args, retrieve);
      case "VALUETOTEXT":
        return valueToText(h, args, retrieve);
      case "RANDARRAY":
        return randomArray(h, args, retrieve);
      case "FVSCHEDULE": {
        if (args.length !== 2) return h.issue("#VALUE!");
        const principal = h.num(retrieve(args[0])),
          schedule = retrieve(args[1]);
        if (h.isIssue(schedule)) return schedule;
        let result = principal;
        for (const entry of asGrid(schedule).flat()) {
          if (h.isIssue(entry)) return entry;
          result *= 1 + h.num(entry);
        }
        return result;
      }
      default:
        if (lambdaHelperFunctionNames.includes(functionName))
          // A LAMBDA helper reached the plain function path: it was not given
          // a LAMBDA the reusable-formula evaluator could run.
          return h.issue("#VALUE!");
        break;
    }
    const spec = scalarFinancial[functionName];
    if (spec) {
      const [minimum, maximum, implementation] = spec;
      if (args.length < minimum || args.length > maximum)
        return h.issue("#VALUE!");
      const values = args.map(retrieve);
      return lifted(h, values, (v) => implementation(h, v));
    }
    return h.issue("#NAME?");
  } catch (error) {
    if (context.isIssue(error)) return error;
    throw error;
  }
}

/* ------------------------------------------------------------------ */
/* LAMBDA helpers                                                      */
/* ------------------------------------------------------------------ */

// `argumentValues` are already evaluated; the last argument of MAP, BYROW,
// BYCOL, MAKEARRAY, REDUCE and SCAN must be a LAMBDA closure. `invoke(closure,
// values)` calls it. `tools` supplies `issue`, `isIssue` and `isClosure`.
function evaluateLambdaHelper(functionName, argumentValues, invoke, tools) {
  const { issue, isIssue, isClosure } = tools;
  const fail = (code) => {
    throw issue(code);
  };
  const asNumber = (value) => {
    if (isIssue(value)) throw value;
    value = Array.isArray(value) ? asGrid(value)[0][0] : value;
    if (isIssue(value)) throw value;
    if (value == null) return 0;
    if (typeof value === "boolean") return Number(value);
    if (typeof value === "number") return value;
    if (typeof value === "string" && numericText.test(value))
      return Number(value);
    return fail("#VALUE!");
  };
  const scalarResult = (result) => {
    if (isClosure(result)) return fail("#CALC!");
    if (Array.isArray(result)) {
      const grid = asGrid(result);
      if (grid.length !== 1 || grid[0].length !== 1) return fail("#CALC!");
      result = grid[0][0];
      if (isClosure(result)) return fail("#CALC!");
    }
    return result ?? 0;
  };
  const argCount = argumentValues.length;
  const lambda = argumentValues[argCount - 1];
  for (const value of argumentValues.slice(0, -1))
    if (isIssue(value)) return value;
  if (argCount < 2 || !isClosure(lambda)) return fail("#VALUE!");
  const limit = fileImportLimits.maxSpillCells;
  // A blank passed to a LAMBDA as a bare null reads as #NULL! in arithmetic;
  // a one-cell array keeps it blank.
  const box = (value) => (value == null ? [[null]] : value);
  const element = (grid, row, col) => grid[row][col];
  switch (functionName) {
    case "MAP": {
      const grids = argumentValues.slice(0, -1).map(asGrid);
      const rows = grids[0].length,
        cols = grids[0][0].length;
      if (grids.some((g) => g.length !== rows || g[0].length !== cols))
        return fail("#VALUE!");
      if (rows * cols > limit) return fail("#LIMIT!");
      return Array.from({ length: rows }, (_, r) =>
        Array.from({ length: cols }, (__, c) =>
          scalarResult(
            invoke(
              lambda,
              grids.map((g) => box(element(g, r, c))),
            ),
          ),
        ),
      );
    }
    case "REDUCE":
    case "SCAN": {
      if (argCount > 3) return fail("#VALUE!");
      const hasInitial = argCount === 3 && argumentValues[0] !== null;
      const grid = asGrid(argumentValues[argCount - 2]);
      if (hasInitial && isIssue(argumentValues[0])) return argumentValues[0];
      const rows = grid.length,
        cols = grid[0].length;
      if (rows * cols > limit) return fail("#LIMIT!");
      const flat = grid.flat();
      let accumulator,
        startIndex = 0;
      if (hasInitial) accumulator = argumentValues[0] ?? 0;
      else {
        accumulator = flat[0];
        startIndex = 1;
      }
      const trail = hasInitial ? [] : [accumulator];
      for (let index = startIndex; index < flat.length; index++) {
        accumulator = invoke(lambda, [box(accumulator), box(flat[index])]);
        if (isClosure(accumulator)) return fail("#CALC!");
        if (functionName === "SCAN") {
          accumulator = scalarResult(accumulator);
          trail.push(accumulator);
        } else if (Array.isArray(accumulator) && accumulator.length === 1)
          accumulator =
            asGrid(accumulator)[0].length === 1
              ? asGrid(accumulator)[0][0]
              : accumulator;
      }
      if (functionName === "REDUCE") return accumulator ?? 0;
      return Array.from({ length: rows }, (_, r) =>
        Array.from({ length: cols }, (__, c) => trail[r * cols + c] ?? 0),
      );
    }
    case "BYROW":
    case "BYCOL": {
      if (argCount !== 2) return fail("#VALUE!");
      const grid = asGrid(argumentValues[0]);
      if (functionName === "BYROW") {
        const out = grid.map((row) => [
          scalarResult(
            invoke(lambda, [row.length === 1 ? box(row[0]) : [row]]),
          ),
        ]);
        return out;
      }
      const cols = grid[0].length;
      return [
        Array.from({ length: cols }, (_, c) => {
          const column = grid.map((row) => [row[c]]);
          return scalarResult(
            invoke(lambda, [column.length === 1 ? box(column[0][0]) : column]),
          );
        }),
      ];
    }
    case "MAKEARRAY": {
      if (argCount !== 3) return fail("#VALUE!");
      const rows = Math.trunc(asNumber(argumentValues[0])),
        cols = Math.trunc(asNumber(argumentValues[1]));
      if (rows < 1 || cols < 1) return fail("#VALUE!");
      if (rows * cols > limit) return fail("#LIMIT!");
      return Array.from({ length: rows }, (_, r) =>
        Array.from({ length: cols }, (__, c) =>
          scalarResult(invoke(lambda, [r + 1, c + 1])),
        ),
      );
    }
    default:
      return fail("#NAME?");
  }
}

export {
  notAdditionalFunction,
  additionalFunctionNames,
  additionalMatrixFunctionNames,
  additionalFunctionSignatures,
  additionalFunctionDescriptions,
  additionalFunctionSpecs,
  lambdaHelperFunctionNames,
  evaluateAdditionalFunction,
  evaluateLambdaHelper,
};
