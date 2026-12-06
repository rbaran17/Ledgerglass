/*
 * Future-function names in XLSX formulas.
 *
 * Excel stores a function added after Excel 2007 under a prefix (`_xlfn.XLOOKUP(...)`, and for
 * FILTER and SORT `_xlfn._xlws.FILTER(...)`), and the names a LET or LAMBDA binds under `_xlpm.`.
 * Without the prefix Excel shows #NAME? until the cell is re-entered. This module holds the table
 * of which function takes which prefix and the two rewrites: `toFutureFunctionFormulaText` for
 * export and `fromFutureFunctionFormulaText` for import. The export and the import worker both
 * use it.
 *
 * The table classifies every name in `builtinFunctionNames` (a test fails when the engine gains a
 * function that is in none of the three groups). The groups were established from:
 *   - XlsxWriter's list of future functions, which that project checks against Excel output;
 *   - what LibreOffice 24.2 writes when it saves each name to XLSX;
 *   - Microsoft's naming for the newest functions (GROUPBY, PIVOTBY, PERCENTOF, TRIMRANGE and the
 *     REGEX functions), which neither tool knows yet and which follow the same `_xlfn.` rule.
 * Nothing here could be checked against Excel itself.
 * Names classified with less certainty: BAHTTEXT, DBCS, PHONETIC, ISO.CEILING and the eight
 * IM... trigonometry functions (IMCOSH, IMCOT, IMCSC, IMCSCH, IMSEC, IMSECH, IMSINH, IMTAN).
 */

/** Stored as `_xlfn._xlws.NAME`. */
const xlwsFunctions = ["FILTER", "SORT"];

/** Stored as `_xlfn.NAME`. */
const xlfnFunctions = [
  "ACOT",
  "ACOTH",
  "AGGREGATE",
  "ARABIC",
  "ARRAYTOTEXT",
  "BAHTTEXT",
  "BASE",
  "BETA.DIST",
  "BETA.INV",
  "BINOM.DIST",
  "BINOM.DIST.RANGE",
  "BINOM.INV",
  "BITAND",
  "BITLSHIFT",
  "BITOR",
  "BITRSHIFT",
  "BITXOR",
  "BYCOL",
  "BYROW",
  "CEILING.MATH",
  "CEILING.PRECISE",
  "CHISQ.DIST",
  "CHISQ.DIST.RT",
  "CHISQ.INV",
  "CHISQ.INV.RT",
  "CHISQ.TEST",
  "CHOOSECOLS",
  "CHOOSEROWS",
  "COMBINA",
  "CONCAT",
  "CONFIDENCE.NORM",
  "CONFIDENCE.T",
  "COT",
  "COTH",
  "COVARIANCE.P",
  "COVARIANCE.S",
  "CSC",
  "CSCH",
  "DAYS",
  "DBCS",
  "DECIMAL",
  "DROP",
  "ENCODEURL",
  "ERF.PRECISE",
  "ERFC.PRECISE",
  "EXPAND",
  "EXPON.DIST",
  "F.DIST",
  "F.DIST.RT",
  "F.INV",
  "F.INV.RT",
  "F.TEST",
  "FLOOR.MATH",
  "FLOOR.PRECISE",
  "FORECAST.ETS",
  "FORECAST.ETS.CONFINT",
  "FORECAST.ETS.SEASONALITY",
  "FORECAST.ETS.STAT",
  "FORECAST.LINEAR",
  "FORMULATEXT",
  "GAMMA",
  "GAMMA.DIST",
  "GAMMA.INV",
  "GAMMALN.PRECISE",
  "GAUSS",
  "GROUPBY",
  "HSTACK",
  "HYPGEOM.DIST",
  "IFNA",
  "IFS",
  "IMCOSH",
  "IMCOT",
  "IMCSC",
  "IMCSCH",
  "IMSEC",
  "IMSECH",
  "IMSINH",
  "IMTAN",
  "ISFORMULA",
  "ISOMITTED",
  "ISOWEEKNUM",
  "LAMBDA",
  "LET",
  "LOGNORM.DIST",
  "LOGNORM.INV",
  "MAKEARRAY",
  "MAP",
  "MAXIFS",
  "MINIFS",
  "MODE.MULT",
  "MODE.SNGL",
  "MUNIT",
  "NEGBINOM.DIST",
  "NORM.DIST",
  "NORM.INV",
  "NORM.S.DIST",
  "NORM.S.INV",
  "NUMBERVALUE",
  "PDURATION",
  "PERCENTILE.EXC",
  "PERCENTILE.INC",
  "PERCENTOF",
  "PERCENTRANK.EXC",
  "PERCENTRANK.INC",
  "PERMUTATIONA",
  "PHI",
  "PIVOTBY",
  "POISSON.DIST",
  "QUARTILE.EXC",
  "QUARTILE.INC",
  "RANDARRAY",
  "RANK.AVG",
  "RANK.EQ",
  "REDUCE",
  "REGEXEXTRACT",
  "REGEXREPLACE",
  "REGEXTEST",
  "RRI",
  "SCAN",
  "SEC",
  "SECH",
  "SEQUENCE",
  "SHEET",
  "SHEETS",
  "SKEW.P",
  "SORTBY",
  "STDEV.P",
  "STDEV.S",
  "SWITCH",
  "T.DIST",
  "T.DIST.2T",
  "T.DIST.RT",
  "T.INV",
  "T.INV.2T",
  "T.TEST",
  "TAKE",
  "TEXTAFTER",
  "TEXTBEFORE",
  "TEXTJOIN",
  "TEXTSPLIT",
  "TOCOL",
  "TOROW",
  "TRIMRANGE",
  "UNICHAR",
  "UNICODE",
  "UNIQUE",
  "VALUETOTEXT",
  "VAR.P",
  "VAR.S",
  "VSTACK",
  "WEIBULL.DIST",
  "WRAPCOLS",
  "WRAPROWS",
  "XLOOKUP",
  "XMATCH",
  "XOR",
  "Z.TEST",
];

/** Stored under their own name: Excel 2007 and earlier, and the compatibility names. */
const noPrefixFunctions = [
  "ABS",
  "ACCRINT",
  "ACCRINTM",
  "ACOS",
  "ACOSH",
  "ADDRESS",
  "AMORDEGRC",
  "AMORLINC",
  "AND",
  "AREAS",
  "ASC",
  "ASIN",
  "ASINH",
  "ATAN",
  "ATAN2",
  "ATANH",
  "AVEDEV",
  "AVERAGE",
  "AVERAGEA",
  "AVERAGEIF",
  "AVERAGEIFS",
  "BESSELI",
  "BESSELJ",
  "BESSELK",
  "BESSELY",
  "BETADIST",
  "BETAINV",
  "BIN2DEC",
  "BIN2HEX",
  "BIN2OCT",
  "BINOMDIST",
  "CEILING",
  "CELL",
  "CHAR",
  "CHIDIST",
  "CHIINV",
  "CHITEST",
  "CHOOSE",
  "CLEAN",
  "CODE",
  "COLUMN",
  "COLUMNS",
  "COMBIN",
  "COMPLEX",
  "CONCATENATE",
  "CONFIDENCE",
  "CONVERT",
  "CORREL",
  "COS",
  "COSH",
  "COUNT",
  "COUNTA",
  "COUNTBLANK",
  "COUNTIF",
  "COUNTIFS",
  "COUPDAYBS",
  "COUPDAYS",
  "COUPDAYSNC",
  "COUPNCD",
  "COUPNUM",
  "COUPPCD",
  "COVAR",
  "CRITBINOM",
  "CUMIPMT",
  "CUMPRINC",
  "DATE",
  "DATEDIF",
  "DATEVALUE",
  "DAVERAGE",
  "DAY",
  "DAYS360",
  "DB",
  "DCOUNT",
  "DCOUNTA",
  "DDB",
  "DEC2BIN",
  "DEC2HEX",
  "DEC2OCT",
  "DEGREES",
  "DELTA",
  "DEVSQ",
  "DGET",
  "DISC",
  "DMAX",
  "DMIN",
  "DOLLAR",
  "DOLLARDE",
  "DOLLARFR",
  "DPRODUCT",
  "DSTDEV",
  "DSTDEVP",
  "DSUM",
  "DURATION",
  "DVAR",
  "DVARP",
  "EDATE",
  "EFFECT",
  "EOMONTH",
  "ERF",
  "ERFC",
  "ERROR.TYPE",
  "EVEN",
  "EXACT",
  "EXP",
  "EXPONDIST",
  "FACT",
  "FACTDOUBLE",
  "FALSE",
  "FDIST",
  "FIND",
  "FINDB",
  "FINV",
  "FISHER",
  "FISHERINV",
  "FIXED",
  "FLOOR",
  "FORECAST",
  "FREQUENCY",
  "FTEST",
  "FV",
  "FVSCHEDULE",
  "GAMMADIST",
  "GAMMAINV",
  "GAMMALN",
  "GCD",
  "GEOMEAN",
  "GESTEP",
  "GETPIVOTDATA",
  "GROWTH",
  "HARMEAN",
  "HEX2BIN",
  "HEX2DEC",
  "HEX2OCT",
  "HLOOKUP",
  "HOUR",
  "HYPERLINK",
  "HYPGEOMDIST",
  "IF",
  "IFERROR",
  "IMABS",
  "IMAGINARY",
  "IMARGUMENT",
  "IMCONJUGATE",
  "IMCOS",
  "IMDIV",
  "IMEXP",
  "IMLN",
  "IMLOG10",
  "IMLOG2",
  "IMPOWER",
  "IMPRODUCT",
  "IMREAL",
  "IMSIN",
  "IMSQRT",
  "IMSUB",
  "IMSUM",
  "INDEX",
  "INDIRECT",
  "INFO",
  "INT",
  "INTERCEPT",
  "INTRATE",
  "IPMT",
  "IRR",
  "ISBLANK",
  "ISERR",
  "ISERROR",
  "ISEVEN",
  "ISLOGICAL",
  "ISNA",
  "ISNONTEXT",
  "ISNUMBER",
  "ISO.CEILING",
  "ISODD",
  "ISPMT",
  "ISREF",
  "ISTEXT",
  "KURT",
  "LARGE",
  "LCM",
  "LEFT",
  "LEFTB",
  "LEN",
  "LENB",
  "LINEST",
  "LN",
  "LOG",
  "LOG10",
  "LOGEST",
  "LOGINV",
  "LOGNORMDIST",
  "LOOKUP",
  "LOWER",
  "MATCH",
  "MAX",
  "MAXA",
  "MDETERM",
  "MDURATION",
  "MEDIAN",
  "MID",
  "MIDB",
  "MIN",
  "MINA",
  "MINUTE",
  "MINVERSE",
  "MIRR",
  "MMULT",
  "MOD",
  "MODE",
  "MONTH",
  "MROUND",
  "MULTINOMIAL",
  "N",
  "NA",
  "NEGBINOMDIST",
  "NETWORKDAYS",
  "NETWORKDAYS.INTL",
  "NOMINAL",
  "NORMDIST",
  "NORMINV",
  "NORMSDIST",
  "NORMSINV",
  "NOT",
  "NOW",
  "NPER",
  "NPV",
  "OCT2BIN",
  "OCT2DEC",
  "OCT2HEX",
  "ODD",
  "ODDFPRICE",
  "ODDFYIELD",
  "ODDLPRICE",
  "ODDLYIELD",
  "OFFSET",
  "OR",
  "PEARSON",
  "PERCENTILE",
  "PERCENTRANK",
  "PERMUT",
  "PHONETIC",
  "PI",
  "PMT",
  "POISSON",
  "POWER",
  "PPMT",
  "PRICE",
  "PRICEDISC",
  "PRICEMAT",
  "PROB",
  "PRODUCT",
  "PROPER",
  "PV",
  "QUARTILE",
  "QUOTIENT",
  "RADIANS",
  "RAND",
  "RANDBETWEEN",
  "RANK",
  "RATE",
  "RECEIVED",
  "REPLACE",
  "REPLACEB",
  "REPT",
  "RIGHT",
  "RIGHTB",
  "ROMAN",
  "ROUND",
  "ROUNDDOWN",
  "ROUNDUP",
  "ROW",
  "ROWS",
  "RSQ",
  "SEARCH",
  "SEARCHB",
  "SECOND",
  "SERIESSUM",
  "SIGN",
  "SIN",
  "SINH",
  "SKEW",
  "SLN",
  "SLOPE",
  "SMALL",
  "SQRT",
  "SQRTPI",
  "STANDARDIZE",
  "STDEV",
  "STDEVA",
  "STDEVP",
  "STDEVPA",
  "STEYX",
  "SUBSTITUTE",
  "SUBTOTAL",
  "SUM",
  "SUMIF",
  "SUMIFS",
  "SUMPRODUCT",
  "SUMSQ",
  "SUMX2MY2",
  "SUMX2PY2",
  "SUMXMY2",
  "SYD",
  "T",
  "TAN",
  "TANH",
  "TBILLEQ",
  "TBILLPRICE",
  "TBILLYIELD",
  "TDIST",
  "TEXT",
  "TIME",
  "TIMEVALUE",
  "TINV",
  "TODAY",
  "TRANSPOSE",
  "TREND",
  "TRIM",
  "TRIMMEAN",
  "TRUE",
  "TRUNC",
  "TTEST",
  "TYPE",
  "UPPER",
  "VALUE",
  "VAR",
  "VARA",
  "VARP",
  "VARPA",
  "VDB",
  "VLOOKUP",
  "WEEKDAY",
  "WEEKNUM",
  "WEIBULL",
  "WORKDAY",
  "WORKDAY.INTL",
  "XIRR",
  "XNPV",
  "YEAR",
  "YEARFRAC",
  "YIELD",
  "YIELDDISC",
  "YIELDMAT",
  "ZTEST",
];

/**
 * Functions Excel stores under `_xlfn.` that this engine does not implement. They are listed so a
 * formula that uses one still gets its prefix (the export writes external-action formulas as text,
 * but a defined name or validation formula can name one).
 */
const futureFunctionsOutsideEngine = [
  "FILTERXML",
  "IMAGE",
  "QUERYSTRING",
  "STOCKHISTORY",
  "WEBSERVICE",
];

/** Every function name and the prefix Excel stores it under: `_xlfn.`, `_xlfn._xlws.` or none. */
const futureFunctionPrefixes = new Map([
  ...noPrefixFunctions.map((name) => [name, ""]),
  ...xlfnFunctions.map((name) => [name, "_xlfn."]),
  ...futureFunctionsOutsideEngine.map((name) => [name, "_xlfn."]),
  ...xlwsFunctions.map((name) => [name, "_xlfn._xlws."]),
]);

/** The prefix Excel stores `functionName` under, or `undefined` for a name that is not classified. */
const futureFunctionPrefix = (functionName) =>
  futureFunctionPrefixes.get(functionName.toUpperCase());

/** What Excel puts before the names that `LET(name, value, ..., result)` and `LAMBDA(a, b, body)` bind. */
const parameterPrefix = "_xlpm.";

/* ------------------------------------------------------------------ */
/* Tokenizer                                                           */
/* ------------------------------------------------------------------ */

const identifierPattern = /[\p{L}_\\][\p{L}\p{N}_.\\]*/uy;
const numberPattern = /\d[\d.]*(?:[eE][+-]?\d+)?/y;
const whitespacePattern = /\s+/y;

/**
 * Splits formula text (without the leading `=`) into tokens that together give back the exact
 * input. A token is `text` (a string literal, a quoted sheet name or a bracketed structured or
 * external reference: never rewritten), `name` (an identifier, with `afterBang` when a `!` comes
 * straight before it), `space`, or `other` (one punctuation character or a number).
 */
function tokenizeFormula(formulaText) {
  const tokens = [];
  const length = formulaText.length;
  let index = 0;
  const quoted = (quote) => {
    let end = index + 1;
    while (end < length) {
      if (formulaText[end] === quote) {
        if (formulaText[end + 1] === quote) {
          end += 2;
          continue;
        }
        return end + 1;
      }
      end++;
    }
    return length;
  };
  const bracketed = () => {
    let depth = 0;
    let end = index;
    while (end < length) {
      const character = formulaText[end];
      if (character === "'") end++;
      else if (character === "[") depth++;
      else if (character === "]" && --depth === 0) return end + 1;
      end++;
    }
    return length;
  };
  while (index < length) {
    const character = formulaText[index];
    let end;
    let type = "other";
    if (character === '"' || character === "'") {
      end = quoted(character);
      type = "text";
    } else if (character === "[") {
      end = bracketed();
      type = "text";
    } else if (/\s/.test(character)) {
      whitespacePattern.lastIndex = index;
      end = index + whitespacePattern.exec(formulaText)[0].length;
      type = "space";
    } else if (/\d/.test(character)) {
      numberPattern.lastIndex = index;
      end = index + numberPattern.exec(formulaText)[0].length;
    } else {
      identifierPattern.lastIndex = index;
      const identifier = identifierPattern.exec(formulaText);
      if (identifier) {
        end = index + identifier[0].length;
        type = "name";
      } else end = index + 1;
    }
    const previous = tokens[tokens.length - 1];
    tokens.push({
      type,
      value: formulaText.slice(index, end),
      afterBang: type === "name" && previous?.value === "!",
    });
    index = end;
  }
  return tokens;
}

const nextSignificant = (tokens, index) => {
  let next = index + 1;
  while (tokens[next]?.type === "space") next++;
  return next;
};

/** Index of the `)` that closes the `(` at `openIndex`, or -1. */
function findClosingParenthesis(tokens, openIndex) {
  let depth = 0;
  for (let index = openIndex; index < tokens.length; index++) {
    if (tokens[index].type !== "other") continue;
    if (tokens[index].value === "(") depth++;
    else if (tokens[index].value === ")" && --depth === 0) return index;
  }
  return -1;
}

/** The token ranges of the arguments between `openIndex` and `closeIndex`, split at top-level commas. */
function splitArguments(tokens, openIndex, closeIndex) {
  const ranges = [];
  let start = openIndex + 1;
  let depth = 0;
  for (let index = start; index < closeIndex; index++) {
    const token = tokens[index];
    if (token.type !== "other") continue;
    if (token.value === "(" || token.value === "{") depth++;
    else if (token.value === ")" || token.value === "}") depth--;
    else if (token.value === "," && depth === 0) {
      ranges.push([start, index]);
      start = index + 1;
    }
  }
  ranges.push([start, closeIndex]);
  return ranges;
}

/* ------------------------------------------------------------------ */
/* Writing: application text to Excel's stored form                    */
/* ------------------------------------------------------------------ */

const bareName = (name) => name.replace(/^_xlpm\./i, "").toLowerCase();

/**
 * Rewrites the tokens in `[start, end)`. `scope` holds the LET and LAMBDA names visible here.
 * A visible name gets `_xlpm.`; a function call gets its future-function prefix.
 */
function writeTokens(tokens, start, end, scope) {
  let output = "";
  let index = start;
  const writeRange = (rangeStart, rangeEnd, rangeScope) =>
    writeTokens(tokens, rangeStart, rangeEnd, rangeScope);
  while (index < end) {
    const token = tokens[index];
    if (token.type !== "name" || token.afterBang) {
      output += token.value;
      index++;
      continue;
    }
    if (scope.has(bareName(token.value))) {
      output += /^_xlpm\./i.test(token.value)
        ? token.value
        : parameterPrefix + token.value;
      index++;
      continue;
    }
    const open = nextSignificant(tokens, index);
    if (tokens[open]?.value !== "(" || tokens[open].type !== "other") {
      output += token.value;
      index++;
      continue;
    }
    const functionName = token.value.toUpperCase();
    const prefix = /^_xlfn\./i.test(token.value)
      ? ""
      : (futureFunctionPrefix(functionName) ?? "");
    const spacing = tokens
      .slice(index + 1, open)
      .map((spaceToken) => spaceToken.value)
      .join("");
    const bindsNames = functionName === "LET" || functionName === "LAMBDA";
    const close = bindsNames ? findClosingParenthesis(tokens, open) : -1;
    if (close === -1 || close >= end) {
      output += prefix + token.value + spacing;
      index = open;
      continue;
    }
    const argumentRanges = splitArguments(tokens, open, close);
    const localScope = new Set(scope);
    const lastArgument = argumentRanges.length - 1;
    let pendingName;
    const argumentTexts = argumentRanges.map(
      ([rangeStart, rangeEnd], position) => {
        const isNameSlot =
          position < lastArgument &&
          (functionName === "LAMBDA" || position % 2 === 0);
        const significant = tokens
          .slice(rangeStart, rangeEnd)
          .filter((rangeToken) => rangeToken.type !== "space");
        if (
          isNameSlot &&
          significant.length === 1 &&
          significant[0].type === "name"
        ) {
          const nameToken = significant[0];
          const text = tokens
            .slice(rangeStart, rangeEnd)
            .map((rangeToken) =>
              rangeToken === nameToken && !/^_xlpm\./i.test(nameToken.value)
                ? parameterPrefix + nameToken.value
                : rangeToken.value,
            )
            .join("");
          if (functionName === "LAMBDA")
            localScope.add(bareName(nameToken.value));
          else pendingName = bareName(nameToken.value);
          return text;
        }
        const text = writeRange(rangeStart, rangeEnd, localScope);
        if (functionName === "LET" && pendingName !== undefined) {
          localScope.add(pendingName);
          pendingName = undefined;
        }
        return text;
      },
    );
    output += `${prefix}${token.value}${spacing}(${argumentTexts.join(",")})`;
    index = close + 1;
  }
  return output;
}

/**
 * Formula text (without the leading `=`) as Excel stores it: future functions carry `_xlfn.` or
 * `_xlfn._xlws.`, and LET and LAMBDA names carry `_xlpm.`. String literals, quoted sheet names,
 * structured references and names that are not followed by `(` are left alone.
 */
function toFutureFunctionFormulaText(formulaText) {
  const tokens = tokenizeFormula(formulaText);
  return writeTokens(tokens, 0, tokens.length, new Set());
}

/* ------------------------------------------------------------------ */
/* Reading: Excel's stored form to application text                    */
/* ------------------------------------------------------------------ */

/**
 * The reverse of `toFutureFunctionFormulaText`: drops `_xlfn.` and `_xlfn._xlws.` from function
 * calls and `_xlpm.` from names, so a formula reads as the user typed it.
 */
function fromFutureFunctionFormulaText(formulaText) {
  if (!/_xl(?:fn|ws|pm)\./i.test(formulaText)) return formulaText;
  const tokens = tokenizeFormula(formulaText);
  return tokens
    .map((token, index) => {
      if (token.type !== "name" || token.afterBang) return token.value;
      if (/^_xlpm\./i.test(token.value)) return token.value.slice(6);
      if (!/^(?:_xlfn\.)?_xlws\.|^_xlfn\./i.test(token.value))
        return token.value;
      const next = tokens[nextSignificant(tokens, index)];
      return next?.type === "other" && next.value === "("
        ? token.value.replace(/^(?:_xlfn\.)?(?:_xlws\.)?/i, "")
        : token.value;
    })
    .join("");
}

export {
  futureFunctionPrefix,
  futureFunctionPrefixes,
  fromFutureFunctionFormulaText,
  noPrefixFunctions,
  toFutureFunctionFormulaText,
  tokenizeFormula,
  xlfnFunctions,
  xlwsFunctions,
};
