/**
 * Package parts that carry more than cell values: outline groups, dynamic-array formulas, charts
 * and shapes. The XLSX writer (exceljs) cannot write these, so the export adds them to the
 * finished package, and the import reads them from the package because exceljs ignores them.
 *
 * Everything here works on plain package entries (`{ path: Uint8Array }`) and plain XML text, so
 * the browser build and the file parser worker share one implementation.
 */
import { strFromU8, strToU8 } from "fflate";
import {
  decodeXmlEntities,
  getXmlAttribute,
  parseXmlPartStrict,
  readPackageRelationships,
  summarizePreservedParts,
} from "./06c-package-and-worksheet-parsing.js";
import {
  fileImportLimits,
  workbookLimits,
} from "./02-text-and-financial-functions.js";
import {
  _t,
  columnIndexToLetters,
  defaultColumnWidthOf,
  defaultRowHeightOf,
  parseRangeAddress,
} from "./03-workbook-model.js";

const relationshipsNamespace =
  "http://schemas.openxmlformats.org/package/2006/relationships";
const officeRelationships =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const chartNamespace = "http://schemas.openxmlformats.org/drawingml/2006/chart";
const drawingMainNamespace =
  "http://schemas.openxmlformats.org/drawingml/2006/main";
const spreadsheetDrawingNamespace =
  "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
const emuPerPixel = 9525;

/** Excel stores at most seven outline levels per axis. */
const maxExcelOutlineLevel = 7;
/** Same budget as hidden rows: one `<row>` element is written per outlined row. */
const maxOutlinedRows = 1e5;
const maxImportedOutlineGroups = 1e3;
/** Same limits as pictures: at most 100 drawing objects per sheet, 1,000 anchors inspected. */
const maxDrawingObjects = 100;
const maxInspectedAnchors = 1e3;

const xmlText = (value) =>
  String(value)
    // Characters XML 1.0 cannot carry at all.
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F￾￿]/g, "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
const isTrueFlag = (value) => value === "1" || value === "true";

/* ------------------------------------------------------------------ */
/* Outline groups                                                      */
/* ------------------------------------------------------------------ */

function levelRanges(groups) {
  const changes = new Map();
  for (const group of groups) {
    changes.set(group.start, (changes.get(group.start) ?? 0) + 1);
    changes.set(group.end + 1, (changes.get(group.end + 1) ?? 0) - 1);
  }
  const positions = [...changes.keys()].sort((left, right) => left - right),
    ranges = [];
  let level = 0,
    deepest = 0;
  positions.forEach((position, index) => {
    level += changes.get(position);
    deepest = Math.max(deepest, level);
    if (level > 0 && index + 1 < positions.length)
      ranges.push({
        start: position,
        end: positions[index + 1] - 1,
        level: Math.min(level, maxExcelOutlineLevel),
      });
  });
  return { ranges, deepest };
}

/**
 * Works out what the sheet's outline groups look like in a worksheet part: the outline level of
 * every row and column range, and the summary row or column that carries each collapsed flag
 * (the row after a group, the column after a group; Excel's defaults).
 */
function describeOutline(sheet) {
  const layout = {
    hasGroups: false,
    rowRanges: [],
    colRanges: [],
    collapsedRows: new Set(),
    collapsedCols: new Set(),
    maxRowLevel: 0,
    maxColLevel: 0,
    warnings: [],
  };
  const groups = sheet.outlineGroups ?? [];
  if (!groups.length) return layout;
  const rowGroups = groups.filter((group) => group.axis === "row"),
    colGroups = groups.filter((group) => group.axis === "column");
  const rows = levelRanges(rowGroups),
    cols = levelRanges(colGroups);
  layout.hasGroups = true;
  layout.rowRanges = rows.ranges;
  layout.colRanges = cols.ranges;
  layout.maxRowLevel = Math.min(rows.deepest, maxExcelOutlineLevel);
  layout.maxColLevel = Math.min(cols.deepest, maxExcelOutlineLevel);
  const deepestLevel = Math.max(rows.deepest, cols.deepest);
  if (deepestLevel > maxExcelOutlineLevel)
    layout.warnings.push(
      `${sheet.name}: outline groups nested more than ${maxExcelOutlineLevel} levels deep; Excel stores at most ${maxExcelOutlineLevel} levels, so the deepest nesting is written as level ${maxExcelOutlineLevel}.`,
    );
  const outlinedRows = rows.ranges.reduce(
    (total, range) => total + range.end - range.start + 1,
    0,
  );
  layout.outlinedRowCount = outlinedRows;
  for (const [axisGroups, axisLimit, collapsedSet] of [
    [rowGroups, workbookLimits.maxRows, layout.collapsedRows],
    [colGroups, workbookLimits.maxCols, layout.collapsedCols],
  ]) {
    const shared = new Map();
    for (const group of axisGroups) {
      if (!group.collapsed) continue;
      const summaryIndex = group.end + 1;
      if (summaryIndex >= axisLimit) continue;
      shared.set(summaryIndex, (shared.get(summaryIndex) ?? 0) + 1);
      collapsedSet.add(summaryIndex);
    }
    const sortedGroups = [...axisGroups].sort(
      (left, right) => left.start - right.start,
    );
    sortedGroups.some((group) =>
      sortedGroups.some((other) => other.start === group.end + 1),
    ) &&
      layout.warnings.push(
        `${sheet.name}: outline groups that touch on the same ${axisGroups === rowGroups ? "row" : "column"} axis cannot be told apart in Excel, which stores one outline level per ${axisGroups === rowGroups ? "row" : "column"}; they open as one group.`,
      );
    const sharedCount = [...shared.values()].filter((count) => count > 1);
    sharedCount.length &&
      layout.warnings.push(
        `${sheet.name}: nested collapsed outline groups that end on the same ${axisGroups === rowGroups ? "row" : "column"} share one collapsed flag in Excel, so only the outermost of them stays collapsed after reopening.`,
      );
  }
  return layout;
}

const splitSheetDataRows = (sheetXml) => {
  const sheetData =
    /<sheetData\b[^>]*\/>|<sheetData\b[^>]*>([\s\S]*?)<\/sheetData>/.exec(
      sheetXml,
    );
  if (!sheetData)
    throw new Error("The generated worksheet is missing its data section.");
  const rows = new Map();
  for (const rowMatch of (sheetData[1] ?? "").matchAll(
    /<row\b[^>]*(?:\/>|>[\s\S]*?<\/row>)/g,
  )) {
    const rowNumber = Number(
      getXmlAttribute(/^<row\b([^>]*)>/.exec(rowMatch[0])?.[1] ?? "", "r"),
    );
    if (
      !Number.isInteger(rowNumber) ||
      rowNumber < 1 ||
      rowNumber > workbookLimits.maxRows
    )
      throw new Error("The generated worksheet has an invalid row number.");
    rows.set(rowNumber, rowMatch[0]);
  }
  return { rows, original: sheetData[0] };
};

const withRowAttributes = (rowXml, attributes) =>
  rowXml.replace(/^<row\b([^>]*?)(\/?)>/, (tag, attributeText, selfClosing) => {
    const kept = attributeText.replace(
      /\s+(?:outlineLevel|collapsed)\s*=\s*(["'])[\s\S]*?\1/g,
      "",
    );
    return `<row${kept}${attributes}${selfClosing}>`;
  });

/**
 * Writes the outline of one sheet into its worksheet XML: `outlineLevel` and `collapsed` on rows
 * and columns, and the deepest levels on `sheetFormatPr`. The sheet's `outlinePr` is written by
 * the caller when the worksheet is created.
 */
function applyOutlineToSheetXml(sheetXml, layout, defaultColumnChars) {
  let xml = sheetXml;
  const formatProperties = (levelRow, levelCol) =>
    ` outlineLevelRow="${levelRow}" outlineLevelCol="${levelCol}"`;
  if (/<sheetFormatPr\b/.test(xml))
    xml = xml.replace(/<sheetFormatPr\b([^>]*?)(\/?)>/, (tag, attrs, close) => {
      const kept = attrs.replace(
        /\s+outlineLevel(?:Row|Col)\s*=\s*(["'])[\s\S]*?\1/g,
        "",
      );
      return `<sheetFormatPr${kept}${layout.maxRowLevel || layout.maxColLevel ? formatProperties(layout.maxRowLevel, layout.maxColLevel) : ""}${close}>`;
    });
  else if (layout.maxRowLevel || layout.maxColLevel)
    xml = xml.replace(
      /<cols\b|<sheetData\b/,
      (anchor) =>
        `<sheetFormatPr defaultRowHeight="15"${formatProperties(layout.maxRowLevel, layout.maxColLevel)}/>${anchor}`,
    );
  // Columns: expand to one attribute string per column, add the outline, write runs back.
  if (layout.colRanges.length || layout.collapsedCols.size) {
    const perColumn = new Map(),
      existing = /<cols\b[^>]*>([\s\S]*?)<\/cols>/.exec(xml);
    for (const colMatch of (existing?.[1] ?? "").matchAll(
      /<col\b([^>]*?)\/?>/g,
    )) {
      const first = Number(getXmlAttribute(colMatch[1], "min")),
        last = Number(getXmlAttribute(colMatch[1], "max"));
      if (
        !Number.isInteger(first) ||
        !Number.isInteger(last) ||
        first < 1 ||
        last < first ||
        last > workbookLimits.maxCols
      )
        throw new Error("The generated worksheet has invalid column metadata.");
      const otherAttributes = colMatch[1]
        .replace(
          /\s+(?:min|max|outlineLevel|collapsed)\s*=\s*(["'])[\s\S]*?\1/g,
          "",
        )
        .trim();
      for (let column = first; column <= last; column++)
        perColumn.set(column, otherAttributes);
    }
    const outlineByColumn = new Map();
    for (const range of layout.colRanges)
      for (let column = range.start; column <= range.end; column++)
        outlineByColumn.set(column + 1, { level: range.level });
    for (const summaryIndex of layout.collapsedCols) {
      const entry = outlineByColumn.get(summaryIndex + 1) ?? { level: 0 };
      entry.collapsed = true;
      outlineByColumn.set(summaryIndex + 1, entry);
    }
    for (const [column, outline] of outlineByColumn) {
      if (!perColumn.has(column))
        perColumn.set(column, `width="${defaultColumnChars}"`);
      perColumn.set(
        column,
        `${perColumn.get(column)}${outline.level ? ` outlineLevel="${outline.level}"` : ""}${outline.collapsed ? ' collapsed="1"' : ""}`.trim(),
      );
    }
    const runs = [];
    for (const column of [...perColumn.keys()].sort((a, b) => a - b)) {
      const attributes = perColumn.get(column),
        last = runs.at(-1);
      last && last.max === column - 1 && last.attributes === attributes
        ? (last.max = column)
        : runs.push({ min: column, max: column, attributes });
    }
    const colsXml = `<cols>${runs.map((run) => `<col min="${run.min}" max="${run.max}"${run.attributes ? ` ${run.attributes}` : ""}/>`).join("")}</cols>`;
    xml = existing
      ? xml.replace(existing[0], () => colsXml)
      : xml.replace(/<sheetData\b/, (anchor) => `${colsXml}${anchor}`);
  }
  // Rows.
  if (layout.rowRanges.length || layout.collapsedRows.size) {
    const { rows, original } = splitSheetDataRows(xml),
      levelByRow = new Map();
    for (const range of layout.rowRanges)
      for (let row = range.start; row <= range.end; row++)
        levelByRow.set(row + 1, range.level);
    for (const summaryIndex of layout.collapsedRows)
      levelByRow.has(summaryIndex + 1) || levelByRow.set(summaryIndex + 1, 0);
    for (const [rowNumber, level] of levelByRow) {
      const attributes = `${level ? ` outlineLevel="${level}"` : ""}${layout.collapsedRows.has(rowNumber - 1) ? ' collapsed="1"' : ""}`;
      rows.set(
        rowNumber,
        withRowAttributes(
          rows.get(rowNumber) ?? `<row r="${rowNumber}"/>`,
          attributes,
        ),
      );
    }
    const rowsXml = [...rows]
      .sort(([left], [right]) => left - right)
      .map(([, rowXml]) => rowXml)
      .join("");
    xml = xml.replace(original, () => `<sheetData>${rowsXml}</sheetData>`);
  }
  return xml;
}

/** Reads the outline attributes of a worksheet part. */
function readSheetOutline(sheetXml) {
  const rows = [],
    cols = [];
  for (const rowMatch of sheetXml.matchAll(/<(?:\w+:)?row\b([^>]*)>/gi)) {
    const level = Number(getXmlAttribute(rowMatch[1], "outlineLevel") ?? 0),
      collapsed = isTrueFlag(getXmlAttribute(rowMatch[1], "collapsed")),
      hidden = isTrueFlag(getXmlAttribute(rowMatch[1], "hidden")),
      index = Number(getXmlAttribute(rowMatch[1], "r")) - 1;
    if (!Number.isInteger(index) || index < 0) continue;
    if (level || collapsed || hidden)
      rows.push({
        index,
        level: Number.isInteger(level) && level > 0 ? level : 0,
        collapsed,
        hidden,
      });
  }
  for (const colMatch of sheetXml.matchAll(/<(?:\w+:)?col\b([^>]*)>/gi)) {
    const level = Number(getXmlAttribute(colMatch[1], "outlineLevel") ?? 0),
      collapsed = isTrueFlag(getXmlAttribute(colMatch[1], "collapsed")),
      hidden = isTrueFlag(getXmlAttribute(colMatch[1], "hidden")),
      start = Number(getXmlAttribute(colMatch[1], "min")) - 1,
      end = Number(getXmlAttribute(colMatch[1], "max")) - 1;
    if (
      !Number.isInteger(start) ||
      !Number.isInteger(end) ||
      start < 0 ||
      end < start
    )
      continue;
    if (level || collapsed || hidden)
      cols.push({
        start,
        end: Math.min(end, workbookLimits.maxCols - 1),
        level: Number.isInteger(level) && level > 0 ? level : 0,
        collapsed,
        hidden,
      });
  }
  const outlinePr = /<(?:\w+:)?outlinePr\b([^>]*)>/i.exec(sheetXml)?.[1] ?? "";
  const summaryFlag = (name) => {
    const value = getXmlAttribute(outlinePr, name);
    return !(value === "0" || value === "false");
  };
  return {
    rows,
    cols,
    summaryBelow: summaryFlag("summaryBelow"),
    summaryRight: summaryFlag("summaryRight"),
  };
}

const axisRuns = (entries, level) => {
  const runs = [];
  for (const entry of entries) {
    if (entry.level < level) continue;
    const last = runs.at(-1);
    last && last.end === entry.index - 1
      ? (last.end = entry.index)
      : runs.push({ start: entry.index, end: entry.index });
  }
  return runs;
};

function groupsForAxis(entries, axis, summaryAfter, newId, limit, warnings) {
  // entries: [{ index, level, collapsed, hidden }] sorted by index, one per row or column.
  const flagged = new Set(
      entries.filter((entry) => entry.collapsed).map((entry) => entry.index),
    ),
    hidden = new Set(
      entries.filter((entry) => entry.hidden).map((entry) => entry.index),
    ),
    deepest = Math.max(0, ...entries.map((entry) => entry.level)),
    groups = [];
  for (let level = 1; level <= Math.min(deepest, maxExcelOutlineLevel); level++)
    for (const run of axisRuns(entries, level))
      groups.push({ ...run, level, collapsed: false });
  const allHidden = (group) => {
    for (let index = group.start; index <= group.end; index++)
      if (!hidden.has(index)) return false;
    return true;
  };
  const summaryOf = (group) => (summaryAfter ? group.end + 1 : group.start - 1);
  if (flagged.size) {
    const bySummary = new Map();
    for (const group of groups) {
      const summary = summaryOf(group);
      if (!flagged.has(summary)) continue;
      bySummary.set(summary, [...(bySummary.get(summary) ?? []), group]);
    }
    // Outer groups come first (lower level); the outermost hidden one owns the flag.
    for (const candidates of bySummary.values()) {
      candidates.sort((left, right) => left.level - right.level);
      const owner = candidates.find(allHidden);
      owner && (owner.collapsed = true);
    }
  } else {
    // Files from writers that hide the detail without a collapsed flag.
    groups.sort(
      (left, right) => left.level - right.level || left.start - right.start,
    );
    const collapsedGroups = [];
    for (const group of groups)
      if (
        allHidden(group) &&
        !collapsedGroups.some(
          (outer) => outer.start <= group.start && outer.end >= group.end,
        )
      ) {
        group.collapsed = true;
        collapsedGroups.push(group);
      }
  }
  // Two levels over the very same rows cannot be told apart in the outline model.
  const seen = new Set(),
    distinct = groups.filter((group) => {
      const key = `${group.start}:${group.end}`;
      return seen.has(key) ? false : (seen.add(key), true);
    });
  distinct.length < groups.length &&
    warnings.push(
      `Nested ${axis} outline levels that cover exactly the same ${axis}s were merged into one group.`,
    );
  groups.length = 0;
  groups.push(...distinct);
  if (groups.length > limit) {
    warnings.push(
      `${groups.length - limit} ${axis} outline group(s) beyond the ${limit}-group limit were not imported.`,
    );
    groups.length = limit;
  }
  return groups.map((group) => ({
    id: newId(),
    axis,
    start: group.start,
    end: group.end,
    collapsed: group.collapsed,
  }));
}

/**
 * Turns the outline attributes of one worksheet part into the application's outline groups. A
 * group is a run of consecutive rows or columns at one outline level or deeper; it is collapsed
 * when the summary row or column beside it carries the collapsed flag (and its detail is hidden).
 */
function importOutlineGroups(outline, newId) {
  const warnings = [],
    groups = [];
  const rows = outline.rows
    .filter((row) => row.index < workbookLimits.maxRows)
    .sort((left, right) => left.index - right.index);
  // Levels come from the outlined rows; collapsed flags and hidden state from every listed row.
  rows.some((row) => row.level > 0) &&
    groups.push(
      ...groupsForAxis(
        rows,
        "row",
        outline.summaryBelow,
        newId,
        maxImportedOutlineGroups,
        warnings,
      ),
    );
  const columns = [];
  for (const range of outline.cols)
    for (
      let index = range.start;
      index <= range.end && index < workbookLimits.maxCols;
      index++
    )
      columns.push({
        index,
        level: range.level,
        collapsed: range.collapsed,
        hidden: range.hidden,
      });
  columns.sort((left, right) => left.index - right.index);
  columns.some((column) => column.level > 0) &&
    groups.push(
      ...groupsForAxis(
        columns,
        "column",
        outline.summaryRight,
        newId,
        maxImportedOutlineGroups,
        warnings,
      ),
    );
  return { groups: groups.slice(0, maxImportedOutlineGroups), warnings };
}

/** Removes `ranges` from sorted, non-overlapping `{ start, end }` intervals. */
function subtractIntervals(intervals, ranges) {
  let result = intervals.map((interval) => ({ ...interval }));
  for (const range of ranges) {
    const next = [];
    for (const interval of result) {
      if (range.end < interval.start || range.start > interval.end) {
        next.push(interval);
        continue;
      }
      range.start > interval.start &&
        next.push({ start: interval.start, end: range.start - 1 });
      range.end < interval.end &&
        next.push({ start: range.end + 1, end: interval.end });
    }
    result = next;
  }
  return result;
}

/* ------------------------------------------------------------------ */
/* Dynamic arrays                                                      */
/* ------------------------------------------------------------------ */

const dynamicArrayMetadataXml =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray"><metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/></metadataTypes><futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata><cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>';

/** Functions Excel stores with a `_xlfn.` prefix (and, for two of them, `_xlws.`). */
const futureFunctions = new Map([
  ["SORT", "_xlfn._xlws."],
  ["FILTER", "_xlfn._xlws."],
  ...[
    "UNIQUE",
    "SORTBY",
    "SEQUENCE",
    "RANDARRAY",
    "XLOOKUP",
    "XMATCH",
    "TEXTSPLIT",
    "TEXTBEFORE",
    "TEXTAFTER",
    "VSTACK",
    "HSTACK",
    "TOCOL",
    "TOROW",
    "WRAPCOLS",
    "WRAPROWS",
    "TAKE",
    "DROP",
    "EXPAND",
    "CHOOSECOLS",
    "CHOOSEROWS",
    "ARRAYTOTEXT",
    "VALUETOTEXT",
    "IFS",
    "SWITCH",
    "MAXIFS",
    "MINIFS",
    "CONCAT",
    "TEXTJOIN",
    "IFNA",
    "XOR",
    "DAYS",
    "ISOWEEKNUM",
    "NUMBERVALUE",
    "UNICHAR",
    "UNICODE",
    "ISFORMULA",
    "SHEET",
    "SHEETS",
    "FORMULATEXT",
    "CEILING.MATH",
    "FLOOR.MATH",
    "STDEV.S",
    "STDEV.P",
    "VAR.S",
    "VAR.P",
    "RANK.EQ",
    "RANK.AVG",
    "PERCENTILE.INC",
    "PERCENTILE.EXC",
    "QUARTILE.INC",
    "QUARTILE.EXC",
    "MODE.SNGL",
    "NORM.DIST",
    "NORM.INV",
    "NORM.S.DIST",
    "NORM.S.INV",
    "T.DIST",
    "T.INV",
    "CONCAT",
  ].map((name) => [name, "_xlfn."]),
]);
const lambdaFunctionPattern =
  /(?:^|[^A-Za-z0-9_.])(?:_xlfn\.)?(?:LET|LAMBDA|MAP|REDUCE|SCAN|BYROW|BYCOL|MAKEARRAY|ISOMITTED)\s*\(/i;

const mapOutsideQuotes = (text, transform) =>
  text
    .split(/("(?:[^"]|"")*"|'(?:[^']|'')*')/)
    .map((part, index) => (index % 2 ? part : transform(part)))
    .join("");

/**
 * False when the formula needs something this export does not write for dynamic arrays: LET and
 * LAMBDA parameter metadata, or a spill reference on a quoted sheet name.
 */
const canWriteDynamicArrayFormula = (formulaText) =>
  !lambdaFunctionPattern.test(formulaText.replace(/"(?:[^"]|"")*"/g, '""')) &&
  !/'!\$?[A-Za-z]{1,3}\$?[1-9]\d*#/.test(formulaText);

/**
 * Formula text with spill references (`A1#`) written the way Excel stores them,
 * `_xlfn.ANCHORARRAY(A1)`. Works for any formula.
 */
const toSpillReferenceFormulaText = (formulaText) =>
  mapOutsideQuotes(formulaText, (code) =>
    code.replace(
      /((?:[A-Za-z_][\w.]*!)?\$?[A-Za-z]{1,3}\$?[1-9]\d*)#/g,
      "_xlfn.ANCHORARRAY($1)",
    ),
  );

/** The reverse of `toSpillReferenceFormulaText`. */
const fromSpillReferenceFormulaText = (formulaText) =>
  mapOutsideQuotes(formulaText, (code) =>
    code.replace(/_xlfn\.ANCHORARRAY\(\s*([^()]+?)\s*\)/gi, "$1#"),
  );

/** Formula text as Excel stores a dynamic-array formula (future-function prefixes, `A1#`). */
function toDynamicArrayFormulaText(formulaText) {
  return toSpillReferenceFormulaText(
    mapOutsideQuotes(formulaText, (code) =>
      code.replace(
        /(?<![A-Za-z0-9_.])([A-Za-z][A-Za-z0-9.]*)(?=\s*\()/g,
        (match, name) => {
          const prefix = futureFunctions.get(name.toUpperCase());
          return prefix ? `${prefix}${name.toUpperCase()}` : match;
        },
      ),
    ),
  );
}

/** Formula text as the application stores it, from an Excel dynamic-array formula. */
function fromDynamicArrayFormulaText(formulaText) {
  return mapOutsideQuotes(fromSpillReferenceFormulaText(formulaText), (code) =>
    code.replace(/\b_xlfn\.(?:_xlws\.)?/gi, "").replace(/\b_xlws\./gi, ""),
  );
}

/** Finds every `<f t="array">` cell of a worksheet part. */
function findArrayFormulaCells(sheetXml) {
  const readAttribute = (tagText, attributeName) => {
    const attributeValue = new RegExp(
      `(?:^|\\s)${attributeName}\\s*=\\s*(["'])(.*?)\\1`,
      "i",
    ).exec(tagText)?.[2];
    return attributeValue === undefined
      ? undefined
      : decodeXmlEntities(attributeValue);
  };
  const cells = [];
  let cellAttributes;
  for (const xmlMatch of sheetXml.matchAll(
    /<!--[\s\S]*?-->|<!\[CDATA\[[\s\S]*?\]\]>|<(\/?)(?:\w+:)?(c|f)\b([^>]*)>/gi,
  )) {
    if (!xmlMatch[2]) continue;
    if (xmlMatch[2].toLowerCase() === "c") {
      cellAttributes =
        xmlMatch[1] || /\/\s*$/.test(xmlMatch[3]) ? undefined : xmlMatch[3];
      continue;
    }
    if (
      cellAttributes === undefined ||
      xmlMatch[1] ||
      readAttribute(xmlMatch[3], "t") !== "array"
    )
      continue;
    const address = readAttribute(cellAttributes, "r") ?? "unknown address";
    cells.push({
      address,
      ref: readAttribute(xmlMatch[3], "ref") ?? address,
      cm: readAttribute(cellAttributes, "cm"),
    });
  }
  return cells;
}

/**
 * The 1-based `cm` indexes that Excel's metadata part marks as dynamic arrays (an XLDAPR cell
 * metadata record whose future metadata has `fDynamic="1"`).
 */
function readDynamicArrayIndexes(metadataXml) {
  const dynamic = new Set();
  if (!metadataXml) return dynamic;
  const types = [
    ...(
      /<metadataTypes\b[^>]*>([\s\S]*?)<\/metadataTypes>/.exec(
        metadataXml,
      )?.[1] ?? ""
    ).matchAll(/<metadataType\b([^>]*)>/g),
  ].map((match) => decodeXmlEntities(getXmlAttribute(match[1], "name") ?? ""));
  const futures = new Map();
  for (const future of metadataXml.matchAll(
    /<futureMetadata\b([^>]*)>([\s\S]*?)<\/futureMetadata>/g,
  ))
    futures.set(
      decodeXmlEntities(getXmlAttribute(future[1], "name") ?? ""),
      [...future[2].matchAll(/<bk\b[^>]*>([\s\S]*?)<\/bk>/g)].map((record) =>
        /<(?:\w+:)?dynamicArrayProperties\b[^>]*\bfDynamic\s*=\s*["'](?:1|true)["']/.test(
          record[1],
        ),
      ),
    );
  const cellRecords = [
    ...(
      /<cellMetadata\b[^>]*>([\s\S]*?)<\/cellMetadata>/.exec(
        metadataXml,
      )?.[1] ?? ""
    ).matchAll(/<bk\b[^>]*>([\s\S]*?)<\/bk>/g),
  ];
  cellRecords.forEach((record, index) => {
    const reference = /<rc\b([^>]*)>/.exec(record[1])?.[1];
    if (!reference) return;
    const typeIndex = Number(getXmlAttribute(reference, "t")),
      valueIndex = Number(getXmlAttribute(reference, "v"));
    if (types[typeIndex - 1] !== "XLDAPR") return;
    futures.get("XLDAPR")?.[valueIndex] && dynamic.add(index + 1);
  });
  return dynamic;
}

/**
 * Splits the array formulas of one worksheet part into dynamic arrays (supported) and everything
 * else, which is refused with the same message the importer always gave for Excel array formulas.
 */
function classifyArrayFormulaCells(sheetName, arrayCells, dynamicIndexes) {
  const dynamicArrays = [];
  for (const cell of arrayCells) {
    if (cell.cm !== undefined && dynamicIndexes.has(Number(cell.cm))) {
      dynamicArrays.push({ address: cell.address, ref: cell.ref });
      continue;
    }
    const kind =
      cell.cm !== undefined
        ? "Metadata-qualified Excel array formula (dynamic/legacy classification requires Excel metadata)"
        : "Legacy CSE array formula";
    throw new Error(
      `${kind} at ${sheetName}!${cell.address}, range ${cell.ref}. Import stopped before changing the workbook. Open the original in Excel and convert the array to ordinary supported formulas or an explicitly reviewed values snapshot, then import that copy. Fixed CSE ranges and Excel array metadata are not silently treated as dynamic spills.`,
    );
  }
  return dynamicArrays;
}

/** Addresses covered by a spill range other than its anchor cell. */
function spillChildAddresses(anchorAddress, ref) {
  const range = parseRangeAddress(ref),
    count =
      (range.lastRow - range.firstRow + 1) *
      (range.lastCol - range.firstCol + 1);
  if (count > fileImportLimits.maxSpillCells)
    throw new Error(
      `The dynamic-array range ${ref} exceeds the ${fileImportLimits.maxSpillCells.toLocaleString("en-US")}-cell spill limit.`,
    );
  const anchor = `${columnIndexToLetters(_t(anchorAddress).col)}${_t(anchorAddress).row + 1}`,
    addresses = [];
  for (let row = range.firstRow; row <= range.lastRow; row++)
    for (let col = range.firstCol; col <= range.lastCol; col++) {
      const address = `${columnIndexToLetters(col)}${row + 1}`;
      address !== anchor && addresses.push(address);
    }
  return addresses;
}

/**
 * The addresses covered by the spill ranges of `anchors`, without the anchors themselves.
 * Throws when more than `limit` addresses would be needed, so a file cannot claim huge ranges.
 */
function collectSpillChildAddresses(anchors, limit) {
  const addresses = new Set();
  for (const anchor of anchors) {
    for (const address of spillChildAddresses(anchor.address, anchor.ref))
      addresses.add(address);
    if (addresses.size > limit)
      throw new Error(
        "The dynamic-array spill ranges in this workbook exceed the import budget.",
      );
  }
  return addresses;
}

/* ------------------------------------------------------------------ */
/* Package helpers                                                     */
/* ------------------------------------------------------------------ */

const contentTypeOverride = (partName, contentType) =>
  `<Override PartName="${partName}" ContentType="${contentType}"/>`;

function addContentTypeOverrides(entries, overrides) {
  let xml = strFromU8(entries["[Content_Types].xml"]);
  const added = overrides
    .filter(([partName]) => !xml.includes(`PartName="${partName}"`))
    .map(([partName, type]) => contentTypeOverride(partName, type))
    .join("");
  added && (xml = xml.replace(/<\/Types>\s*$/, () => `${added}</Types>`));
  entries["[Content_Types].xml"] = strToU8(xml);
}

function addRelationship(entries, relationshipsPath, id, type, target) {
  const xml = entries[relationshipsPath]
    ? strFromU8(entries[relationshipsPath])
    : `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="${relationshipsNamespace}"/>`;
  const element = `<Relationship Id="${id}" Type="${type}" Target="${xmlText(target)}"/>`;
  entries[relationshipsPath] = strToU8(
    /<Relationships\b[^>]*\/>/.test(xml)
      ? xml.replace(
          /<Relationships\b([^>]*)\/>/,
          (empty, attributes) =>
            `<Relationships${attributes}>${element}</Relationships>`,
        )
      : xml.replace(/<\/Relationships>/, () => `${element}</Relationships>`),
  );
}

const nextFreePartNumber = (entries, pattern) => {
  let highest = 0;
  for (const path of Object.keys(entries)) {
    const match = pattern.exec(path);
    match && (highest = Math.max(highest, Number(match[1])));
  }
  return highest + 1;
};

/* ------------------------------------------------------------------ */
/* Drawings: placement                                                 */
/* ------------------------------------------------------------------ */

const axisSize = (sheet, axis, index) =>
  axis === "col"
    ? (sheet.columnWidths?.[index] ?? defaultColumnWidthOf(sheet))
    : (sheet.rowHeights?.[index] ?? defaultRowHeightOf(sheet));

/** Moves an offset that is larger than its cell into the cell it lands in. */
function locateOffset(sheet, axis, startIndex, offsetPixels) {
  const limit =
    axis === "col" ? workbookLimits.maxCols : workbookLimits.maxRows;
  let index = startIndex,
    offset = Math.max(0, offsetPixels);
  while (index + 1 < limit && offset >= axisSize(sheet, axis, index)) {
    offset -= axisSize(sheet, axis, index);
    index++;
  }
  return { index, offset: Math.min(offset, axisSize(sheet, axis, index) - 1) };
}

function anchorBlock(sheet, object) {
  const anchorCell = _t(object.anchor),
    column = locateOffset(sheet, "col", anchorCell.col, object.offsetX),
    row = locateOffset(sheet, "row", anchorCell.row, object.offsetY);
  const widthEmu = Math.round(object.width * emuPerPixel),
    heightEmu = Math.round(object.height * emuPerPixel);
  return {
    widthEmu,
    heightEmu,
    wrap: (shapeXml) =>
      `<xdr:oneCellAnchor><xdr:from><xdr:col>${column.index}</xdr:col><xdr:colOff>${Math.round(column.offset * emuPerPixel)}</xdr:colOff><xdr:row>${row.index}</xdr:row><xdr:rowOff>${Math.round(row.offset * emuPerPixel)}</xdr:rowOff></xdr:from><xdr:ext cx="${widthEmu}" cy="${heightEmu}"/>${shapeXml}<xdr:clientData/></xdr:oneCellAnchor>`,
  };
}

const colorHex = (color) => (color ?? "").replace(/^#/, "").toUpperCase();
const solidFill = (color) =>
  `<a:solidFill><a:srgbClr val="${colorHex(color)}"/></a:solidFill>`;

/* ------------------------------------------------------------------ */
/* Charts: export                                                      */
/* ------------------------------------------------------------------ */

const writableChartKinds = new Set([
  "column",
  "bar",
  "line",
  "area",
  "pie",
  "donut",
  "scatter",
  "combo",
  "stackedColumn",
  "stackedBar",
  "stackedArea",
  "percentColumn",
  "percentBar",
  "percentArea",
  "radar",
  "bubble",
]);
// Kinds stored in Excel's newer chartex format, which this export does not write.
const chartExKinds = new Set(["boxWhisker", "funnel", "treemap", "sunburst"]);
// DrawingML grouping, bar direction and chart element of the stacked kinds.
const stackedWriteKinds = {
  stackedColumn: { element: "barChart", dir: "col", grouping: "stacked" },
  stackedBar: { element: "barChart", dir: "bar", grouping: "stacked" },
  stackedArea: { element: "areaChart", grouping: "stacked" },
  percentColumn: { element: "barChart", dir: "col", grouping: "percentStacked" },
  percentBar: { element: "barChart", dir: "bar", grouping: "percentStacked" },
  percentArea: { element: "areaChart", grouping: "percentStacked" },
};
const quotedSheetName = (name) => `'${name.replace(/'/g, "''")}'`;
const absoluteRef = (sheetName, firstCol, firstRow, lastCol, lastRow) => {
  const cell = (column, row) => `$${columnIndexToLetters(column)}$${row + 1}`;
  return `${quotedSheetName(sheetName)}!${
    firstCol === lastCol && firstRow === lastRow
      ? cell(firstCol, firstRow)
      : `${cell(firstCol, firstRow)}:${cell(lastCol, lastRow)}`
  }`;
};

const stringCache = (values) =>
  `<c:strCache><c:ptCount val="${values.length}"/>${values
    .map((value, index) =>
      value === undefined || value === null || value === ""
        ? ""
        : `<c:pt idx="${index}"><c:v>${xmlText(value)}</c:v></c:pt>`,
    )
    .join("")}</c:strCache>`;
const numberCache = (values) =>
  `<c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="${values.length}"/>${values
    .map((value, index) =>
      typeof value == "number" && Number.isFinite(value)
        ? `<c:pt idx="${index}"><c:v>${value}</c:v></c:pt>`
        : "",
    )
    .join("")}</c:numCache>`;

const richText = (text, size) =>
  `<c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr${size ? ` sz="${size}"` : ""}/></a:pPr><a:r><a:rPr lang="en-US"${size ? ` sz="${size}"` : ""}/><a:t>${xmlText(text)}</a:t></a:r></a:p></c:rich></c:tx>`;
const titleXml = (text, size) =>
  text ? `<c:title>${richText(text, size)}<c:overlay val="0"/></c:title>` : "";

/**
 * Builds one DrawingML chart part for a chart object, or says why it cannot be written. The
 * reference formulas point at the worksheet cells and the caches hold the values the application
 * calculated, so viewers that do not recalculate still draw the chart.
 */
function buildChartPart(sheet, object, getValue) {
  const label = object.label || object.chart;
  if (chartExKinds.has(object.chart))
    return {
      reason: `${label}: ${object.chart} charts use a chart format (Excel's newer chartex part) that this export does not write; retain the JSON workbook.`,
    };
  if (!writableChartKinds.has(object.chart))
    return {
      reason: `${label}: ${object.chart} charts are not written to XLSX; retain the JSON workbook.`,
    };
  const options = object.chartOptions ?? {};
  if (options.includedRows !== undefined)
    return {
      reason: `${label}: a chart with a row filter is not written to XLSX because Excel would plot every row; retain the JSON workbook.`,
    };
  let range;
  try {
    range = parseRangeAddress(object.range);
  } catch {
    return { reason: `${label}: the chart source range is not valid.` };
  }
  const headers = object.headers === true,
    hasCategories = range.lastCol > range.firstCol,
    firstValueCol = range.firstCol + (hasCategories ? 1 : 0),
    firstDataRow = range.firstRow + (headers ? 1 : 0),
    pointCount = range.lastRow - firstDataRow + 1;
  if (pointCount < 1)
    return { reason: `${label}: the chart has no data rows to write.` };
  const read = (row, col) =>
    getValue(sheet.id, `${columnIndexToLetters(col)}${row + 1}`);
  const series = [];
  for (let col = firstValueCol; col <= range.lastCol; col++) {
    const option = options.series?.find((entry) => entry.column === col + 1);
    if (options.series !== undefined && !option) continue;
    const headerValue = headers ? read(range.firstRow, col) : undefined;
    series.push({
      col,
      index: col - firstValueCol,
      kind:
        option?.kind ??
        (object.chart === "combo" && col > firstValueCol ? "line" : "column"),
      name: option?.name ?? String(headerValue ?? columnIndexToLetters(col)),
      fromHeader: option?.name === undefined && headers,
    });
  }
  if (!series.length)
    return { reason: `${label}: the chart has no value series to write.` };
  if (["pie", "donut"].includes(object.chart) && series.length !== 1)
    return {
      reason: `${label}: a ${object.chart} chart needs exactly one series; it is not written to XLSX.`,
    };
  if (object.chart === "bubble" && (!hasCategories || series.length !== 2))
    return {
      reason: `${label}: a bubble chart needs an X column followed by exactly two series (Y values, then sizes); it is not written to XLSX.`,
    };
  const refTo = (col, firstRow, lastRow) =>
    absoluteRef(sheet.name, col, firstRow, col, lastRow);
  const valueNumbers = (col) => {
    const values = [];
    for (let row = firstDataRow; row <= range.lastRow; row++)
      values.push(read(row, col));
    return values;
  };
  const categoryValues = hasCategories ? valueNumbers(range.firstCol) : [];
  const categoriesAreNumbers =
    categoryValues.some((value) => typeof value == "number") &&
    categoryValues.every(
      (value) =>
        value === null ||
        value === "" ||
        value === undefined ||
        typeof value == "number",
    );
  const categoryFormula = hasCategories
    ? refTo(range.firstCol, firstDataRow, range.lastRow)
    : undefined;
  const categoryXml = (tag) =>
    hasCategories
      ? categoriesAreNumbers || tag === "xVal"
        ? `<c:${tag}><c:numRef><c:f>${xmlText(categoryFormula)}</c:f>${numberCache(categoryValues)}</c:numRef></c:${tag}>`
        : `<c:${tag}><c:strRef><c:f>${xmlText(categoryFormula)}</c:f>${stringCache(categoryValues.map((value) => (value === null ? "" : String(value))))}</c:strRef></c:${tag}>`
      : "";
  if (
    object.chart === "bubble" &&
    !categoryValues.every((value) => typeof value == "number")
  )
    return {
      reason: `${label}: bubble X values must all be numbers; it is not written to XLSX.`,
    };
  const nameXml = (entry) =>
    entry.fromHeader
      ? `<c:tx><c:strRef><c:f>${xmlText(refTo(entry.col, range.firstRow, range.firstRow))}</c:f>${stringCache([entry.name])}</c:strRef></c:tx>`
      : `<c:tx><c:v>${xmlText(entry.name)}</c:v></c:tx>`;
  const valuesXml = (entry, tag = "val") =>
    `<c:${tag}><c:numRef><c:f>${xmlText(refTo(entry.col, firstDataRow, range.lastRow))}</c:f>${numberCache(valueNumbers(entry.col))}</c:numRef></c:${tag}>`;
  let order = 0;
  const seriesXml = (entry, kind) => {
    const head = `<c:idx val="${entry.index}"/><c:order val="${order++}"/>${nameXml(entry)}`;
    if (kind === "bar")
      return `<c:ser>${head}<c:invertIfNegative val="0"/>${categoryXml("cat")}${valuesXml(entry)}</c:ser>`;
    if (kind === "line")
      return `<c:ser>${head}${categoryXml("cat")}${valuesXml(entry)}<c:smooth val="0"/></c:ser>`;
    if (kind === "scatter")
      return `<c:ser>${head}<c:spPr><a:ln w="19050"><a:noFill/></a:ln></c:spPr><c:marker><c:symbol val="circle"/><c:size val="6"/></c:marker>${categoryXml("xVal")}${valuesXml(entry, "yVal")}<c:smooth val="0"/></c:ser>`;
    if (kind === "radar")
      return `<c:ser>${head}<c:marker><c:symbol val="circle"/><c:size val="5"/></c:marker>${categoryXml("cat")}${valuesXml(entry)}</c:ser>`;
    return `<c:ser>${head}${categoryXml("cat")}${valuesXml(entry)}</c:ser>`;
  };
  const axisIds = ['<c:axId val="50010"/>', '<c:axId val="50020"/>'].join("");
  const stacked = stackedWriteKinds[object.chart],
    isBubble = object.chart === "bubble",
    isScatter = object.chart === "scatter" || isBubble,
    isHorizontal = object.chart === "bar" || stacked?.dir === "bar",
    isPercent = stacked?.grouping === "percentStacked",
    isPie = ["pie", "donut"].includes(object.chart);
  let plot = "";
  if (stacked)
    plot =
      stacked.element === "barChart"
        ? `<c:barChart><c:barDir val="${stacked.dir}"/><c:grouping val="${stacked.grouping}"/><c:varyColors val="0"/>${series.map((entry) => seriesXml(entry, "bar")).join("")}<c:gapWidth val="150"/><c:overlap val="100"/>${axisIds}</c:barChart>`
        : `<c:areaChart><c:grouping val="${stacked.grouping}"/><c:varyColors val="0"/>${series.map((entry) => seriesXml(entry, "area")).join("")}${axisIds}</c:areaChart>`;
  else if (object.chart === "radar")
    plot = `<c:radarChart><c:radarStyle val="marker"/><c:varyColors val="0"/>${series.map((entry) => seriesXml(entry, "radar")).join("")}${axisIds}</c:radarChart>`;
  else if (isBubble) {
    const [yEntry, sizeEntry] = series;
    plot = `<c:bubbleChart><c:varyColors val="0"/><c:ser><c:idx val="0"/><c:order val="0"/>${nameXml(yEntry)}<c:invertIfNegative val="0"/>${categoryXml("xVal")}${valuesXml(yEntry, "yVal")}${valuesXml(sizeEntry, "bubbleSize")}<c:bubble3D val="0"/></c:ser><c:bubbleScale val="100"/><c:showNegBubbles val="0"/>${axisIds}</c:bubbleChart>`;
  } else if (object.chart === "column" || isHorizontal)
    plot = `<c:barChart><c:barDir val="${isHorizontal ? "bar" : "col"}"/><c:grouping val="clustered"/><c:varyColors val="0"/>${series.map((entry) => seriesXml(entry, "bar")).join("")}<c:gapWidth val="150"/>${axisIds}</c:barChart>`;
  else if (object.chart === "line")
    plot = `<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>${series.map((entry) => seriesXml(entry, "line")).join("")}<c:marker val="1"/>${axisIds}</c:lineChart>`;
  else if (object.chart === "area")
    plot = `<c:areaChart><c:grouping val="standard"/><c:varyColors val="0"/>${series.map((entry) => seriesXml(entry, "area")).join("")}${axisIds}</c:areaChart>`;
  else if (isPie)
    plot =
      object.chart === "pie"
        ? `<c:pieChart><c:varyColors val="1"/>${seriesXml(series[0], "pie")}<c:firstSliceAng val="0"/></c:pieChart>`
        : `<c:doughnutChart><c:varyColors val="1"/>${seriesXml(series[0], "pie")}<c:firstSliceAng val="0"/><c:holeSize val="50"/></c:doughnutChart>`;
  else if (isScatter)
    plot = `<c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="0"/>${series.map((entry) => seriesXml(entry, "scatter")).join("")}${axisIds}</c:scatterChart>`;
  else {
    const columns = series.filter((entry) => entry.kind !== "line"),
      lines = series.filter((entry) => entry.kind === "line");
    plot =
      (columns.length
        ? `<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>${columns.map((entry) => seriesXml(entry, "bar")).join("")}<c:gapWidth val="150"/>${axisIds}</c:barChart>`
        : "") +
      (lines.length
        ? `<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>${lines.map((entry) => seriesXml(entry, "line")).join("")}<c:marker val="1"/>${axisIds}</c:lineChart>`
        : "");
  }
  const scaling = (scale) =>
    `<c:scaling>${scale === "log" ? '<c:logBase val="10"/>' : ""}<c:orientation val="minMax"/></c:scaling>`;
  let axes = "";
  if (isScatter)
    axes = `<c:valAx><c:axId val="50010"/>${scaling(options.xScale)}<c:delete val="0"/><c:axPos val="b"/>${titleXml(options.xTitle)}<c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="50020"/><c:crosses val="autoZero"/><c:crossBetween val="midCat"/></c:valAx><c:valAx><c:axId val="50020"/>${scaling(options.yScale)}<c:delete val="0"/><c:axPos val="l"/><c:majorGridlines/>${titleXml(options.yTitle)}<c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="50010"/><c:crosses val="autoZero"/><c:crossBetween val="midCat"/></c:valAx>`;
  else if (!isPie)
    axes = `<c:catAx><c:axId val="50010"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="${isHorizontal ? "l" : "b"}"/>${titleXml(options.xTitle)}<c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="50020"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx><c:valAx><c:axId val="50020"/>${scaling(options.yScale)}<c:delete val="0"/><c:axPos val="${isHorizontal ? "b" : "l"}"/><c:majorGridlines/>${titleXml(options.yTitle)}${isPercent ? '<c:numFmt formatCode="0%" sourceLinked="0"/>' : '<c:numFmt formatCode="General" sourceLinked="1"/>'}<c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="50010"/><c:crosses val="autoZero"/><c:crossBetween val="between"/></c:valAx>`;
  const legend =
    options.showLegend === false
      ? ""
      : '<c:legend><c:legendPos val="r"/><c:overlay val="0"/></c:legend>';
  const frame = `${object.fill ? `<c:spPr>${solidFill(object.fill)}<a:ln w="9525">${object.stroke ? solidFill(object.stroke) : "<a:noFill/>"}</a:ln></c:spPr>` : ""}`;
  const xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<c:chartSpace xmlns:c="${chartNamespace}" xmlns:a="${drawingMainNamespace}" xmlns:r="${officeRelationships}"><c:roundedCorners val="0"/><c:chart>${titleXml(object.label, 1400)}<c:autoTitleDeleted val="${object.label ? 0 : 1}"/><c:plotArea><c:layout/>${plot}${axes}</c:plotArea>${legend}<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart>${frame}</c:chartSpace>`;
  const partial = [];
  options.units &&
    partial.push(
      `${label}: the chart units label is not written to XLSX; axis titles, scales and series are.`,
    );
  return { xml, partial };
}

/* ------------------------------------------------------------------ */
/* Shapes: export                                                      */
/* ------------------------------------------------------------------ */

const presetForShape = {
  rectangle: "rect",
  ellipse: "ellipse",
  arrow: "rightArrow",
  text: "rect",
};

function buildShapeXml(object, drawingId, widthEmu, heightEmu) {
  const textBox = object.shape === "text";
  return `<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="${drawingId}" name="${xmlText(object.label || `Shape ${drawingId}`)}"/><xdr:cNvSpPr${textBox ? ' txBox="1"' : ""}/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${widthEmu}" cy="${heightEmu}"/></a:xfrm><a:prstGeom prst="${presetForShape[object.shape] ?? "rect"}"><a:avLst/></a:prstGeom>${solidFill(object.fill)}<a:ln w="12700">${solidFill(object.stroke)}</a:ln></xdr:spPr><xdr:txBody><a:bodyPr vertOverflow="clip" horzOverflow="clip" rtlCol="0" anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="ctr"/>${
    object.label
      ? `<a:r><a:rPr lang="en-US" sz="1100"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:rPr><a:t>${xmlText(object.label)}</a:t></a:r>`
      : '<a:endParaRPr lang="en-US" sz="1100"/>'
  }</a:p></xdr:txBody></xdr:sp>`;
}

/* ------------------------------------------------------------------ */
/* Export: one pass over the finished package                          */
/* ------------------------------------------------------------------ */

/**
 * Adds outline groups, dynamic-array metadata, charts and shapes to a package written by the XLSX
 * writer.
 *
 * @param entries  Unzipped package, changed in place.
 * @param context.sheets  Application sheets, in workbook order.
 * @param context.getValue  `(sheetId, address) => value` from the calculated workbook.
 * @param context.dynamicArrays  `Map<sheetIndex, [{ address }]>` of anchors written with `cm`.
 * @returns Warnings for what could not be written.
 */
function addExtendedPartsToPackage(entries, context) {
  const warnings = [];
  let needsMetadata = false;
  const newOverrides = [];
  context.sheets.forEach((sheet, sheetIndex) => {
    const sheetPath = `xl/worksheets/sheet${sheetIndex + 1}.xml`;
    if (!entries[sheetPath]) return;
    let sheetXml = strFromU8(entries[sheetPath]),
      changed = false;
    // Outline groups.
    const layout = context.outlines[sheetIndex];
    if (layout?.hasGroups && !layout.skipped) {
      sheetXml = applyOutlineToSheetXml(
        sheetXml,
        layout,
        defaultColumnWidthOf(sheet) / 7,
      );
      changed = true;
    }
    // Dynamic-array anchors.
    const anchors = context.dynamicArrays.get(sheetIndex) ?? [];
    if (anchors.length) {
      for (const { address } of anchors)
        sheetXml = sheetXml.replace(
          new RegExp(`<c r="${address}"(?=[\\s>/])`),
          `<c r="${address}" cm="1"`,
        );
      needsMetadata = true;
      changed = true;
    }
    // Charts and shapes.
    const objects = (sheet.objects ?? []).filter(
      (object) => object.kind !== "picture",
    );
    if (objects.length) {
      const written = addDrawingObjects(entries, sheet, sheetPath, objects, {
        getValue: context.getValue,
        warnings,
        newOverrides,
      });
      written && (sheetXml = written(sheetXml));
      changed = true;
    }
    changed && (entries[sheetPath] = strToU8(sheetXml));
  });
  if (needsMetadata) {
    entries["xl/metadata.xml"] = strToU8(dynamicArrayMetadataXml);
    newOverrides.push([
      "/xl/metadata.xml",
      "application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml",
    ]);
    addRelationship(
      entries,
      "xl/_rels/workbook.xml.rels",
      "rIdLgMetadata",
      `${officeRelationships}/sheetMetadata`,
      "metadata.xml",
    );
  }
  newOverrides.length && addContentTypeOverrides(entries, newOverrides);
  return warnings;
}

/**
 * Adds the chart and shape anchors of one sheet to its drawing part (creating the part when the
 * sheet has no pictures). Returns a function that links a new drawing into the worksheet XML, or
 * undefined when nothing needed linking.
 */
function addDrawingObjects(entries, sheet, sheetPath, objects, context) {
  const sheetRelationshipsPath = `xl/worksheets/_rels/${sheetPath.split("/").pop()}.rels`;
  const sheetRelationships = entries[sheetRelationshipsPath]
    ? strFromU8(entries[sheetRelationshipsPath])
    : "";
  const existingRelationship = [
    ...sheetRelationships.matchAll(/<Relationship\b[^>]*\/>/g),
  ].find(
    (match) =>
      getXmlAttribute(match[0], "Type") === `${officeRelationships}/drawing`,
  );
  let drawingPath,
    drawingXml,
    isNew = false;
  if (existingRelationship) {
    const target = getXmlAttribute(existingRelationship[0], "Target");
    drawingPath = `xl/drawings/${decodeXmlEntities(target).split("/").pop()}`;
    drawingXml = strFromU8(entries[drawingPath]);
    if (
      !drawingXml.includes('xmlns:xdr="') ||
      !drawingXml.includes('xmlns:a="')
    ) {
      context.warnings.push(
        `${sheet.name}: charts and shapes could not be added to the existing drawing part and were not written.`,
      );
      return undefined;
    }
  } else {
    isNew = true;
    drawingPath = `xl/drawings/drawing${nextFreePartNumber(entries, /^xl\/drawings\/drawing(\d+)\.xml$/)}.xml`;
    drawingXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<xdr:wsDr xmlns:xdr="${spreadsheetDrawingNamespace}" xmlns:a="${drawingMainNamespace}"></xdr:wsDr>`;
  }
  const drawingRelationshipsPath = `xl/drawings/_rels/${drawingPath.split("/").pop()}.rels`;
  let nextId =
    Math.max(
      0,
      ...[...drawingXml.matchAll(/<xdr:cNvPr\b[^>]*\bid="(\d+)"/g)].map(
        (match) => Number(match[1]),
      ),
    ) + 1;
  // `editAs` is only valid on two-cell anchors; the picture writer adds it to one-cell ones.
  drawingXml = drawingXml.replace(
    /<xdr:oneCellAnchor\s+editAs="[^"]*">/g,
    "<xdr:oneCellAnchor>",
  );
  const anchors = [];
  for (const object of objects) {
    const block = anchorBlock(sheet, object),
      drawingId = nextId;
    if (object.kind === "chart") {
      const chart = buildChartPart(sheet, object, context.getValue);
      if (!chart.xml) {
        context.warnings.push(chart.reason);
        continue;
      }
      context.warnings.push(...chart.partial);
      const chartNumber = nextFreePartNumber(
          entries,
          /^xl\/charts\/chart(\d+)\.xml$/,
        ),
        chartPath = `xl/charts/chart${chartNumber}.xml`,
        relationshipId = `rIdLgChart${chartNumber}`;
      entries[chartPath] = strToU8(chart.xml);
      context.newOverrides.push([
        `/${chartPath}`,
        "application/vnd.openxmlformats-officedocument.drawingml.chart+xml",
      ]);
      addRelationship(
        entries,
        drawingRelationshipsPath,
        relationshipId,
        `${officeRelationships}/chart`,
        `../charts/chart${chartNumber}.xml`,
      );
      const description = object.chartOptions?.altText
        ? ` descr="${xmlText(object.chartOptions.altText)}"`
        : "";
      anchors.push(
        block.wrap(
          `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${drawingId}" name="${xmlText(object.label || `Chart ${drawingId}`)}"${description}/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="${chartNamespace}"><c:chart xmlns:c="${chartNamespace}" xmlns:r="${officeRelationships}" r:id="${relationshipId}"/></a:graphicData></a:graphic></xdr:graphicFrame>`,
        ),
      );
    } else if (object.kind === "shape")
      anchors.push(
        block.wrap(
          buildShapeXml(object, drawingId, block.widthEmu, block.heightEmu),
        ),
      );
    else continue;
    nextId++;
  }
  if (!anchors.length) return undefined;
  drawingXml = drawingXml.replace(
    /<\/xdr:wsDr>\s*$/,
    () => `${anchors.join("")}</xdr:wsDr>`,
  );
  entries[drawingPath] = strToU8(drawingXml);
  if (!isNew) return undefined;
  context.newOverrides.push([
    `/${drawingPath}`,
    "application/vnd.openxmlformats-officedocument.drawing+xml",
  ]);
  addRelationship(
    entries,
    sheetRelationshipsPath,
    "rIdLgDrawing",
    `${officeRelationships}/drawing`,
    `../drawings/${drawingPath.split("/").pop()}`,
  );
  return (sheetXml) =>
    sheetXml.replace(
      /<(?:legacyDrawing|legacyDrawingHF|drawingHF|picture|oleObjects|controls|webPublishItems|tableParts|extLst)\b|<\/worksheet>/,
      (anchor) =>
        `<drawing xmlns:r="${officeRelationships}" r:id="rIdLgDrawing"/>${anchor}`,
    );
}

/* ------------------------------------------------------------------ */
/* Import: drawings                                                    */
/* ------------------------------------------------------------------ */

function parseXmlTree(bytes) {
  const root = { local: "#document", attributes: {}, children: [], text: "" },
    stack = [root];
  parseXmlPartStrict(
    bytes,
    (tag) => {
      const attributes = {};
      for (const attribute of Object.values(tag.attributes))
        attributes[attribute.local] ??= attribute.value;
      const node = { local: tag.local, attributes, children: [], text: "" };
      stack.at(-1).children.push(node);
      stack.push(node);
    },
    () => {
      stack.pop();
    },
    (text) => {
      stack.at(-1).text += text;
    },
  );
  return root;
}
const childOf = (node, ...names) => {
  let current = node;
  for (const name of names) {
    current = current?.children.find((child) => child.local === name);
    if (!current) return undefined;
  }
  return current;
};
const childrenOf = (node, name) =>
  node?.children.filter((child) => child.local === name) ?? [];
const descendants = (node, name, found = []) => {
  for (const child of node?.children ?? []) {
    child.local === name && found.push(child);
    descendants(child, name, found);
  }
  return found;
};
const textOf = (node) =>
  node ? node.text + node.children.map(textOf).join("") : "";
const attributeOf = (node, name) => node?.attributes[name];

const lettersToIndex = (letters) =>
  [...letters.toUpperCase()].reduce(
    (total, letter) => total * 26 + letter.charCodeAt(0) - 64,
    0,
  ) - 1;

function parseSheetReference(formula) {
  const match =
    /^(?:'((?:[^']|'')+)'|([^'!:]+))!\$?([A-Za-z]{1,3})\$?(\d+)(?::\$?([A-Za-z]{1,3})\$?(\d+))?$/.exec(
      (formula ?? "").trim(),
    );
  if (!match) return undefined;
  const firstCol = lettersToIndex(match[3]),
    firstRow = Number(match[4]) - 1;
  return {
    sheet: (match[1] ?? match[2]).replace(/''/g, "'"),
    firstCol,
    firstRow,
    lastCol: match[5] ? lettersToIndex(match[5]) : firstCol,
    lastRow: match[6] ? Number(match[6]) - 1 : firstRow,
  };
}

function readCachedStrings(referenceNode) {
  const cache =
    childOf(referenceNode, "strCache") ?? childOf(referenceNode, "numCache");
  return childrenOf(cache, "pt").map((point) => textOf(childOf(point, "v")));
}

function readTitleText(titleNode) {
  if (!titleNode) return undefined;
  const rich = childOf(titleNode, "tx", "rich");
  if (rich)
    return descendants(rich, "p")
      .map((paragraph) =>
        descendants(paragraph, "t")
          .map((run) => run.text)
          .join(""),
      )
      .join("\n");
  const cached = readCachedStrings(childOf(titleNode, "tx", "strRef"));
  return cached.length ? cached.join("") : undefined;
}

const chartGroupNames = new Set([
  "barChart",
  "bar3DChart",
  "lineChart",
  "line3DChart",
  "areaChart",
  "area3DChart",
  "pieChart",
  "pie3DChart",
  "doughnutChart",
  "ofPieChart",
  "scatterChart",
  "bubbleChart",
  "radarChart",
  "stockChart",
  "surfaceChart",
  "surface3DChart",
]);
const stackedKindNames = new Set([
  "stackedColumn",
  "stackedBar",
  "stackedArea",
  "percentColumn",
  "percentBar",
  "percentArea",
]);
const describeGroup = (name) =>
  name.replace(/Chart$/, "").replace(/3D$/, " 3-D");

const hexOf = (node) => {
  const color = childOf(node, "solidFill", "srgbClr");
  return color && /^[0-9a-f]{6}$/i.test(attributeOf(color, "val") ?? "")
    ? `#${attributeOf(color, "val").toUpperCase()}`
    : undefined;
};

/**
 * Reads one DrawingML chart part into the application's chart model, or says why it cannot be
 * represented. The model draws a chart from one rectangle of its own sheet (categories in the
 * first column, one series per other column), so charts built from other layouts are skipped.
 */
function readChartPart(chartSpace, sheetName, title) {
  const chart = childOf(chartSpace, "chart"),
    plotArea = childOf(chart, "plotArea");
  if (!plotArea)
    return { reason: `${title}: the chart part has no plot area.` };
  const groups = plotArea.children.filter((child) =>
    chartGroupNames.has(child.local),
  );
  if (!groups.length)
    return { reason: `${title}: the chart has no supported plot.` };
  const unsupported = groups.find(
    (group) =>
      ![
        "barChart",
        "lineChart",
        "areaChart",
        "pieChart",
        "doughnutChart",
        "scatterChart",
        "bubbleChart",
        "radarChart",
      ].includes(group.local),
  );
  if (unsupported)
    return {
      reason: `${title}: ${describeGroup(unsupported.local)} charts are not imported; the original file keeps them.`,
    };
  const notes = [];
  let kind,
    seriesKinds = new Map();
  const groupNames = groups.map((group) => group.local);
  const barDirection = (group) =>
    attributeOf(childOf(group, "barDir"), "val") ?? "col";
  const groupingOf = (group) =>
    attributeOf(childOf(group, "grouping"), "val") ?? "standard";
  if (groups.length === 1) {
    const only = groups[0],
      grouping = groupingOf(only),
      stackedKind = ["stacked", "percentStacked"].includes(grouping)
        ? grouping === "stacked"
          ? "stacked"
          : "percent"
        : undefined;
    if (only.local === "barChart")
      kind = stackedKind
        ? `${stackedKind}${barDirection(only) === "bar" ? "Bar" : "Column"}`
        : barDirection(only) === "bar"
          ? "bar"
          : "column";
    else if (only.local === "areaChart")
      kind = stackedKind ? `${stackedKind}Area` : "area";
    else
      kind =
        {
          lineChart: "line",
          pieChart: "pie",
          doughnutChart: "donut",
          radarChart: "radar",
          bubbleChart: "bubble",
        }[only.local] ?? "scatter";
  } else if (
    groups.length === 2 &&
    groupNames.includes("barChart") &&
    groupNames.includes("lineChart") &&
    barDirection(groups.find((group) => group.local === "barChart")) === "col"
  ) {
    kind = "combo";
    const axisIds = (group) =>
      childrenOf(group, "axId").map((axis) => attributeOf(axis, "val"));
    axisIds(groups[0]).join() !== axisIds(groups[1]).join() &&
      notes.push(
        `${title}: the line series use a secondary axis in Excel; they are imported on the shared axis.`,
      );
  } else
    return {
      reason: `${title}: this combination of chart types is not imported; the original file keeps it.`,
    };
  for (const group of groups) {
    const grouping = groupingOf(group);
    ["stacked", "percentStacked"].includes(grouping) &&
      kind !== "radar" &&
      !stackedKindNames.has(kind) &&
      notes.push(
        `${title}: ${grouping} ${describeGroup(group.local)} series are imported unstacked; only stacked column, bar and area charts are kept stacked.`,
      );
  }
  const series = [];
  for (const group of groups)
    for (const serie of childrenOf(group, "ser"))
      series.push({ node: serie, group: group.local });
  if (kind === "bubble") {
    // The model's bubble convention: an X column, then one Y series, then one size series.
    if (series.length !== 1)
      return {
        reason: `${title}: a bubble chart with ${series.length} series is not imported; charts here draw one Y series and one size series.`,
      };
    if (!childOf(series[0].node, "xVal") || !childOf(series[0].node, "bubbleSize"))
      return {
        reason: `${title}: the bubble series has no X values or sizes and was not imported.`,
      };
    series.push({ ...series[0], valueTag: "bubbleSize", isSize: true });
    series[0].valueTag = "yVal";
  }
  if (!series.length || series.length > 20)
    return {
      reason: `${title}: the chart needs between 1 and 20 series to be imported.`,
    };
  const entries = [];
  for (const { node, group, valueTag, isSize } of series) {
    const isScatter = kind === "scatter" || kind === "bubble";
    const valueNode = childOf(node, valueTag ?? (isScatter ? "yVal" : "val")),
      categoryNode = childOf(node, isScatter ? "xVal" : "cat");
    const valueRef = parseSheetReference(
      textOf(childOf(valueNode, "numRef", "f")),
    );
    if (!valueRef)
      return {
        reason: `${title}: a series is not backed by a worksheet range and was not imported.`,
      };
    if (valueRef.sheet.toLowerCase() !== sheetName.toLowerCase())
      return {
        reason: `${title}: a series reads from another worksheet (${valueRef.sheet}); charts here plot their own sheet.`,
      };
    if (valueRef.firstCol !== valueRef.lastCol)
      return {
        reason: `${title}: a series reads across a row; only column series are imported.`,
      };
    let categoryRef;
    if (categoryNode) {
      categoryRef = parseSheetReference(
        textOf(
          childOf(categoryNode, "strRef", "f") ??
            childOf(categoryNode, "numRef", "f"),
        ),
      );
      if (!categoryRef)
        return {
          reason: `${title}: the categories are not a plain worksheet range and were not imported.`,
        };
      if (
        categoryRef.sheet.toLowerCase() !== sheetName.toLowerCase() ||
        categoryRef.firstCol !== categoryRef.lastCol
      )
        return {
          reason: `${title}: the categories must be one column of the chart's own sheet.`,
        };
    }
    const nameNode = isSize ? undefined : childOf(node, "tx");
    const nameRef = parseSheetReference(
      textOf(childOf(nameNode, "strRef", "f")),
    );
    entries.push({
      group,
      valueRef,
      categoryRef,
      nameRef,
      nameText:
        nameRef || childOf(nameNode, "strRef")
          ? readCachedStrings(childOf(nameNode, "strRef")).join("")
          : textOf(childOf(nameNode, "v")),
    });
  }
  const rowsMatch = entries.every(
    (entry) =>
      entry.valueRef.firstRow === entries[0].valueRef.firstRow &&
      entry.valueRef.lastRow === entries[0].valueRef.lastRow &&
      (!entry.categoryRef ||
        (entry.categoryRef.firstRow === entries[0].valueRef.firstRow &&
          entry.categoryRef.lastRow === entries[0].valueRef.lastRow)),
  );
  if (!rowsMatch)
    return {
      reason: `${title}: the series do not share the same rows, so they cannot be drawn from one source range.`,
    };
  const categoryColumns = new Set(
    entries
      .filter((entry) => entry.categoryRef)
      .map((entry) => entry.categoryRef.firstCol),
  );
  if (
    categoryColumns.size > 1 ||
    (categoryColumns.size && entries.some((entry) => !entry.categoryRef))
  )
    return {
      reason: `${title}: the series use different category columns and were not imported.`,
    };
  const categoryColumn = categoryColumns.size
    ? [...categoryColumns][0]
    : undefined;
  const valueColumns = entries.map((entry) => entry.valueRef.firstCol);
  if (new Set(valueColumns).size !== valueColumns.length)
    return {
      reason: `${title}: two series read the same column and were not imported.`,
    };
  if (
    categoryColumn !== undefined &&
    valueColumns.some((column) => column <= categoryColumn)
  )
    return {
      reason: `${title}: a series sits left of the category column and was not imported.`,
    };
  if (categoryColumn === undefined && entries.length > 1)
    return {
      reason: `${title}: several series without shared categories were not imported.`,
    };
  if (["scatter", "bubble"].includes(kind) && categoryColumn === undefined)
    return { reason: `${title}: the ${kind} chart has no X values.` };
  if (kind === "bubble" && valueColumns[0] > valueColumns[1])
    return {
      reason: `${title}: the bubble sizes sit left of the Y values, but charts here read the Y column first and the size column second; it was not imported.`,
    };
  if (["pie", "donut"].includes(kind) && entries.length !== 1)
    return { reason: `${title}: a ${kind} chart needs exactly one series.` };
  const dataFirstRow = entries[0].valueRef.firstRow,
    dataLastRow = entries[0].valueRef.lastRow;
  const isHeaderRef = (entry) =>
    entry.nameRef &&
    entry.nameRef.firstCol === entry.valueRef.firstCol &&
    entry.nameRef.lastCol === entry.nameRef.firstCol &&
    entry.nameRef.firstRow === dataFirstRow - 1 &&
    entry.nameRef.lastRow === dataFirstRow - 1;
  const headers = dataFirstRow > 0 && entries.some(isHeaderRef);
  const firstCol = categoryColumn ?? Math.min(...valueColumns),
    lastCol = Math.max(...valueColumns),
    firstRow = headers ? dataFirstRow - 1 : dataFirstRow;
  const firstValueCol = categoryColumn === undefined ? firstCol : firstCol + 1;
  if (lastCol - firstValueCol + 1 > 20)
    return {
      reason: `${title}: the chart spans more than 20 value columns and was not imported.`,
    };
  const cellCount = (dataLastRow - firstRow + 1) * (lastCol - firstCol + 1);
  if (cellCount > 500)
    return {
      reason: `${title}: the source range has ${cellCount} cells; charts here plot at most 500.`,
    };
  const seriesOptions = [],
    sortedEntries = entries
      .map((entry, position) => ({ entry, position }))
      .sort(
        (left, right) =>
          left.entry.valueRef.firstCol - right.entry.valueRef.firstCol,
      );
  let needSeriesOptions =
    new Set(valueColumns).size !== lastCol - firstValueCol + 1 ||
    kind === "combo";
  for (const { entry } of sortedEntries) {
    const option = { column: entry.valueRef.firstCol + 1 };
    const defaultName = columnIndexToLetters(entry.valueRef.firstCol);
    if (
      !(headers && isHeaderRef(entry)) &&
      entry.nameText.trim() &&
      !(!headers && entry.nameText === defaultName)
    ) {
      option.name = entry.nameText.slice(0, 200);
      needSeriesOptions = true;
    }
    kind === "combo" &&
      (option.kind = entry.group === "lineChart" ? "line" : "column");
    seriesOptions.push(option);
  }
  const axisTitle = (axis) => readTitleText(childOf(axis, "title"));
  const axes = [
    ...childrenOf(plotArea, "catAx"),
    ...childrenOf(plotArea, "dateAx"),
    ...childrenOf(plotArea, "valAx"),
  ];
  const catAxis = axes.find((axis) => axis.local !== "valAx"),
    valueAxes = axes.filter((axis) => axis.local === "valAx");
  const chartOptions = {};
  const scaleOf = (axis) =>
    childOf(axis, "scaling", "logBase") ? "log" : undefined;
  if (kind === "scatter" || kind === "bubble") {
    const xAxis =
        valueAxes.find(
          (axis) => attributeOf(childOf(axis, "axPos"), "val") === "b",
        ) ?? valueAxes[0],
      yAxis = valueAxes.find((axis) => axis !== xAxis) ?? valueAxes[1];
    axisTitle(xAxis) && (chartOptions.xTitle = axisTitle(xAxis));
    axisTitle(yAxis) && (chartOptions.yTitle = axisTitle(yAxis));
    scaleOf(xAxis) && (chartOptions.xScale = "log");
    scaleOf(yAxis) && (chartOptions.yScale = "log");
  } else if (!["pie", "donut"].includes(kind)) {
    axisTitle(catAxis) && (chartOptions.xTitle = axisTitle(catAxis));
    axisTitle(valueAxes[0]) && (chartOptions.yTitle = axisTitle(valueAxes[0]));
    scaleOf(valueAxes[0]) && (chartOptions.yScale = "log");
  }
  for (const key of ["xTitle", "yTitle"])
    chartOptions[key] && (chartOptions[key] = chartOptions[key].slice(0, 200));
  !childOf(chart, "legend") && (chartOptions.showLegend = false);
  needSeriesOptions && (chartOptions.series = seriesOptions);
  const frameFill = hexOf(childOf(chartSpace, "spPr")),
    frameStroke = hexOf(childOf(chartSpace, "spPr", "ln"));
  const range = `${columnIndexToLetters(firstCol)}${firstRow + 1}:${columnIndexToLetters(lastCol)}${dataLastRow + 1}`;
  notes.length === 0 &&
    descendants(plotArea, "trendline").length &&
    notes.push(`${title}: trendlines are not imported.`);
  return {
    object: {
      kind: "chart",
      chart: kind,
      range,
      headers,
      ...(Object.keys(chartOptions).length ? { chartOptions } : {}),
      fill: frameFill ?? "#FFFFFF",
      stroke: frameStroke ?? "#BFBFBF",
    },
    notes: [
      ...notes,
      `${title}: imported with its type, source range, titles, scales and legend. Excel chart formatting (series colors, data labels, number formats and fonts) was not kept.`,
    ],
  };
}

const shapeForPreset = {
  rect: "rectangle",
  roundRect: "rectangle",
  ellipse: "ellipse",
  rightArrow: "arrow",
};

function readShape(node, title) {
  const properties = childOf(node, "spPr"),
    preset = attributeOf(childOf(properties, "prstGeom"), "prst"),
    isTextBox = attributeOf(childOf(node, "nvSpPr", "cNvSpPr"), "txBox");
  const shape =
    isTextBox === "1" || isTextBox === "true" ? "text" : shapeForPreset[preset];
  if (!shape)
    return {
      reason: `${title}: ${preset ?? "this"} shape is not imported; the original file keeps it.`,
    };
  const label = descendants(childOf(node, "txBody"), "p")
    .map((paragraph) =>
      descendants(paragraph, "t")
        .map((run) => run.text)
        .join(""),
    )
    .join("\n")
    .slice(0, 500);
  return {
    object: {
      kind: "shape",
      shape,
      label,
      fill: hexOf(properties) ?? "#E2EFDA",
      stroke: hexOf(childOf(properties, "ln")) ?? "#548235",
    },
  };
}

function readAnchorPlacement(anchorNode, sheetRecord) {
  const emu = (node, name) => Number(textOf(childOf(node, name)));
  const sizeBetween = (axis, fromIndex, fromOffset, toIndex, toOffset) => {
    let total = -fromOffset;
    for (let index = fromIndex; index < toIndex; index++)
      total += axisSize(sheetRecord, axis, index);
    return total + toOffset;
  };
  const from = childOf(anchorNode, "from");
  let column, row, offsetX, offsetY, width, height;
  if (anchorNode.local === "absoluteAnchor") {
    const position = childOf(anchorNode, "pos"),
      extent = childOf(anchorNode, "ext");
    const place = (axis, pixels) => {
      let index = 0,
        remaining = pixels;
      const limit =
        axis === "col" ? workbookLimits.maxCols : workbookLimits.maxRows;
      while (
        index + 1 < limit &&
        remaining >= axisSize(sheetRecord, axis, index)
      ) {
        remaining -= axisSize(sheetRecord, axis, index);
        index++;
      }
      return { index, offset: remaining };
    };
    const left = place("col", Number(attributeOf(position, "x")) / emuPerPixel),
      top = place("row", Number(attributeOf(position, "y")) / emuPerPixel);
    column = left.index;
    row = top.index;
    offsetX = left.offset;
    offsetY = top.offset;
    width = Number(attributeOf(extent, "cx")) / emuPerPixel;
    height = Number(attributeOf(extent, "cy")) / emuPerPixel;
  } else {
    column = emu(from, "col");
    row = emu(from, "row");
    offsetX = emu(from, "colOff") / emuPerPixel;
    offsetY = emu(from, "rowOff") / emuPerPixel;
    if (anchorNode.local === "oneCellAnchor") {
      const extent = childOf(anchorNode, "ext");
      width = Number(attributeOf(extent, "cx")) / emuPerPixel;
      height = Number(attributeOf(extent, "cy")) / emuPerPixel;
    } else {
      const to = childOf(anchorNode, "to");
      width = sizeBetween(
        "col",
        column,
        offsetX,
        emu(to, "col"),
        emu(to, "colOff") / emuPerPixel,
      );
      height = sizeBetween(
        "row",
        row,
        offsetY,
        emu(to, "row"),
        emu(to, "rowOff") / emuPerPixel,
      );
    }
  }
  if (
    ![column, row, offsetX, offsetY, width, height].every(Number.isFinite) ||
    column < 0 ||
    row < 0 ||
    column >= workbookLimits.maxCols ||
    row >= workbookLimits.maxRows
  )
    return undefined;
  const clamp = (value, low, high) => Math.max(low, Math.min(high, value));
  return {
    anchor: `${columnIndexToLetters(column)}${row + 1}`,
    offsetX: clamp(Math.round(offsetX * 100) / 100, -4000, 4000),
    offsetY: clamp(Math.round(offsetY * 100) / 100, -4000, 4000),
    width: clamp(Math.round(width), 24, 4000),
    height: clamp(Math.round(height), 24, 4000),
  };
}

/** What `importSheetDrawingObjects` needs to know about the package. */
const buildDrawingPackageContext = (entries) => ({
  entries,
  relationships: readPackageRelationships(entries),
});

/**
 * Reads the charts and shapes of one worksheet from its drawing part. Pictures are read elsewhere.
 *
 * @param packageContext  `{ entries, relationships }` for the whole package.
 * @param sheetPath  Part path of the worksheet.
 * @param sheetRecord  The application sheet being built (sizes are used to place objects).
 * @returns `{ objects, warnings, chartParts }`; `chartParts` lists the chart parts that became
 *   application charts.
 */
function importSheetDrawingObjects(
  packageContext,
  sheetPath,
  sheetRecord,
  newId,
) {
  const result = {
    objects: [],
    warnings: [],
    chartParts: [],
    drawingPath: "",
  };
  const drawingRelationship = packageContext.relationships.relationships.find(
    (relationship) =>
      relationship.owner === sheetPath &&
      !relationship.external &&
      relationship.type === `${officeRelationships}/drawing`,
  );
  const drawingBytes = drawingRelationship
    ? packageContext.entries[drawingRelationship.target]
    : undefined;
  if (!drawingBytes) return result;
  let tree;
  try {
    tree = parseXmlTree(drawingBytes);
  } catch {
    result.warnings.push(
      `${sheetRecord.name}: the drawing part could not be read; its charts and shapes were not imported.`,
    );
    return result;
  }
  const drawingPath = drawingRelationship.target;
  result.drawingPath = drawingPath;
  const drawingChildren = packageContext.relationships.relationships.filter(
    (relationship) =>
      relationship.owner === drawingPath && !relationship.external,
  );
  let skippedKinds = new Map();
  const skip = (name) =>
    skippedKinds.set(name, (skippedKinds.get(name) ?? 0) + 1);
  let chartNumber = 0,
    shapeNumber = 0;
  let inspectedAnchors = 0;
  for (const anchorNode of childOf(tree, "wsDr")?.children ?? []) {
    if (++inspectedAnchors > maxInspectedAnchors) {
      result.warnings.push(
        `${sheetRecord.name}: drawing objects beyond the ${maxInspectedAnchors.toLocaleString("en-US")}-anchor inspection limit were not imported.`,
      );
      break;
    }
    if (result.objects.length >= maxDrawingObjects) {
      result.warnings.push(
        `${sheetRecord.name}: charts and shapes beyond the ${maxDrawingObjects}-object limit were not imported.`,
      );
      break;
    }
    if (
      !["oneCellAnchor", "twoCellAnchor", "absoluteAnchor"].includes(
        anchorNode.local,
      )
    )
      continue;
    const content = anchorNode.children.find((child) =>
      ["graphicFrame", "sp", "grpSp", "cxnSp", "pic", "contentPart"].includes(
        child.local,
      ),
    );
    if (!content || content.local === "pic") continue;
    if (
      content.local === "grpSp" ||
      content.local === "cxnSp" ||
      content.local === "contentPart"
    ) {
      skip(
        content.local === "grpSp"
          ? "grouped shapes"
          : content.local === "cxnSp"
            ? "connectors"
            : "embedded content",
      );
      continue;
    }
    const placement = readAnchorPlacement(anchorNode, sheetRecord);
    const name = attributeOf(
      childOf(content, "nvGraphicFramePr", "cNvPr") ??
        childOf(content, "nvSpPr", "cNvPr"),
      "name",
    );
    if (!placement) {
      result.warnings.push(
        `${sheetRecord.name}: ${name ?? "a drawing object"} sits outside the supported sheet area and was not imported.`,
      );
      continue;
    }
    if (content.local === "graphicFrame") {
      const chartReference = descendants(content, "chart")[0],
        relationshipId = attributeOf(chartReference, "id");
      if (!chartReference) {
        skip("non-chart graphic frames");
        continue;
      }
      chartNumber++;
      const title = `${sheetRecord.name}: ${name || `Chart ${chartNumber}`}`;
      const target = drawingChildren.find(
        (relationship) =>
          relationship.id === relationshipId &&
          relationship.type === `${officeRelationships}/chart`,
      )?.target;
      if (!target || !packageContext.entries[target]) {
        result.warnings.push(
          `${title}: the chart part is missing and was not imported.`,
        );
        continue;
      }
      let chartSpace;
      try {
        chartSpace = childOf(
          parseXmlTree(packageContext.entries[target]),
          "chartSpace",
        );
      } catch {
        result.warnings.push(
          `${title}: the chart part could not be read and was not imported.`,
        );
        continue;
      }
      const chart = readChartPart(chartSpace, sheetRecord.name, title);
      if (!chart.object) {
        result.warnings.push(chart.reason);
        continue;
      }
      const chartTitle = readTitleText(childOf(chartSpace, "chart", "title"));
      const alt = attributeOf(
        childOf(content, "nvGraphicFramePr", "cNvPr"),
        "descr",
      );
      const options = { ...(chart.object.chartOptions ?? {}) };
      alt && (options.altText = alt.slice(0, 2000));
      result.objects.push({
        id: newId(),
        ...chart.object,
        ...placement,
        label: (chartTitle ?? "").slice(0, 500),
        ...(Object.keys(options).length ? { chartOptions: options } : {}),
      });
      result.chartParts.push(target);
      result.warnings.push(...chart.notes);
    } else {
      shapeNumber++;
      const shape = readShape(
        content,
        `${sheetRecord.name}: ${name || `Shape ${shapeNumber}`}`,
      );
      if (!shape.object) {
        result.warnings.push(shape.reason);
        continue;
      }
      result.objects.push({
        id: newId(),
        ...shape.object,
        ...placement,
        label: shape.object.label,
      });
    }
  }
  for (const [kind, count] of skippedKinds)
    result.warnings.push(
      `${sheetRecord.name}: ${count} ${kind} ${count === 1 ? "was" : "were"} not imported; the original file keeps ${count === 1 ? "it" : "them"}.`,
    );
  return result;
}

/**
 * Updates a part inventory made before import so that parts whose content became application
 * objects are no longer reported as dropped.
 *
 * @param inventory  The `F$` inventory of the source package; changed in place.
 * @param imported.chartParts  Chart parts that became application charts.
 * @param imported.drawingCounts  `Map<drawingPath, { chart, shape }>` of imported objects.
 * @param imported.metadataUsed  True when `xl/metadata.xml` supplied dynamic-array flags.
 */
function markImportedExtendedParts(inventory, imported) {
  for (const part of inventory.parts) {
    if (imported.chartParts.has(part.path)) {
      part.disposition = "flattened";
      part.reason =
        "Imported as a Ledgerglass chart: chart type, source range, titles, scales and legend. Excel formatting such as colors, data labels and fonts is not kept; the original retains the exact part.";
      for (const feature of part.features)
        if (feature.feature === "chart source reference") {
          feature.disposition = "editable";
          feature.reason =
            "The referenced cells are the source range of the imported chart.";
        }
    }
    if (imported.metadataUsed && part.path === "xl/metadata.xml") {
      part.disposition = "flattened";
      part.reason =
        "Read to recognize dynamic-array formulas; the application regenerates its own metadata on export.";
    }
    const counts = imported.drawingCounts.get(part.path);
    if (counts)
      for (const [feature, key] of [
        ["graphicFrame", "chart"],
        ["sp", "shape"],
      ]) {
        let remaining = counts[key];
        for (const entry of part.features)
          if (entry.feature === feature && remaining-- > 0) {
            entry.disposition = "flattened";
            entry.reason =
              "Imported as a Ledgerglass drawing object with its placement; Excel-only formatting is not kept.";
          }
      }
  }
  return summarizePreservedParts(inventory);
}

export {
  addExtendedPartsToPackage,
  markImportedExtendedParts,
  buildDrawingPackageContext,
  applyOutlineToSheetXml,
  classifyArrayFormulaCells,
  collectSpillChildAddresses,
  describeOutline,
  findArrayFormulaCells,
  fromDynamicArrayFormulaText,
  fromSpillReferenceFormulaText,
  importOutlineGroups,
  importSheetDrawingObjects,
  maxOutlinedRows,
  readDynamicArrayIndexes,
  readSheetOutline,
  spillChildAddresses,
  subtractIntervals,
  toDynamicArrayFormulaText,
  canWriteDynamicArrayFormula,
  toSpillReferenceFormulaText,
};
