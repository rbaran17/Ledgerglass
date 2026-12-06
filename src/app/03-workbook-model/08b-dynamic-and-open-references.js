// Open-ended ranges (A:A, A:C, 1:1, B2:B1048576), INDIRECT and OFFSET.
//
// Open-ended ranges are read from the cells that exist on the sheet rather than
// from every address in the rectangle, so a whole column is charged for the cells
// it uses, not for its 1,048,576 addresses. INDIRECT and OFFSET compute a
// reference at run time; the result is read through the ordinary cell and range
// readers, so cycles and limits behave as they do for typed references.
import { workbookLimits } from "../02-text-and-financial-functions.js";
import { openRangeMatrices } from "./02-formula-function-evaluators.js";
import { resolveDefinedNameValue } from "./04-pivot-tables-and-pictures.js";
import { columnIndexToLetters } from "./06-data-model-and-analysis.js";
import { parseRangeAddress } from "./07-conditional-rules-worksheet-features.js";
import { rewriteStructuredReferences } from "./08-table-pivot-query-definitions.js";

/** The largest matrix an open-ended range may materialise (rows x columns). */
const maxOpenRangeCells = 1048576;
/** A requested axis up to this long is kept at its exact length. */
const exactAxisLength = 256;
const abortingErrors = new Set(["#LIMIT!", "#TIMEOUT!", "#BLOCKED!"]);
const cellAddressPattern = /^([A-Z]+)([1-9]\d*)$/;
const columnNumber = (letters) => {
  let total = 0;
  for (let index = 0; index < letters.length; index++)
    total = total * 26 + letters.charCodeAt(index) - 64;
  return total;
};
/** True for a range that runs to the last row or the last column of a sheet. */
const isOpenEndedRange = (from, to) =>
  !!from &&
  !!to &&
  (to.row >= workbookLimits.maxRows || to.col >= workbookLimits.maxCols);
/** Dependency marker for an open-ended range read: `<sheetId>:@r1:c1:r2:c2`. */
const openRangeMarkerPattern = /^(.*):@(\d+):(\d+):(\d+):(\d+)$/;
const openRangeMarker = (sheetId, rect) =>
  `${sheetId}:@${rect.firstRow}:${rect.firstCol}:${rect.lastRow}:${rect.lastCol}`;
/**
 * A rectangular range of at least this many cells is recorded as one range
 * marker instead of one dependency edge per cell. The marker names exactly the
 * rectangle that was read, so it is as precise as the per-cell edges it
 * replaces. Smaller ranges keep per-cell edges: at most 63 each, and the
 * lookup stays a single map access.
 */
const rangeMarkerMinCells = 64;
/** Markers wider than this many columns are checked for every changed cell. */
const maxIndexedMarkerColumns = 64;
const dependencyKeyPattern = /^(.*):([A-Z]+)([1-9]\d*)$/;
/**
 * Index of the range markers among a calculation's dependency records, used to
 * find the formulas that read a range containing a changed cell. A blank cell
 * has no per-cell edge, so the marker is what connects an edit to it with the
 * formulas that read the range. Lookup is by sheet and column, so the cost per
 * changed cell follows the markers in its column, not all markers.
 */
function createRangeMarkerIndex(dependentsByPrecedent) {
  const byColumn = new Map(),
    wide = new Map();
  let markerCount = 0;
  for (const [precedentKey, dependents] of dependentsByPrecedent) {
    if (!precedentKey.includes(":@")) continue;
    const match = openRangeMarkerPattern.exec(precedentKey);
    if (!match) continue;
    const marker = {
        firstRow: Number(match[2]),
        firstCol: Number(match[3]),
        lastRow: Number(match[4]),
        lastCol: Number(match[5]),
        dependents: dependents,
      },
      sheetId = match[1];
    markerCount++;
    if (marker.lastCol - marker.firstCol >= maxIndexedMarkerColumns) {
      const list = wide.get(sheetId);
      list ? list.push(marker) : wide.set(sheetId, [marker]);
      continue;
    }
    for (let col = marker.firstCol; col <= marker.lastCol; col++) {
      const bucketKey = `${sheetId}\0${col}`,
        list = byColumn.get(bucketKey);
      list ? list.push(marker) : byColumn.set(bucketKey, [marker]);
    }
  }
  const covers = (marker, row, col) =>
    row >= marker.firstRow &&
    row <= marker.lastRow &&
    col >= marker.firstCol &&
    col <= marker.lastCol;
  return {
    size: markerCount,
    /** Calls `visit(formulaKey)` for each formula that read a range holding the cell. */
    forEachDependent(cellKey, visit) {
      if (!markerCount) return;
      const match = dependencyKeyPattern.exec(cellKey);
      if (!match) return;
      const sheetId = match[1],
        col = columnNumber(match[2]),
        row = Number(match[3]);
      for (const marker of byColumn.get(`${sheetId}\0${col}`) ?? [])
        if (covers(marker, row, col))
          for (const dependent of marker.dependents) visit(dependent);
      for (const marker of wide.get(sheetId) ?? [])
        if (covers(marker, row, col))
          for (const dependent of marker.dependents) visit(dependent);
    },
  };
}
/** Reads a range marker back into its sheet and rectangle. */
function parseRangeMarker(marker) {
  const match = openRangeMarkerPattern.exec(marker);
  return match
    ? {
        sheetId: match[1],
        firstRow: Number(match[2]),
        firstCol: Number(match[3]),
        lastRow: Number(match[4]),
        lastCol: Number(match[5]),
      }
    : undefined;
}
/** True when a `<sheetId>:<address>` key lies inside one of the rectangles. */
function rangesCoverCellKey(rects, cellKey) {
  const match = dependencyKeyPattern.exec(cellKey);
  if (!match) return false;
  const col = columnNumber(match[2]),
    row = Number(match[3]);
  for (const rect of rects)
    if (
      rect.sheetId === match[1] &&
      row >= rect.firstRow &&
      row <= rect.lastRow &&
      col >= rect.firstCol &&
      col <= rect.lastCol
    )
      return true;
  return false;
}

/**
 * Reader for open-ended ranges. `host` supplies the evaluator's own state:
 * issue, isIssue, readCell, spillCellValues, spillCandidateAddresses, isBusy,
 * isComputed, budgetTracker, calculationContext, accessPolicy,
 * externalSheetIds, activeFormulaCells, readDependencies, openReads,
 * addReads(count) and position(address).
 */
function createOpenRangeReader(host) {
  const usedIndexes = new Map(),
    candidatePositions = new Map(),
    getUsedIndex = (sheet) => {
      let index = usedIndexes.get(sheet.id);
      if (index) return index;
      const rows = [],
        cols = [],
        addresses = [],
        cellRecords = [];
      let maxRow = 0,
        maxCol = 0;
      for (const address in sheet.cells) {
        const cell = sheet.cells[address];
        if (!cell || cell.raw === null || cell.raw === undefined) continue;
        const match = cellAddressPattern.exec(address);
        if (!match) continue;
        const col = columnNumber(match[1]),
          row = Number(match[2]);
        rows.push(row);
        cols.push(col);
        addresses.push(address);
        cellRecords.push(cell);
        row > maxRow && (maxRow = row);
        col > maxCol && (maxCol = col);
      }
      index = { rows, cols, addresses, cellRecords, maxRow, maxCol };
      usedIndexes.set(sheet.id, index);
      return index;
    },
    getCandidates = (sheetId) => {
      let candidates = candidatePositions.get(sheetId);
      if (candidates) return candidates;
      candidates = (host.spillCandidateAddresses.get(sheetId) ?? []).map(
        (address) => {
          const match = cellAddressPattern.exec(address);
          return {
            address,
            row: match ? Number(match[2]) : 1,
            col: match ? columnNumber(match[1]) : 1,
          };
        },
      );
      candidatePositions.set(sheetId, candidates);
      return candidates;
    };
  const recordRead = (sheetId, rect) => {
    const marker = openRangeMarker(sheetId, rect);
    host.calculationContext?.read(marker);
    for (const activeKey of host.activeFormulaCells) {
      host.readDependencies.get(activeKey)?.add(marker);
      const openReads = host.openReads.get(activeKey);
      openReads
        ? openReads.push({ sheetId, ...rect })
        : host.openReads.set(activeKey, [{ sheetId, ...rect }]);
    }
  };
  return {
    isOpen: isOpenEndedRange,
    /** Records a read of a large rectangle as one range marker. */
    recordRange: recordRead,
    /**
     * For scanners that visit cells themselves (SUBTOTAL, AGGREGATE): cuts an
     * open-ended range back to the used part of the sheet and records the read.
     */
    clamp(sheet, range) {
      if (
        !isOpenEndedRange(
          { row: range.firstRow, col: range.firstCol },
          { row: range.lastRow, col: range.lastCol },
        )
      ) {
        (range.lastRow - range.firstRow + 1) *
          (range.lastCol - range.firstCol + 1) >=
          rangeMarkerMinCells && recordRead(sheet.id, range);
        return range;
      }
      recordRead(sheet.id, range);
      const index = getUsedIndex(sheet);
      return {
        ...range,
        lastRow:
          range.lastRow >= workbookLimits.maxRows
            ? Math.max(range.firstRow, Math.min(range.lastRow, index.maxRow))
            : range.lastRow,
        lastCol:
          range.lastCol >= workbookLimits.maxCols
            ? Math.max(range.firstCol, Math.min(range.lastCol, index.maxCol))
            : range.lastCol,
      };
    },
    read(sheet, from, to) {
      const { issue } = host,
        sheetId = sheet.id;
      if (
        ![from.row, from.col, to.row, to.col].every(Number.isInteger) ||
        from.row < 1 ||
        from.col < 1 ||
        to.row < from.row ||
        to.col < from.col ||
        from.row > sheet.rowCount ||
        from.col > sheet.colCount
      )
        throw issue("#REF!");
      if (host.externalSheetIds.has(sheetId)) throw issue("#LIMIT!");
      const rect = {
          firstRow: from.row,
          firstCol: from.col,
          lastRow: Math.min(to.row, sheet.rowCount),
          lastCol: Math.min(to.col, sheet.colCount),
        },
        rowsAreOpen = to.row >= workbookLimits.maxRows,
        colsAreOpen = to.col >= workbookLimits.maxCols,
        index = getUsedIndex(sheet),
        candidates = getCandidates(sheetId).filter(
          (candidate) =>
            candidate.row <= rect.lastRow && candidate.col <= rect.lastCol,
        );
      if (candidates.length > 1e3) throw issue("#LIMIT!");
      // Array formulas anywhere above and to the left may spill into the range.
      for (const candidate of candidates)
        host.isBusy(sheetId, candidate.address) ||
          host.isComputed(sheetId, candidate.address) ||
          host.readCell(sheetId, candidate.address);
      const spillHits = [];
      if (host.spillCellValues.size) {
        const prefix = `${sheetId}:`;
        for (const [key, entry] of host.spillCellValues) {
          if (!key.startsWith(prefix)) continue;
          const match = cellAddressPattern.exec(key.slice(prefix.length));
          if (!match) continue;
          const row = Number(match[2]),
            col = columnNumber(match[1]);
          row >= rect.firstRow &&
            row <= rect.lastRow &&
            col >= rect.firstCol &&
            col <= rect.lastCol &&
            spillHits.push({ row, col, value: entry.value });
        }
      }
      let usedLastRow = index.maxRow,
        usedLastCol = index.maxCol;
      for (const hit of spillHits) {
        hit.row > usedLastRow && (usedLastRow = hit.row);
        hit.col > usedLastCol && (usedLastCol = hit.col);
      }
      const requestedRows = rect.lastRow - rect.firstRow + 1,
        requestedCols = rect.lastCol - rect.firstCol + 1,
        height =
          rowsAreOpen && requestedRows > exactAxisLength
            ? Math.min(
                requestedRows,
                Math.max(usedLastRow - rect.firstRow + 1, 1),
              )
            : requestedRows,
        width =
          colsAreOpen && requestedCols > exactAxisLength
            ? Math.min(
                requestedCols,
                Math.max(usedLastCol - rect.firstCol + 1, 1),
              )
            : requestedCols;
      if (height * width > maxOpenRangeCells) throw issue("#LIMIT!");
      const reserveIssue = host.budgetTracker.reserve(height * width * 8);
      if (reserveIssue) throw issue(reserveIssue);
      // Record the read before evaluating cells so a cycle through the range
      // is seen by the cells it reaches.
      recordRead(sheetId, rect);
      const matrix = new Array(height);
      for (let rowIndex = 0; rowIndex < height; rowIndex++)
        matrix[rowIndex] = new Array(width).fill(null);
      const lastRow = rect.firstRow + height - 1,
        lastCol = rect.firstCol + width - 1,
        useFastPath = !host.accessPolicy;
      let fastReads = 0;
      for (let entry = 0; entry < index.rows.length; entry++) {
        const row = index.rows[entry],
          col = index.cols[entry];
        if (
          row < rect.firstRow ||
          row > lastRow ||
          col < rect.firstCol ||
          col > lastCol
        )
          continue;
        const cell = index.cellRecords[entry];
        let value;
        if (
          useFastPath &&
          (cell.literal ||
            typeof cell.raw != "string" ||
            cell.raw.charCodeAt(0) !== 61)
        ) {
          value = cell.raw;
          fastReads++;
        } else {
          value = host.readCell(sheetId, index.addresses[entry]);
          if (host.isIssue(value) && abortingErrors.has(value.error))
            throw value;
        }
        matrix[row - rect.firstRow][col - rect.firstCol] = value;
      }
      for (const hit of spillHits)
        hit.row <= lastRow &&
          hit.col <= lastCol &&
          matrix[hit.row - rect.firstRow][hit.col - rect.firstCol] === null &&
          (matrix[hit.row - rect.firstRow][hit.col - rect.firstCol] =
            hit.value);
      if (fastReads) {
        if (host.addReads(fastReads)) throw issue("#LIMIT!");
        const workIssue = host.budgetTracker.work(Math.ceil(fastReads / 32));
        if (workIssue) throw issue(workIssue);
      }
      openRangeMatrices.add(matrix);
      return matrix;
    },
    /** True when `formulaKey` read an open-ended range containing the cell. */
    readsCellThroughOpenRange(formulaKey, sheetId, address) {
      const reads = host.openReads.get(formulaKey);
      if (!reads) return false;
      const match = cellAddressPattern.exec(address);
      if (!match) return false;
      const row = Number(match[2]),
        col = columnNumber(match[1]);
      return reads.some(
        (read) =>
          read.sheetId === sheetId &&
          row >= read.firstRow &&
          row <= read.lastRow &&
          col >= read.firstCol &&
          col <= read.lastCol,
      );
    },
  };
}

const maxColumn = () => workbookLimits.maxCols,
  maxRow = () => workbookLimits.maxRows;
const sheetPrefixPattern = /^(?:'((?:[^']|'')+)'|([^'!:\s\[\]]+))!/;
/**
 * Turns reference text such as `Sheet2!$A$1:B5`, `A:A` or `3:3` into a
 * rectangle, or null when it is not a plain reference.
 */
function parseA1Rectangle(text) {
  const cell = /^\$?([A-Za-z]{1,3})\$?([1-9]\d*)$/,
    columns = /^\$?([A-Za-z]{1,3})$/,
    rows = /^\$?([1-9]\d*)$/;
  const parts = text.split(":");
  if (parts.length > 2) return null;
  const toPoint = (part) => {
    let match = cell.exec(part);
    if (match)
      return {
        row: Number(match[2]),
        col: columnNumber(match[1].toUpperCase()),
      };
    return null;
  };
  let first, last;
  if (parts.length === 1) {
    first = last = toPoint(parts[0]);
  } else if (columns.test(parts[0]) && columns.test(parts[1])) {
    first = {
      row: 1,
      col: columnNumber(columns.exec(parts[0])[1].toUpperCase()),
    };
    last = {
      row: maxRow(),
      col: columnNumber(columns.exec(parts[1])[1].toUpperCase()),
    };
  } else if (rows.test(parts[0]) && rows.test(parts[1])) {
    first = { row: Number(rows.exec(parts[0])[1]), col: 1 };
    last = { row: Number(rows.exec(parts[1])[1]), col: maxColumn() };
  } else {
    first = toPoint(parts[0]);
    last = toPoint(parts[1]);
  }
  if (!first || !last) return null;
  return {
    from: {
      row: Math.min(first.row, last.row),
      col: Math.min(first.col, last.col),
    },
    to: {
      row: Math.max(first.row, last.row),
      col: Math.max(first.col, last.col),
    },
  };
}
/** R1C1 text (`R2C3`, `R[-1]C`, `R1C1:R3C2`, `R2:R5`, `C3`) relative to `position`. */
function parseR1C1Rectangle(text, position) {
  const axis = (token, current) =>
    token === undefined || token === ""
      ? current
      : token.startsWith("[")
        ? current + Number(token.slice(1, -1))
        : Number(token);
  const toPoint = (part) => {
    let match = /^R(\[-?\d+\]|\d+)?C(\[-?\d+\]|\d+)?$/i.exec(part);
    if (match)
      return {
        row: axis(match[1], position.row),
        col: axis(match[2], position.col),
      };
    match = /^R(\[-?\d+\]|\d+)?$/i.exec(part);
    if (match) return { row: axis(match[1], position.row), col: null };
    match = /^C(\[-?\d+\]|\d+)?$/i.exec(part);
    if (match) return { row: null, col: axis(match[1], position.col) };
    return undefined;
  };
  const parts = text.split(":");
  if (parts.length > 2) return null;
  const first = toPoint(parts[0]),
    last = parts.length === 2 ? toPoint(parts[1]) : first;
  if (!first || !last) return null;
  const rowFirst = first.row ?? 1,
    rowLast = last.row ?? maxRow(),
    colFirst = first.col ?? 1,
    colLast = last.col ?? maxColumn();
  if (
    (first.row === null) !== (last.row === null) ||
    (first.col === null) !== (last.col === null)
  )
    return null;
  return {
    from: {
      row: Math.min(rowFirst, rowLast),
      col: Math.min(colFirst, colLast),
    },
    to: { row: Math.max(rowFirst, rowLast), col: Math.max(colFirst, colLast) },
  };
}

/**
 * INDIRECT and OFFSET. Returns a function (name, args) that yields a reference
 * object, an error, or `undefined` when the name is neither function.
 * `host`: engine, issue, isIssue, workbook, getSheetByName, allowName.
 */
function createDynamicReferenceFunctions(host) {
  const { issue, isIssue, engine, workbook } = host,
    retrieve = (argument) =>
      argument == null ? undefined : engine.retrieveRef(argument),
    toWholeNumber = (argument, fallback) => {
      if (argument == null) return fallback;
      const value = retrieve(argument);
      if (isIssue(value)) throw value;
      if (
        Array.isArray(value) ||
        value === undefined ||
        (typeof value == "string" && value.trim() === "") ||
        !Number.isFinite(Number(value))
      )
        throw issue("#VALUE!");
      const whole = Math.trunc(Number(value));
      if (Math.abs(whole) > 4e7) throw issue("#REF!");
      return whole;
    },
    positionAddress = () => {
      const position = engine.position;
      return position
        ? `${columnIndexToLetters(position.col - 1)}${position.row}`
        : undefined;
    },
    makeReference = (sheet, from, to) =>
      from.row === to.row && from.col === to.col
        ? { ref: { row: from.row, col: from.col, sheet: sheet.name } }
        : {
            ref: {
              from: { row: from.row, col: from.col },
              to: { row: to.row, col: to.col },
              sheet: sheet.name,
            },
          },
    resolveReferenceText = (rawText, isA1) => {
      let text = rawText.trim(),
        sheet = host.getSheetByName(engine.position?.sheet);
      const currentSheetId = sheet.id;
      if (!text || text.startsWith("[")) throw issue("#REF!");
      const prefix = sheetPrefixPattern.exec(text);
      if (prefix) {
        sheet = host.getSheetByName(
          (prefix[1] !== undefined
            ? prefix[1].replace(/''/g, "'")
            : prefix[2]
          ).toLowerCase(),
        );
        text = text.slice(prefix[0].length).trim();
      }
      let rectangle = isA1
        ? parseA1Rectangle(text)
        : parseR1C1Rectangle(text, engine.position);
      if (!rectangle) {
        // A defined name, or a structured table reference.
        if (text.includes("[")) {
          const resolved = rewriteStructuredReferences(
            workbook,
            sheet.id,
            text,
            positionAddress(),
          );
          if (!resolved) throw issue("#REF!");
          sheet = host.getSheetById(resolved.sheetId);
          const parsed = parseRangeAddress(resolved.range);
          rectangle = {
            from: { row: parsed.firstRow + 1, col: parsed.firstCol + 1 },
            to: { row: parsed.lastRow + 1, col: parsed.lastCol + 1 },
          };
        } else if (/^[A-Za-z_\\][A-Za-z0-9_.\\]*$/.test(text)) {
          let expanded;
          try {
            expanded = resolveDefinedNameValue(
              rawText.trim(),
              workbook,
              currentSheetId,
              [],
              host.allowName,
            );
          } catch (error) {
            const code = error instanceof Error ? error.message : "";
            throw issue(
              /^#(?:LIMIT|CYCLE|BLOCKED)!$/.test(code) ? code : "#REF!",
            );
          }
          expanded = expanded.trim();
          while (/^\(.*\)$/.test(expanded))
            expanded = expanded.slice(1, -1).trim();
          if (expanded === text || expanded === rawText.trim())
            throw issue("#REF!");
          const expandedPrefix = sheetPrefixPattern.exec(expanded);
          if (!expandedPrefix) throw issue("#REF!");
          sheet = host.getSheetByName(
            (expandedPrefix[1] !== undefined
              ? expandedPrefix[1].replace(/''/g, "'")
              : expandedPrefix[2]
            ).toLowerCase(),
          );
          rectangle = parseA1Rectangle(
            expanded.slice(expandedPrefix[0].length).trim(),
          );
        }
      }
      if (
        !rectangle ||
        rectangle.from.row < 1 ||
        rectangle.from.col < 1 ||
        rectangle.to.row < 1 ||
        rectangle.to.col < 1 ||
        rectangle.from.row > sheet.rowCount ||
        rectangle.from.col > sheet.colCount ||
        rectangle.to.col > Math.max(sheet.colCount, maxColumn()) ||
        rectangle.to.row > Math.max(sheet.rowCount, maxRow())
      )
        throw issue("#REF!");
      return makeReference(sheet, rectangle.from, rectangle.to);
    },
    indirect = (args) => {
      if (args.length < 1 || args.length > 2) return issue("#VALUE!");
      const text = retrieve(args[0]);
      if (isIssue(text)) return text;
      if (Array.isArray(text) || text === undefined) return issue("#VALUE!");
      let isA1 = true;
      if (args[1] != null) {
        const style = retrieve(args[1]);
        if (isIssue(style)) return style;
        if (Array.isArray(style)) return issue("#VALUE!");
        isA1 =
          typeof style == "string"
            ? /^true$/i.test(style.trim()) ||
              (/^-?\d/.test(style.trim()) && Number(style) !== 0)
            : !!style;
      }
      if (typeof text != "string" && typeof text != "number")
        return issue("#REF!");
      return resolveReferenceText(String(text), isA1);
    },
    offset = (args) => {
      if (args.length < 3 || args.length > 5) return issue("#VALUE!");
      const source = args[0];
      if (isIssue(source)) return source;
      const ref = source && typeof source == "object" ? source.ref : undefined;
      if (!ref || (!ref.from && ref.row === undefined)) return issue("#VALUE!");
      const first = ref.from ?? ref,
        last = ref.to ?? ref,
        sheet = host.getSheetByName(ref.sheet ?? engine.position?.sheet),
        rowShift = toWholeNumber(args[1], 0),
        colShift = toWholeNumber(args[2], 0),
        height = toWholeNumber(args[3], last.row - first.row + 1),
        width = toWholeNumber(args[4], last.col - first.col + 1);
      if (height === 0 || width === 0) return issue("#REF!");
      const anchorRow = first.row + rowShift,
        anchorCol = first.col + colShift,
        firstRow = height > 0 ? anchorRow : anchorRow + height + 1,
        lastRow = height > 0 ? anchorRow + height - 1 : anchorRow,
        firstCol = width > 0 ? anchorCol : anchorCol + width + 1,
        lastCol = width > 0 ? anchorCol + width - 1 : anchorCol;
      if (
        firstRow < 1 ||
        firstCol < 1 ||
        lastRow > sheet.rowCount ||
        lastCol > sheet.colCount
      )
        return issue("#REF!");
      return makeReference(
        sheet,
        { row: firstRow, col: firstCol },
        { row: lastRow, col: lastCol },
      );
    };
  return (functionName, args) => {
    if (functionName !== "INDIRECT" && functionName !== "OFFSET") return;
    try {
      return functionName === "INDIRECT" ? indirect(args) : offset(args);
    } catch (error) {
      if (isIssue(error)) return error;
      throw error;
    }
  };
}

export {
  createRangeMarkerIndex,
  parseRangeMarker,
  rangeMarkerMinCells,
  rangesCoverCellKey,
  createDynamicReferenceFunctions,
  createOpenRangeReader,
  isOpenEndedRange,
};
