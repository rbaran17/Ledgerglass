/**
 * PivotTables in XLSX: writing the three parts Excel needs for a PivotTable (cache definition, cache
 * records, pivot table definition), and reading them back into the application's pivot definition.
 *
 * Both directions work on plain package entries (`{ path: Uint8Array }`) and plain XML text, so the
 * browser export and the file parser worker share this one implementation.
 *
 * What is written: a pivot with one or more row fields, any number of column fields and one or more
 * value fields (sum, count, average, min, max), grand totals as the pivot shows them, and source
 * filters (written as hidden items, or as page fields when the filtered field is not a row or column
 * field and there is room above the output). Everything else is left as plain output cells and named
 * in a warning. The cache is written with `refreshOnLoad="1"`, so Excel rebuilds the PivotTable from
 * the source data when it opens the file; the cells the application calculated are what the sheet
 * shows until then.
 */
import { strFromU8, strToU8 } from "fflate";
import { normalizeDatePolicy } from "./01-schemas-date-functions-and-validation.js";
import {
  parseXmlPartStrict,
  readPackageRelationships,
  summarizePreservedParts,
} from "./06c-package-and-worksheet-parsing.js";
import { workbookLimits } from "./02-text-and-financial-functions.js";
import {
  buildNumberFormatCode,
  columnIndexToLetters,
  parseRangeAddress,
} from "./03-workbook-model.js";
import {
  computePivotTable,
  filterPivotSourceRows,
} from "./03-workbook-model/04-pivot-tables-and-pictures.js";
import {
  filterSourceRows,
  normalizePivotDefinition,
} from "./03-workbook-model/08-table-pivot-query-definitions.js";
import { buildPivotSource } from "./03-workbook-model/10-table-filters-and-pivot-views.js";

const spreadsheetNamespace =
  "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const relationshipsNamespace =
  "http://schemas.openxmlformats.org/package/2006/relationships";
const officeRelationships =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const contentTypes = {
  pivotTable:
    "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml",
  cacheDefinition:
    "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml",
  cacheRecords:
    "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml",
};

/** Most items one axis or page field may have (Excel allows far more; this keeps the parts small). */
const maxFieldItems = 10000;
/** Excel stores shared-item text up to 255 characters inline; axis text longer than that is refused. */
const maxAxisTextLength = 255;

const xmlText = (value) =>
  String(value)
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F￾￿]/g, "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/\r/g, "&#13;")
    .replace(/\n/g, "&#10;")
    .replace(/\t/g, "&#9;");

const cellAddress = (row, col) => `${columnIndexToLetters(col)}${row + 1}`;
const isBlank = (value) =>
  value === null || value === undefined || value === "";

/* ------------------------------------------------------------------ */
/* Values, items and types                                             */
/* ------------------------------------------------------------------ */

/** Identity of a pivot item the way Excel compares them: text without regard to case. */
const itemKey = (value) =>
  isBlank(value)
    ? "m"
    : typeof value === "number"
      ? `n:${value}`
      : typeof value === "boolean"
        ? `b:${value}`
        : `s:${String(value).toLowerCase()}`;

/** True when the number format code displays a date or time. */
function isDateFormatCode(code) {
  if (typeof code !== "string" || !code) return false;
  const stripped = code
    .replace(/"[^"]*"/g, "")
    .replace(/\\./g, "")
    .replace(/\[[^\]]*\]/g, "")
    .replace(/_.|\*./g, "");
  return /[ymdhs]/i.test(stripped.split(";")[0]);
}

function isDateCell(cell) {
  if (!cell) return false;
  if (cell.format === "date") return true;
  try {
    const code = cell.numberFormat
      ? buildNumberFormatCode(cell.numberFormat)
      : cell.numFmt;
    return isDateFormatCode(code);
  } catch {
    return false;
  }
}

/** Excel date serial to the `YYYY-MM-DDTHH:MM:SS` text a pivot cache stores, or undefined. */
function serialToCacheDate(serial, dateSystem) {
  if (!Number.isFinite(serial)) return undefined;
  let milliseconds;
  if (dateSystem === "1904") {
    if (serial < 0) return undefined;
    milliseconds = Date.UTC(1904, 0, 1) + serial * 864e5;
  } else {
    if (serial < 1 || (serial >= 60 && serial < 61)) return undefined;
    milliseconds =
      (serial < 60 ? Date.UTC(1899, 11, 31) : Date.UTC(1899, 11, 30)) +
      serial * 864e5;
  }
  const date = new Date(Math.round(milliseconds / 1000) * 1000);
  return Number.isFinite(date.getTime()) && date.getUTCFullYear() <= 9999
    ? date.toISOString().slice(0, 19)
    : undefined;
}

const defaultValueLabel = (value) =>
  `${value.operation[0].toUpperCase()}${value.operation.slice(1)} of ${value.field}`;
const excelSubtotal = {
  sum: undefined,
  count: "count",
  average: "average",
  min: "min",
  max: "max",
};

/* ------------------------------------------------------------------ */
/* Export: planning                                                    */
/* ------------------------------------------------------------------ */

/**
 * Builds the typed cache of one source column: its items (when Excel needs them), the type flags and
 * the record values.
 *
 * @param needsItems  The column is on an axis or page, so Excel lists its items.
 */
function buildCacheField(name, values, cells, needsItems, dateSystem) {
  const typed = values.map((value, index) => {
    if (isBlank(value)) return { type: "m" };
    if (typeof value === "number") {
      const date = isDateCell(cells[index])
        ? serialToCacheDate(value, dateSystem)
        : undefined;
      return date !== undefined
        ? { type: "d", value, text: date }
        : { type: "n", value };
    }
    if (typeof value === "boolean") return { type: "b", value };
    return { type: "s", value: String(value) };
  });
  const hasText = typed.some((entry) => entry.type === "s");
  const hasItems = hasText || needsItems;
  const items = [];
  const itemIndexByKey = new Map();
  const recordIndexes = [];
  if (hasItems)
    for (const [index, entry] of typed.entries()) {
      const key = itemKey(values[index]);
      let itemIndex = itemIndexByKey.get(key);
      if (itemIndex === undefined) {
        itemIndex = items.length;
        itemIndexByKey.set(key, itemIndex);
        items.push({ ...entry, source: values[index] });
      }
      recordIndexes.push(itemIndex);
    }
  const flagged = hasItems ? items : typed;
  const has = (type) => flagged.some((entry) => entry.type === type);
  const numbers = flagged.filter((entry) => entry.type === "n");
  const dates = flagged.filter((entry) => entry.type === "d");
  const attributes = [];
  const hasString = has("s"),
    hasBlank = has("m"),
    hasNumber = numbers.length > 0,
    hasDate = dates.length > 0,
    hasBoolean = has("b");
  !hasString && !hasBlank && attributes.push('containsSemiMixedTypes="0"');
  (hasString || hasNumber || hasBoolean) === false &&
    attributes.push('containsNonDate="0"');
  hasDate && attributes.push('containsDate="1"');
  !hasString && attributes.push('containsString="0"');
  hasBlank && attributes.push('containsBlank="1"');
  hasNumber && attributes.push('containsNumber="1"');
  hasNumber &&
    numbers.every((entry) => Number.isInteger(entry.value)) &&
    attributes.push('containsInteger="1"');
  [hasString, hasNumber || hasDate, hasBoolean].filter(Boolean).length > 1 &&
    attributes.push('containsMixedTypes="1"');
  if (hasNumber) {
    attributes.push(
      `minValue="${numbers.reduce((low, entry) => Math.min(low, entry.value), Infinity)}"`,
      `maxValue="${numbers.reduce((high, entry) => Math.max(high, entry.value), -Infinity)}"`,
    );
  }
  if (hasDate) {
    const sortedDates = dates.map((entry) => entry.text).sort();
    attributes.push(
      `minDate="${sortedDates[0]}"`,
      `maxDate="${sortedDates.at(-1)}"`,
    );
  }
  hasItems &&
    items.some(
      (entry) => entry.type === "s" && entry.value.length > maxAxisTextLength,
    ) &&
    attributes.push('longText="1"');
  const itemXml = (entry) =>
    entry.type === "m"
      ? "<m/>"
      : entry.type === "n"
        ? `<n v="${entry.value}"/>`
        : entry.type === "d"
          ? `<d v="${entry.text}"/>`
          : entry.type === "b"
            ? `<b v="${entry.value ? 1 : 0}"/>`
            : `<s v="${xmlText(entry.value)}"/>`;
  return {
    name,
    items,
    itemIndexByKey,
    recordIndexes,
    hasItems,
    definitionXml: `<cacheField name="${xmlText(name)}" numFmtId="0">${
      hasItems
        ? `<sharedItems ${[...attributes, `count="${items.length}"`].join(" ")}>${items.map(itemXml).join("")}</sharedItems>`
        : `<sharedItems${attributes.length ? ` ${attributes.join(" ")}` : ""}/>`
    }</cacheField>`,
    recordXml: (index) =>
      hasItems ? `<x v="${recordIndexes[index]}"/>` : itemXml(typed[index]),
  };
}

/** Why a pivot cannot be written, from its definition alone. */
function definitionReasons(pivot) {
  const reasons = [];
  pivot.dateGroups?.length &&
    reasons.push("date grouping (Excel groups dates differently)");
  pivot.calculatedFields?.length &&
    reasons.push(
      "calculated fields (the application applies them to group sums, not as Excel calculated fields)",
    );
  pivot.slicers?.length &&
    reasons.push("slicer selections (not written as Excel slicers)");
  pivot.timelines?.length &&
    reasons.push("timelines (not written as Excel timelines)");
  pivot.sorts?.length &&
    reasons.push(
      "field sorting (the application and Excel order items differently)",
    );
  pivot.values.some((value) => value.operation === "distinctCount") &&
    reasons.push("distinct count (Excel needs the Data Model for it)");
  pivot.values.some((value) => value.showAs && value.showAs !== "value") &&
    reasons.push("Show values as percentages");
  !pivot.rowFields.length && reasons.push("it has no row field");
  pivot.subtotals &&
    (pivot.rowFields.length > 1 || pivot.columnFields.length > 1) &&
    reasons.push("subtotal rows (Excel names and places them differently)");
  return reasons;
}

/** Positions the displayed groups use in a field's item list, and the items in display order. */
function orderLevel(entries, level, field) {
  const order = [];
  const seen = new Set();
  for (const entry of entries) {
    const key = itemKey(entry.parts[level]);
    seen.has(key) || (seen.add(key), order.push(key));
  }
  return { field, order, positions: new Map(order.map((key, i) => [key, i])) };
}

/** True when the entries are already in the order Excel produces for the items' positions. */
function isExcelOrder(entries, levels) {
  const tuple = (entry) =>
    levels.map((level, index) =>
      level.positions.get(itemKey(entry.parts[index])),
    );
  const sorted = [...entries.keys()].sort((a, b) => {
    const left = tuple(entries[a]),
      right = tuple(entries[b]);
    for (let i = 0; i < left.length; i++)
      if (left[i] !== right[i]) return left[i] - right[i];
    return 0;
  });
  return sorted.every((entryIndex, index) => entryIndex === index);
}

function planOnePivot(workbook, sheet, sheetIndex, pivot, dateSystem) {
  const reasons = definitionReasons(pivot);
  if (reasons.length) throw new Error(reasons.join("; "));
  const definition = normalizePivotDefinition(pivot);
  const source = buildPivotSource(workbook, pivot.source);
  const sourceSheet = workbook.sheets.find(
    (candidate) => candidate.id === source.source.sheetId,
  );
  const range = parseRangeAddress(source.source.range);
  if (!source.rows.length) throw new Error("its source has no data rows");
  const lastDataRow = Math.max(...source.rows.map((row) => row.index));
  if (source.rows.length !== lastDataRow - range.firstRow)
    throw new Error(
      "its source range has empty rows between data rows, which Excel would show as a (blank) item",
    );
  const fields = source.fields;
  const fieldIndex = (name) => fields.indexOf(name);

  // The output cells must be what the definition calculates now.
  const filteredRows = filterPivotSourceRows(
    definition,
    fields,
    filterSourceRows(source, definition.filters ?? []),
  );
  const table = computePivotTable(definition, fields, filteredRows);
  const output = parseRangeAddress(pivot.outputRange);
  if (
    output.lastRow - output.firstRow + 1 !== table.matrix.length ||
    output.lastCol - output.firstCol + 1 !== table.matrix[0].length
  )
    throw new Error(
      "its output range does not have the size the definition calculates",
    );
  for (const [r, rowValues] of table.matrix.entries())
    for (const [c, expected] of rowValues.entries()) {
      const actual =
        sheet.cells[cellAddress(output.firstRow + r, output.firstCol + c)]
          ?.raw ?? null;
      if (
        (isBlank(actual) ? null : actual) !==
        (isBlank(expected) ? null : expected)
      )
        throw new Error(
          "its output cells no longer match what the definition calculates from its source (edited or out of date); refresh it and export again",
        );
    }

  // Labels and axes.
  const rowEntries = table.rowAxes.filter((entry) => entry);
  const columnEntries = table.columnAxes.filter((entry) => entry);
  const rowCount = definition.rowFields.length,
    columnCount = definition.columnFields.length,
    valueCount = definition.values.length;
  const axisLevels = [
    ...definition.rowFields.map((field) => ({ field, kind: "row" })),
    ...definition.columnFields.map((field) => ({ field, kind: "column" })),
  ];
  const sourceColumn = (field) => fieldIndex(field);

  // Filters: each is a test on one field's own value, so it selects a set of that field's items.
  const filtersByField = new Map();
  for (const filter of definition.filters ?? [])
    filtersByField.set(filter.field, [
      ...(filtersByField.get(filter.field) ?? []),
      filter,
    ]);
  const pageFields = [...filtersByField.keys()].filter(
    (field) => !axisLevels.some((level) => level.field === field),
  );

  const needsItems = new Set([
    ...axisLevels.map((level) => level.field),
    ...filtersByField.keys(),
  ]);
  const cacheFields = fields.map((name, column) =>
    buildCacheField(
      name,
      source.rows.map((row) => row.values[column]),
      source.rows.map(
        (row) =>
          sourceSheet.cells[cellAddress(row.index, range.firstCol + column)],
      ),
      needsItems.has(name),
      dateSystem,
    ),
  );

  // Excel merges items that differ only by case, which the application keeps apart as groups. On a
  // filter-only field that makes no difference, because every filter compares text without regard to case.
  for (const field of needsItems) {
    const cacheField = cacheFields[sourceColumn(field)];
    if (cacheField.items.length > maxFieldItems)
      throw new Error(`field "${field}" has more than ${maxFieldItems} items`);
    const labels = new Map();
    for (const row of source.rows) {
      const value = row.values[sourceColumn(field)];
      if (typeof value === "string" && !isBlank(value)) {
        if (value.length > maxAxisTextLength)
          throw new Error(
            `field "${field}" has items longer than ${maxAxisTextLength} characters`,
          );
        const key = value.toLowerCase();
        if (
          axisLevels.some((level) => level.field === field) &&
          labels.has(key) &&
          labels.get(key) !== value
        )
          throw new Error(
            `field "${field}" has items that differ only by case ("${labels.get(key)}" and "${value}"), which Excel merges into one item`,
          );
        labels.set(key, value);
      }
    }
  }

  // Hidden items per filtered field.
  const hiddenByField = new Map();
  for (const [field, filters] of filtersByField) {
    const cacheField = cacheFields[sourceColumn(field)];
    const passes = cacheField.items.map(
      (item) =>
        filterSourceRows(
          { fields: [field], rows: [{ values: [item.source ?? null] }] },
          filters,
        ).length === 1,
    );
    if (!passes.some(Boolean))
      throw new Error(`the filter on "${field}" excludes every item`);
    passes.every(Boolean) ||
      hiddenByField.set(
        field,
        new Set(passes.flatMap((pass, index) => (pass ? [] : [index]))),
      );
  }
  const filteredPageFields = pageFields.filter((field) =>
    hiddenByField.has(field),
  );

  // Display order of the items of the row and column fields, and whether Excel would order the groups the same way.
  const rowLevels = definition.rowFields.map((field, level) =>
    orderLevel(rowEntries, level, field),
  );
  const columnLevels = definition.columnFields.map((field, level) =>
    orderLevel(columnEntries, level, field),
  );
  if (!isExcelOrder(rowEntries, rowLevels))
    throw new Error(
      "its row groups are not in the order Excel produces for the items of the row fields",
    );
  if (columnCount && !isExcelOrder(columnEntries, columnLevels))
    throw new Error(
      "its column groups are not in the order Excel produces for the items of the column fields",
    );

  // Page-field cells: they sit above the output with one blank row between.
  const extraCells = [];
  if (filteredPageFields.length) {
    const needed = filteredPageFields.length + 1;
    if (output.firstRow < needed)
      throw new Error(
        `the filter on "${filteredPageFields[0]}" would need ${needed} free rows above the output for an Excel page field`,
      );
    for (const [index, field] of filteredPageFields.entries()) {
      const row = output.firstRow - needed + index;
      for (const column of [output.firstCol, output.firstCol + 1])
        if (sheet.cells[cellAddress(row, column)])
          throw new Error(
            `the cells above the output are not empty, so the page field "${field}" cannot be placed there`,
          );
    }
  }

  // Item lists: displayed items first, then the rest.
  const axisItemOrder = new Map();
  const itemListFor = (field, displayedKeys) => {
    const cacheField = cacheFields[sourceColumn(field)];
    const displayed = displayedKeys.map((key) =>
      cacheField.itemIndexByKey.get(key),
    );
    const rest = cacheField.items
      .map((_, index) => index)
      .filter((index) => !displayed.includes(index));
    return [...displayed, ...rest];
  };
  for (const level of [...rowLevels, ...columnLevels])
    axisItemOrder.set(level.field, itemListFor(level.field, level.order));
  for (const field of filtersByField.keys())
    axisItemOrder.has(field) ||
      axisItemOrder.set(
        field,
        cacheFields[sourceColumn(field)].items.map((_, i) => i),
      );
  const positionOf = (field, value) =>
    axisItemOrder
      .get(field)
      .indexOf(
        cacheFields[sourceColumn(field)].itemIndexByKey.get(itemKey(value)),
      );

  // Data fields.
  const dataFields = definition.values.map((value) => ({
    name: value.name ?? defaultValueLabel(value),
    field: value.field,
    subtotal: excelSubtotal[value.operation],
  }));
  const lowerNames = new Set(fields.map((name) => name.toLowerCase()));
  const seenNames = new Set();
  for (const dataField of dataFields) {
    const lower = dataField.name.toLowerCase();
    if (lowerNames.has(lower))
      throw new Error(
        `the value caption "${dataField.name}" is the name of a source field, which Excel refuses`,
      );
    if (seenNames.has(lower))
      throw new Error(
        `two value fields are both captioned "${dataField.name}"`,
      );
    seenNames.add(lower);
  }

  // Row and column items.
  const repeatedLeading = (previous, current) => {
    let count = 0;
    while (
      count < current.length &&
      previous &&
      previous[count] === current[count]
    )
      count++;
    return count;
  };
  const xList = (positions) =>
    positions.map((p) => (p ? `<x v="${p}"/>` : "<x/>")).join("");
  let previous;
  const rowItemXml = rowEntries.map((entry) => {
    const positions = entry.parts.map((value, level) =>
      positionOf(rowLevels[level].field, value),
    );
    const repeats = repeatedLeading(previous, positions);
    previous = positions;
    return `<i${repeats ? ` r="${repeats}"` : ""}>${xList(positions.slice(repeats))}</i>`;
  });
  table.rowAxes.includes(null) && rowItemXml.push('<i t="grand"><x/></i>');
  const columnItemXml = [];
  if (!columnCount) {
    valueCount > 1
      ? definition.values.forEach((_, k) =>
          columnItemXml.push(`<i${k ? ` i="${k}"` : ""}>${xList([k])}</i>`),
        )
      : columnItemXml.push("<i/>");
  } else {
    previous = undefined;
    for (const entry of columnEntries) {
      const positions = entry.parts.map((value, level) =>
        positionOf(columnLevels[level].field, value),
      );
      const repeats = repeatedLeading(previous, positions);
      previous = positions;
      if (valueCount === 1)
        columnItemXml.push(
          `<i${repeats ? ` r="${repeats}"` : ""}>${xList(positions.slice(repeats))}</i>`,
        );
      else
        for (let k = 0; k < valueCount; k++)
          columnItemXml.push(
            k === 0
              ? `<i${repeats ? ` r="${repeats}"` : ""}>${xList([...positions.slice(repeats), 0])}</i>`
              : `<i r="${columnCount}" i="${k}">${xList([k])}</i>`,
          );
    }
    if (table.columnAxes.includes(null))
      for (let k = 0; k < valueCount; k++)
        columnItemXml.push(
          `<i t="grand"${k ? ` i="${k}"` : ""}>${xList([k])}</i>`,
        );
  }
  const widthOfOutput = output.lastCol - output.firstCol + 1;
  if (
    rowItemXml.length + 1 !== output.lastRow - output.firstRow + 1 ||
    Math.max(1, rowCount) + columnItemXml.length !== widthOfOutput
  )
    throw new Error("its layout does not match the Excel PivotTable layout");

  // The pivot fields.
  const pivotFieldXml = fields.map((name, column) => {
    const cacheField = cacheFields[column];
    const axis = definition.rowFields.includes(name)
      ? "axisRow"
      : definition.columnFields.includes(name)
        ? "axisCol"
        : filteredPageFields.includes(name)
          ? "axisPage"
          : undefined;
    const isData = dataFields.some((dataField) => dataField.field === name);
    const hidden = hiddenByField.get(name);
    const itemOrder = axisItemOrder.get(name);
    const visible = hidden
      ? cacheField.items.map((_, i) => i).filter((i) => !hidden.has(i))
      : [];
    const multiple = axis === "axisPage" && visible.length > 1;
    const items =
      axis && itemOrder
        ? `<items count="${itemOrder.length}">${itemOrder
            .map(
              (itemIndex) =>
                `<item${hidden?.has(itemIndex) && !(axis === "axisPage" && visible.length === 1) ? ' h="1"' : ""} x="${itemIndex}"/>`,
            )
            .join("")}</items>`
        : "";
    const attributes = [
      axis ? `axis="${axis}"` : "",
      isData ? 'dataField="1"' : "",
      'compact="0"',
      'outline="0"',
      multiple ? 'multipleItemSelectionAllowed="1"' : "",
      'showAll="0"',
      axis ? 'defaultSubtotal="0"' : "",
    ]
      .filter(Boolean)
      .join(" ");
    return items
      ? `<pivotField ${attributes}>${items}</pivotField>`
      : `<pivotField ${attributes}/>`;
  });

  const pageFieldXml = filteredPageFields.map((field) => {
    const hidden = hiddenByField.get(field);
    const cacheField = cacheFields[sourceColumn(field)];
    const visible = cacheField.items
      .map((_, i) => i)
      .filter((i) => !hidden.has(i));
    return `<pageField fld="${sourceColumn(field)}"${
      visible.length === 1
        ? ` item="${axisItemOrder.get(field).indexOf(visible[0])}"`
        : ""
    } hier="-1"/>`;
  });
  const label = (cacheField, itemIndex) =>
    isBlank(cacheField.items[itemIndex].source)
      ? "(blank)"
      : String(cacheField.items[itemIndex].source);
  const needed = filteredPageFields.length + 1;
  filteredPageFields.forEach((field, index) => {
    const cacheField = cacheFields[sourceColumn(field)];
    const visible = cacheField.items
      .map((_, i) => i)
      .filter((i) => !hiddenByField.get(field).has(i));
    const row = output.firstRow - needed + index;
    extraCells.push(
      { sheetIndex, address: cellAddress(row, output.firstCol), value: field },
      {
        sheetIndex,
        address: cellAddress(row, output.firstCol + 1),
        value:
          visible.length === 1
            ? label(cacheField, visible[0])
            : "(Multiple Items)",
      },
    );
  });

  const showRowTotals = definition.grandTotals !== false;
  const grandTotals = definition.grandTotals !== false;
  const records = source.rows.map(
    (_, index) =>
      `<r>${cacheFields.map((cacheField) => cacheField.recordXml(index)).join("")}</r>`,
  );
  return {
    sheetIndex,
    sheetName: sheet.name,
    name: definition.name,
    sourceSheetName: sourceSheet.name,
    sourceRef: `${cellAddress(range.firstRow, range.firstCol)}:${cellAddress(lastDataRow, range.lastCol)}`,
    recordCount: records.length,
    refreshedDate: pivot.refresh?.at,
    cacheFieldsXml: cacheFields.map((cacheField) => cacheField.definitionXml),
    recordsXml: records,
    pivotFieldXml,
    rowFieldIndexes: definition.rowFields.map(sourceColumn),
    columnFieldIndexes: [
      ...definition.columnFields.map(sourceColumn),
      ...(valueCount > 1 ? [-2] : []),
    ],
    rowItemXml,
    columnItemXml,
    pageFieldXml,
    dataFieldXml: dataFields.map(
      (dataField) =>
        `<dataField name="${xmlText(dataField.name)}" fld="${sourceColumn(dataField.field)}"${
          dataField.subtotal ? ` subtotal="${dataField.subtotal}"` : ""
        } baseField="0" baseItem="0"/>`,
    ),
    location: {
      ref: pivot.outputRange,
      firstHeaderRow: !columnCount && valueCount === 1 ? 1 : 0,
      firstDataRow: 1,
      firstDataCol: Math.max(1, rowCount),
      pageRows: filteredPageFields.length,
    },
    colGrandTotals: grandTotals,
    rowGrandTotals: showRowTotals,
    extraCells,
    notes: [pivot.chart ? "its PivotChart setting is not written" : ""].filter(
      Boolean,
    ),
  };
}

/**
 * Decides which pivots of the workbook can be written as Excel PivotTables.
 *
 * @param workbook  The normalized workbook.
 * @returns `{ plans, warnings, extraCells }`. Pivots that cannot be written are named in `warnings`
 *   and keep their output as plain cells.
 */
function planPivotExports(workbook) {
  const plans = [];
  const warnings = [];
  const extraCells = [];
  const usedNames = new Set();
  const dateSystem = normalizeDatePolicy(workbook.datePolicy).dateSystem;
  const skipped = [];
  workbook.sheets.forEach((sheet, sheetIndex) => {
    for (const pivot of sheet.pivots ?? []) {
      try {
        const lowerName = pivot.name.toLowerCase();
        if (usedNames.has(lowerName))
          throw new Error(
            "another PivotTable in the workbook has the same name, which Excel refuses",
          );
        const plan = planOnePivot(
          workbook,
          sheet,
          sheetIndex,
          pivot,
          dateSystem,
        );
        usedNames.add(lowerName);
        plans.push(plan);
        extraCells.push(...plan.extraCells);
      } catch (error) {
        skipped.push(pivot.name);
        warnings.push(
          `PivotTable "${pivot.name}" on sheet "${sheet.name}" was exported as plain cells without a PivotTable part: ${error.message}. Keep native JSON for its definition.`,
        );
      }
    }
  });
  if (plans.length)
    warnings.push(
      `${plans.length} PivotTable(s) (${plans
        .slice(0, 5)
        .map((plan) => `"${plan.name}"`)
        .join(
          ", ",
        )}${plans.length > 5 ? ", ..." : ""}) were written as Excel PivotTables with refresh-on-open, so Excel rebuilds them from the source data when the file is opened; the cells saved in the file are the values calculated here, and Excel's layout can differ from them (for example Excel adds a header row for column fields). The files were checked against the OOXML schema, openpyxl and LibreOffice, not opened in Excel; open the file in Excel and confirm each PivotTable before relying on it. Refresh evidence, freshness labels and PivotChart settings are not written.${
        plans.some((plan) => plan.notes.length)
          ? ` ${plans
              .filter((plan) => plan.notes.length)
              .map((plan) => `"${plan.name}": ${plan.notes.join(", ")}.`)
              .join(" ")}`
          : ""
      }`,
    );
  return { plans, warnings, extraCells, skipped };
}

/* ------------------------------------------------------------------ */
/* Export: package parts                                               */
/* ------------------------------------------------------------------ */

function addRelationship(entries, relsPath, type, target, prefix) {
  const xml = entries[relsPath]
    ? strFromU8(entries[relsPath])
    : `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="${relationshipsNamespace}"/>`;
  const used = new Set(
    [...xml.matchAll(/\bId="([^"]*)"/g)].map((match) => match[1]),
  );
  let number = 1;
  while (used.has(`${prefix}${number}`)) number++;
  const id = `${prefix}${number}`;
  const element = `<Relationship Id="${id}" Type="${type}" Target="${xmlText(target)}"/>`;
  entries[relsPath] = strToU8(
    /<Relationships\b[^>]*\/>/.test(xml)
      ? xml.replace(
          /<Relationships\b([^>]*)\/>/,
          (_, attributes) =>
            `<Relationships${attributes}>${element}</Relationships>`,
        )
      : xml.replace(/<\/Relationships>/, () => `${element}</Relationships>`),
  );
  return id;
}

const excelDateSerial = (isoText) => {
  const time = Date.parse(isoText);
  return Number.isFinite(time) ? time / 864e5 + 25569 : 45000;
};

/**
 * Adds the PivotTable parts for the planned pivots to the finished package: the three parts for
 * each pivot, the workbook's `pivotCaches`, every relationship and the content-type overrides.
 *
 * @param entries  Package entries; changed in place.
 * @param plans  `planPivotExports(...).plans`.
 */
function addPivotPartsToPackage(entries, plans) {
  if (!plans.length) return;
  let workbookXml = strFromU8(entries["xl/workbook.xml"]);
  const cacheElements = [];
  const overrides = [];
  const rootNamespaces = `xmlns="${spreadsheetNamespace}" xmlns:r="${officeRelationships}"`;
  plans.forEach((plan, planIndex) => {
    const number = planIndex + 1;
    const definitionPath = `xl/pivotCache/pivotCacheDefinition${number}.xml`;
    const recordsPath = `xl/pivotCache/pivotCacheRecords${number}.xml`;
    const tablePath = `xl/pivotTables/pivotTable${number}.xml`;
    // Cache records and definition.
    entries[recordsPath] = strToU8(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<pivotCacheRecords ${rootNamespaces} count="${plan.recordCount}">${plan.recordsXml.join("")}</pivotCacheRecords>`,
    );
    const recordsRelationship = "rId1";
    entries[`xl/pivotCache/_rels/pivotCacheDefinition${number}.xml.rels`] =
      strToU8(
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="${relationshipsNamespace}"><Relationship Id="${recordsRelationship}" Type="${officeRelationships}/pivotCacheRecords" Target="pivotCacheRecords${number}.xml"/></Relationships>`,
      );
    entries[definitionPath] = strToU8(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<pivotCacheDefinition ${rootNamespaces} r:id="${recordsRelationship}" refreshOnLoad="1" refreshedBy="Ledgerglass" refreshedDate="${excelDateSerial(plan.refreshedDate ?? "2024-01-01T00:00:00.000Z")}" createdVersion="6" refreshedVersion="6" minRefreshableVersion="3" recordCount="${plan.recordCount}"><cacheSource type="worksheet"><worksheetSource ref="${plan.sourceRef}" sheet="${xmlText(plan.sourceSheetName)}"/></cacheSource><cacheFields count="${plan.cacheFieldsXml.length}">${plan.cacheFieldsXml.join("")}</cacheFields></pivotCacheDefinition>`,
    );
    // Pivot table definition.
    const { location } = plan;
    const fieldsXml = (indexes) =>
      indexes.length
        ? `<rowFields count="${indexes.length}">${indexes.map((i) => `<field x="${i}"/>`).join("")}</rowFields>`
        : "";
    const rowFieldsXml = fieldsXml(plan.rowFieldIndexes);
    const columnFieldsXml = plan.columnFieldIndexes.length
      ? `<colFields count="${plan.columnFieldIndexes.length}">${plan.columnFieldIndexes.map((i) => `<field x="${i}"/>`).join("")}</colFields>`
      : "";
    entries[tablePath] = strToU8(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<pivotTableDefinition xmlns="${spreadsheetNamespace}" name="${xmlText(plan.name)}" cacheId="${number}" applyNumberFormats="0" applyBorderFormats="0" applyFontFormats="0" applyPatternFormats="0" applyAlignmentFormats="0" applyWidthHeightFormats="1" dataCaption="Values"${
        plan.rowGrandTotals ? "" : ' rowGrandTotals="0"'
      }${plan.colGrandTotals ? "" : ' colGrandTotals="0"'} updatedVersion="6" minRefreshableVersion="3" useAutoFormatting="1" itemPrintTitles="1" createdVersion="6" indent="0" compact="0" compactData="0" multipleFieldFilters="0"><location ref="${location.ref}" firstHeaderRow="${location.firstHeaderRow}" firstDataRow="${location.firstDataRow}" firstDataCol="${location.firstDataCol}"${
        location.pageRows
          ? ` rowPageCount="${location.pageRows}" colPageCount="1"`
          : ""
      }/><pivotFields count="${plan.pivotFieldXml.length}">${plan.pivotFieldXml.join("")}</pivotFields>${rowFieldsXml}<rowItems count="${plan.rowItemXml.length}">${plan.rowItemXml.join("")}</rowItems>${columnFieldsXml}<colItems count="${plan.columnItemXml.length}">${plan.columnItemXml.join("")}</colItems>${
        plan.pageFieldXml.length
          ? `<pageFields count="${plan.pageFieldXml.length}">${plan.pageFieldXml.join("")}</pageFields>`
          : ""
      }<dataFields count="${plan.dataFieldXml.length}">${plan.dataFieldXml.join("")}</dataFields><pivotTableStyleInfo name="PivotStyleLight16" showRowHeaders="1" showColHeaders="1" showRowStripes="0" showColStripes="0" showLastColumn="1"/></pivotTableDefinition>`,
    );
    entries[`xl/pivotTables/_rels/pivotTable${number}.xml.rels`] = strToU8(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="${relationshipsNamespace}"><Relationship Id="rId1" Type="${officeRelationships}/pivotCacheDefinition" Target="../pivotCache/pivotCacheDefinition${number}.xml"/></Relationships>`,
    );
    // Wiring.
    const workbookRelationship = addRelationship(
      entries,
      "xl/_rels/workbook.xml.rels",
      `${officeRelationships}/pivotCacheDefinition`,
      `pivotCache/pivotCacheDefinition${number}.xml`,
      "rIdLgPivotCache",
    );
    cacheElements.push(
      `<pivotCache cacheId="${number}" r:id="${workbookRelationship}"/>`,
    );
    addRelationship(
      entries,
      `xl/worksheets/_rels/sheet${plan.sheetIndex + 1}.xml.rels`,
      `${officeRelationships}/pivotTable`,
      `../pivotTables/pivotTable${number}.xml`,
      "rIdLgPivot",
    );
    overrides.push(
      [`/${definitionPath}`, contentTypes.cacheDefinition],
      [`/${recordsPath}`, contentTypes.cacheRecords],
      [`/${tablePath}`, contentTypes.pivotTable],
    );
  });
  const pivotCaches = `<pivotCaches>${cacheElements.join("")}</pivotCaches>`;
  if (!/xmlns:r=/.test(workbookXml.match(/<workbook\b[^>]*>/)?.[0] ?? ""))
    workbookXml = workbookXml.replace(
      /<workbook\b/,
      `<workbook xmlns:r="${officeRelationships}"`,
    );
  workbookXml = /<calcPr\b[^>]*\/>/.test(workbookXml)
    ? workbookXml.replace(
        /<calcPr\b[^>]*\/>/,
        (calcPr) => `${calcPr}${pivotCaches}`,
      )
    : workbookXml.replace(
        /<\/workbook>\s*$/,
        () => `${pivotCaches}</workbook>`,
      );
  entries["xl/workbook.xml"] = strToU8(workbookXml);
  let contentTypesXml = strFromU8(entries["[Content_Types].xml"]);
  contentTypesXml = contentTypesXml.replace(
    /<\/Types>\s*$/,
    () =>
      `${overrides
        .map(
          ([partName, type]) =>
            `<Override PartName="${partName}" ContentType="${type}"/>`,
        )
        .join("")}</Types>`,
  );
  entries["[Content_Types].xml"] = strToU8(contentTypesXml);
}

/* ------------------------------------------------------------------ */
/* Import                                                              */
/* ------------------------------------------------------------------ */

function parseTree(bytes) {
  const root = { local: "#document", attributes: {}, children: [] },
    stack = [root];
  parseXmlPartStrict(
    bytes,
    (tag) => {
      const attributes = {};
      for (const attribute of Object.values(tag.attributes))
        attributes[attribute.local] ??= attribute.value;
      const node = { local: tag.local, attributes, children: [] };
      stack.at(-1).children.push(node);
      stack.push(node);
    },
    () => {
      stack.pop();
    },
  );
  return root.children[0];
}
const childOf = (node, name) =>
  node?.children.find((child) => child.local === name);
const childrenOf = (node, name) =>
  node?.children.filter((child) => child.local === name) ?? [];
const flag = (value, fallback) =>
  value === undefined ? fallback : value === "1" || value === "true";

class UnsupportedPivot extends Error {}
const unsupported = (message) => {
  throw new UnsupportedPivot(message);
};

const supportedSubtotals = {
  undefined: "sum",
  sum: "sum",
  count: "count",
  average: "average",
  min: "min",
  max: "max",
};
const customFieldSubtotals = [
  "sumSubtotal",
  "countASubtotal",
  "avgSubtotal",
  "maxSubtotal",
  "minSubtotal",
  "productSubtotal",
  "countSubtotal",
  "stdDevSubtotal",
  "stdDevPSubtotal",
  "varSubtotal",
  "varPSubtotal",
];

/** The values of a cache field's shared items, in order. */
function readSharedItems(cacheField) {
  const sharedItems = childOf(cacheField, "sharedItems");
  return (sharedItems?.children ?? []).map((item) => {
    switch (item.local) {
      case "s":
        return { type: "s", value: item.attributes.v ?? "" };
      case "n":
        return { type: "n", value: Number(item.attributes.v) };
      case "b":
        return { type: "b", value: flag(item.attributes.v, false) };
      case "m":
        return { type: "m", value: null };
      case "d":
        return { type: "d", value: item.attributes.v };
      default:
        return unsupported("it has error items");
    }
  });
}

/** Source filters that select exactly the visible items of a field. */
function filtersForVisibleItems(field, items, visibleIndexes) {
  const visible = visibleIndexes.map((index) => items[index]);
  const hidden = items.filter((_, index) => !visibleIndexes.includes(index));
  if (!visible.length) unsupported(`every item of "${field}" is hidden`);
  if (!hidden.length) return [];
  if ([...visible, ...hidden].some((item) => item.type === "d"))
    unsupported(`the filter on date field "${field}" cannot be mapped`);
  const text = (item) => String(item.value).toLowerCase();
  const hiddenTexts = new Set(
    hidden.filter((item) => item.type !== "m").map(text),
  );
  const visibleTexts = new Set(
    visible.filter((item) => item.type !== "m").map(text),
  );
  if ([...visibleTexts].some((value) => hiddenTexts.has(value)))
    unsupported(
      `the filter on "${field}" separates items the application compares as equal text`,
    );
  if (visible.length === 1)
    return visible[0].type === "m"
      ? [{ field, operator: "blank" }]
      : [{ field, operator: "equals", value: visible[0].value }];
  return hidden.map((item) =>
    item.type === "m"
      ? { field, operator: "notBlank" }
      : { field, operator: "notEquals", value: item.value },
  );
}

/**
 * Reads one PivotTable into the application's pivot definition, or throws `UnsupportedPivot` with
 * the reason.
 */
function readPivotTable(tree, cacheTree, context) {
  const { sheets, createId } = context;
  if (tree.attributes.dataOnRows === "1")
    unsupported("its values are laid out on rows");
  for (const name of [
    "filters",
    "pivotHierarchies",
    "rowHierarchiesUsage",
    "colHierarchiesUsage",
  ])
    childOf(tree, name) && unsupported(`it uses ${name}`);
  const cacheSource = childOf(cacheTree, "cacheSource");
  if (cacheSource?.attributes.type !== "worksheet")
    unsupported("its source is not a worksheet range or table");
  const worksheetSource = childOf(cacheSource, "worksheetSource");
  if (!worksheetSource || worksheetSource.attributes.id)
    unsupported("its source is an external workbook");
  const cacheFields = childrenOf(
    childOf(cacheTree, "cacheFields"),
    "cacheField",
  );
  const fieldNames = cacheFields.map((field) => field.attributes.name);
  cacheFields.some(
    (field) =>
      field.attributes.formula !== undefined ||
      field.attributes.databaseField === "0" ||
      childOf(field, "fieldGroup"),
  ) && unsupported("it uses calculated fields or grouping");
  // Source.
  let source;
  if (worksheetSource.attributes.name) {
    const wanted = worksheetSource.attributes.name.toLowerCase();
    for (const candidate of sheets)
      for (const table of candidate.record.tables ?? [])
        if (table.name.toLowerCase() === wanted)
          source = {
            sheetId: candidate.record.id,
            range: table.range,
            tableId: table.id,
            sheet: candidate.record,
          };
    source ||
      unsupported(
        `its source "${worksheetSource.attributes.name}" is not a table`,
      );
  } else {
    const sourceSheet = sheets.find(
      (candidate) => candidate.record.name === worksheetSource.attributes.sheet,
    );
    sourceSheet || unsupported("its source sheet was not found");
    const ref = (worksheetSource.attributes.ref ?? "")
      .replace(/\$/g, "")
      .toUpperCase();
    /^[A-Z]{1,3}\d+:[A-Z]{1,3}\d+$/.test(ref) ||
      unsupported(
        `its source range "${worksheetSource.attributes.ref ?? ""}" is not a plain range`,
      );
    // A range that is a table's data body is that table (the application links a pivot to a table by range).
    const matchingTable = (sourceSheet.record.tables ?? []).find((table) => {
      if (table.range === ref) return true;
      if (!table.showTotals) return false;
      const bounds = parseRangeAddress(table.range);
      return (
        `${cellAddress(bounds.firstRow, bounds.firstCol)}:${cellAddress(bounds.lastRow - 1, bounds.lastCol)}` ===
        ref
      );
    });
    source = {
      sheetId: sourceSheet.record.id,
      range: matchingTable?.range ?? ref,
      ...(matchingTable ? { tableId: matchingTable.id } : {}),
      sheet: sourceSheet.record,
    };
  }
  const sourceRange = parseRangeAddress(source.range);
  if (sourceRange.lastCol - sourceRange.firstCol + 1 !== fieldNames.length)
    unsupported("its source range does not have one column per cache field");
  fieldNames.forEach((name, column) => {
    const header =
      source.sheet.cells[
        cellAddress(sourceRange.firstRow, sourceRange.firstCol + column)
      ]?.raw;
    typeof header === "string" &&
      !header.startsWith("=") &&
      header !== name &&
      unsupported(
        `the source header "${header}" no longer matches the cached field "${name}"`,
      );
  });

  // Fields and axes.
  const pivotFields = childrenOf(childOf(tree, "pivotFields"), "pivotField");
  if (pivotFields.length !== fieldNames.length)
    unsupported("its fields do not match the cache");
  pivotFields.forEach((pivotField) => {
    pivotField.attributes.sortType &&
      pivotField.attributes.sortType !== "manual" &&
      unsupported("it sorts a field");
    customFieldSubtotals.some((attribute) =>
      flag(pivotField.attributes[attribute], false),
    ) && unsupported("it uses custom subtotal functions");
    childOf(pivotField, "items")?.children.some((item) => item.attributes.n) &&
      unsupported("it renames items");
    pivotField.attributes.calculatedField === "1" &&
      unsupported("it has calculated fields");
  });
  const axisFields = (collection, kind) =>
    childrenOf(childOf(tree, collection), "field").map((field) =>
      Number(field.attributes.x),
    );
  const rowIndexes = axisFields("rowFields");
  let columnIndexes = axisFields("colFields");
  rowIndexes.includes(-2) &&
    unsupported("its values are placed among the row fields");
  const dataPosition = columnIndexes.indexOf(-2);
  dataPosition >= 0 &&
    dataPosition !== columnIndexes.length - 1 &&
    unsupported("its values are placed before other column fields");
  columnIndexes = columnIndexes.filter((index) => index >= 0);
  [...rowIndexes, ...columnIndexes].some(
    (index) => !Number.isInteger(index) || index >= fieldNames.length,
  ) && unsupported("an axis refers to a missing field");

  // Values.
  const dataFieldNodes = childrenOf(childOf(tree, "dataFields"), "dataField");
  dataFieldNodes.length || unsupported("it has no value field");
  const values = dataFieldNodes.map((dataField) => {
    const operation = supportedSubtotals[dataField.attributes.subtotal];
    operation ||
      unsupported(
        `the "${dataField.attributes.subtotal}" summary is not supported`,
      );
    const showDataAs = dataField.attributes.showDataAs;
    showDataAs &&
      showDataAs !== "normal" &&
      unsupported("it uses Show values as");
    const field = fieldNames[Number(dataField.attributes.fld)];
    field === undefined && unsupported("a value refers to a missing field");
    const value = { field, operation };
    const caption = dataField.attributes.name;
    caption && caption !== defaultValueLabel(value) && (value.name = caption);
    return value;
  });

  // Grand totals and subtotals.
  const rowTotals = flag(tree.attributes.rowGrandTotals, true);
  const columnTotals = flag(tree.attributes.colGrandTotals, true);
  let grandTotals = true;
  if (rowIndexes.length && columnIndexes.length) {
    rowTotals !== columnTotals &&
      unsupported("it shows grand totals for only one of rows and columns");
    grandTotals = columnTotals;
  } else if (rowIndexes.length) grandTotals = columnTotals;
  else if (columnIndexes.length) grandTotals = rowTotals;
  const subtotalFlags = (indexes) =>
    indexes
      .slice(0, -1)
      .map((index) =>
        flag(pivotFields[index].attributes.defaultSubtotal, true),
      );
  const subtotalChoices = [
    ...subtotalFlags(rowIndexes),
    ...subtotalFlags(columnIndexes),
  ];
  subtotalChoices.length &&
    new Set(subtotalChoices).size > 1 &&
    unsupported("it shows subtotals for some fields and not others");
  const subtotals = subtotalChoices[0] === true;

  // Filters: hidden items and page-field selections.
  const filters = [];
  const pageSelections = new Map(
    childrenOf(childOf(tree, "pageFields"), "pageField").map((pageField) => [
      Number(pageField.attributes.fld),
      pageField.attributes.item === undefined
        ? undefined
        : Number(pageField.attributes.item),
    ]),
  );
  pivotFields.forEach((pivotField, fieldIndex) => {
    const itemNodes = childrenOf(childOf(pivotField, "items"), "item").filter(
      (item) => item.attributes.t === undefined || item.attributes.t === "data",
    );
    const sharedItems = readSharedItems(cacheFields[fieldIndex]);
    const selected = pageSelections.get(fieldIndex);
    const hiddenPositions = itemNodes.flatMap((item, position) =>
      item.attributes.h === "1" ||
      (selected !== undefined && position !== selected)
        ? [position]
        : [],
    );
    if (!hiddenPositions.length) return;
    const visibleIndexes = itemNodes
      .filter((_, position) => !hiddenPositions.includes(position))
      .map((item) => Number(item.attributes.x));
    filters.push(
      ...filtersForVisibleItems(
        fieldNames[fieldIndex],
        sharedItems,
        visibleIndexes,
      ),
    );
  });

  const location = childOf(tree, "location")?.attributes.ref ?? "";
  const outputRange = location.replace(/\$/g, "").toUpperCase();
  /^[A-Z]{1,3}\d+:[A-Z]{1,3}\d+$/.test(outputRange) ||
    unsupported("its output range is missing");
  const outputBounds = parseRangeAddress(outputRange);
  (outputBounds.lastRow >= workbookLimits.maxRows ||
    outputBounds.lastCol >= workbookLimits.maxCols ||
    (outputBounds.lastRow - outputBounds.firstRow + 1) *
      (outputBounds.lastCol - outputBounds.firstCol + 1) >
      100000) &&
    unsupported("its output range is outside the worksheet limits");
  const definition = {
    name: (tree.attributes.name || "PivotTable").slice(0, 100),
    source: {
      sheetId: source.sheetId,
      range: source.range,
      ...(source.tableId ? { tableId: source.tableId } : {}),
    },
    rowFields: rowIndexes.map((index) => fieldNames[index]),
    columnFields: columnIndexes.map((index) => fieldNames[index]),
    values,
    ...(filters.length ? { filters } : {}),
    grandTotals,
    ...(subtotals ? { subtotals: true } : {}),
  };
  let normalized;
  try {
    normalized = normalizePivotDefinition(definition);
  } catch (error) {
    unsupported(`its definition is not valid here (${error.message})`);
  }
  const { destination, ...settings } = normalized;
  return {
    ...settings,
    id: createId(),
    outputRange,
    sourceRevision: 0,
  };
}

/**
 * Reads the PivotTables of an imported package into `sheetRecord.pivots`.
 *
 * @param context.entries  Package entries.
 * @param context.relationships  `readPackageRelationships(entries)` result.
 * @param context.sheets  `[{ record, path }]`: the application sheets and their part paths.
 * @param context.createId  Id generator.
 * @returns `{ warnings, importedParts }` where `importedParts` holds the part paths that became pivots.
 */
function importPivotTables(context) {
  const { entries, relationships, sheets } = context;
  const warnings = [];
  const importedParts = new Set();
  const skippedParts = new Set();
  for (const sheet of sheets) {
    const tableRelationships = relationships.relationships.filter(
      (relationship) =>
        relationship.owner === sheet.path &&
        !relationship.external &&
        relationship.type === `${officeRelationships}/pivotTable`,
    );
    for (const relationship of tableRelationships) {
      let name = relationship.target.split("/").pop();
      try {
        const tableBytes = entries[relationship.target];
        if (!tableBytes) unsupported("its part is missing");
        const tree = parseTree(tableBytes);
        name = tree.attributes.name ?? name;
        const cacheRelationship = relationships.relationships.find(
          (candidate) =>
            candidate.owner === relationship.target &&
            candidate.type === `${officeRelationships}/pivotCacheDefinition`,
        );
        const cacheBytes =
          cacheRelationship && entries[cacheRelationship.target];
        if (!cacheBytes) unsupported("its cache definition is missing");
        const cacheTree = parseTree(cacheBytes);
        const pivot = readPivotTable(tree, cacheTree, {
          ...context,
          sheetRecord: sheet.record,
        });
        sheet.record.pivots = [...(sheet.record.pivots ?? []), pivot];
        importedParts.add(relationship.target);
        importedParts.add(cacheRelationship.target);
        for (const cacheChild of relationships.relationships.filter(
          (candidate) =>
            candidate.owner === cacheRelationship.target &&
            candidate.type === `${officeRelationships}/pivotCacheRecords`,
        ))
          importedParts.add(cacheChild.target);
        warnings.push(
          `PivotTable "${pivot.name}" on sheet "${sheet.record.name}" was imported as a PivotTable definition (source ${sheet.record.id === pivot.source.sheetId ? "on this sheet" : "on another sheet"}, ${pivot.rowFields.length} row, ${pivot.columnFields.length} column and ${pivot.values.length} value field(s)${pivot.filters?.length ? `, ${pivot.filters.length} filter(s)` : ""}). Its result cells were kept as saved in the file and are not recalculated until you refresh it; the pivot cache records are not kept.`,
        );
      } catch (error) {
        skippedParts.add(relationship.target);
        warnings.push(
          `PivotTable "${name}" on sheet "${sheet.record.name}" was not imported as a PivotTable: ${error.message}. Its result cells were kept as values; the original file retains the PivotTable.`,
        );
      }
    }
  }
  return { warnings, importedParts };
}

/** Marks the pivot parts that became application pivots in the part inventory. */
function markImportedPivotParts(inventory, importedParts) {
  if (!importedParts.size) return summarizePreservedParts(inventory);
  for (const part of inventory.parts)
    if (importedParts.has(part.path)) {
      part.disposition = "flattened";
      part.reason = part.path.includes("pivotTables/")
        ? "Imported as a Ledgerglass PivotTable definition: source, row, column and value fields, grand totals and item filters. The result cells stay as values until the pivot is refreshed."
        : "Read to recover the PivotTable source; the cached items and records are not kept because the application recalculates the pivot from its source.";
      for (const feature of part.features) {
        feature.disposition = "flattened";
        feature.reason = part.reason;
      }
    }
  return summarizePreservedParts(inventory);
}

export {
  addPivotPartsToPackage,
  importPivotTables,
  isDateFormatCode,
  markImportedPivotParts,
  planPivotExports,
  serialToCacheDate,
};
