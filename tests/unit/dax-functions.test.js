import { afterEach, describe, expect, test, vi } from "vitest";
import {
  createBlankWorkbook,
  daxFunctionNames,
  getWorkbookCalculation,
  parseDaxExpression,
} from "../../src/app/03-workbook-model.js";
import {
  previewDataModelOutput,
  shiftIsoDates,
} from "../../src/app/14-dax-data-model-engine.js";

/*
 * A small model whose answers can be worked out by hand.
 *
 * Product: 1 Alpha (Hardware), 2 Beta (Hardware), 3 Gamma (Software)
 * Sales (ProductID, Qty, Price, Region, Note, Day):
 *   1  P1  10   2  East  rush  2024-01-15
 *   2  P1   5   2  West  -     2024-02-10
 *   3  P2   4   5  East  gift  2024-02-20
 *   4  P2   6   5  East  -     2024-03-05
 *   5  P3   2  50  West  bulk  2024-03-15
 *   6  P3   1  50  East  -     2024-04-01
 *   7  P1   3   2  East  -     2024-04-20
 *   8  P2   7   5  West  late  2024-05-02
 * Calendar: every day of 2024, with Year and Month columns.
 */
const products = [
  ["ProductID", "Name", "Category"],
  [1, "Alpha", "Hardware"],
  [2, "Beta", "Hardware"],
  [3, "Gamma", "Software"],
];
const defaultSales = [
  ["ProductID", "Qty", "Price", "Region", "Note", "Day"],
  [1, 10, 2, "East", "rush", "2024-01-15"],
  [1, 5, 2, "West", null, "2024-02-10"],
  [2, 4, 5, "East", "gift", "2024-02-20"],
  [2, 6, 5, "East", null, "2024-03-05"],
  [3, 2, 50, "West", "bulk", "2024-03-15"],
  [3, 1, 50, "East", null, "2024-04-01"],
  [1, 3, 2, "East", null, "2024-04-20"],
  [2, 7, 5, "West", "late", "2024-05-02"],
];

function calendarRows(from, to) {
  const rows = [["Date", "Year", "Month"]];
  for (
    let day = new Date(`${from}T00:00:00Z`);
    day <= new Date(`${to}T00:00:00Z`);
    day = new Date(day.getTime() + 864e5)
  )
    rows.push([
      day.toISOString().slice(0, 10),
      day.getUTCFullYear(),
      day.getUTCMonth() + 1,
    ]);
  return rows;
}

function buildModel({
  sales = defaultSales,
  calendar = ["2024-01-01", "2024-12-31"],
  measures = [],
  productColumns = [],
  salesColumns = [],
} = {}) {
  const workbook = createBlankWorkbook("DAX");
  const productSheet = workbook.sheets[0];
  const put = (sheet, rows) =>
    rows.forEach((row, rowIndex) =>
      row.forEach((raw, columnIndex) => {
        if (raw !== null)
          sheet.cells[`${"ABCDEFGH"[columnIndex]}${rowIndex + 1}`] = { raw };
      }),
    );
  put(productSheet, products);
  const salesSheet = { ...productSheet, id: "sales-sheet", name: "Sales", cells: {} };
  put(salesSheet, sales);
  const days = calendarRows(...calendar);
  const calendarSheet = {
    ...productSheet,
    id: "calendar-sheet",
    name: "Calendar",
    cells: {},
    rowCount: 600,
  };
  put(calendarSheet, days);
  workbook.sheets = [productSheet, salesSheet, calendarSheet];
  const definition = {
    engine: "ledgerglass-columnar-v1",
    name: "Hand model",
    tables: [
      {
        id: "products",
        name: "Product",
        sheetId: productSheet.id,
        range: "A1:C4",
        columns: [
          { name: "ProductID", type: "number", nullable: false },
          { name: "Name", type: "text", nullable: false },
          { name: "Category", type: "text", nullable: false },
          ...productColumns,
        ],
      },
      {
        id: "sales",
        name: "Sales",
        sheetId: salesSheet.id,
        range: `A1:F${sales.length}`,
        columns: [
          { name: "ProductID", type: "number", nullable: false },
          { name: "Qty", type: "number", nullable: false },
          { name: "Price", type: "number", nullable: false },
          { name: "Region", type: "text", nullable: false },
          { name: "Note", type: "text", nullable: true },
          { name: "Day", type: "date", nullable: false },
          ...salesColumns,
        ],
      },
      {
        id: "calendar",
        name: "Calendar",
        sheetId: calendarSheet.id,
        range: `A1:C${days.length}`,
        dateColumn: "Date",
        columns: [
          { name: "Date", type: "date", nullable: false },
          { name: "Year", type: "number", nullable: false },
          { name: "Month", type: "number", nullable: false },
        ],
      },
    ],
    relationships: [
      {
        id: "r1",
        one: { tableId: "products", column: "ProductID" },
        many: { tableId: "sales", column: "ProductID" },
        cardinality: "one-to-many",
        direction: "single",
      },
      {
        id: "r2",
        one: { tableId: "calendar", column: "Date" },
        many: { tableId: "sales", column: "Day" },
        cardinality: "one-to-many",
        direction: "single",
      },
    ],
    measures: measures.map(([id, expression]) => ({
      id,
      name: id,
      tableId: "sales",
      operation: "dax",
      expression,
    })),
  };
  return { workbook, definition };
}

/** Evaluates measures; returns the model result (rows, totals, diagnostics). */
function run(measures, { groupBy = [], filters = [], ...modelOptions } = {}) {
  const { workbook, definition } = buildModel({ measures, ...modelOptions });
  return previewDataModelOutput(workbook, {
    definition,
    query: { groupBy, filters, measureIds: measures.map(([id]) => id) },
    outputName: "Out",
  }).result;
}

/** The single total of one measure over the whole model. */
const total = (expression, options) => run([["m", expression]], options).totals[0];

/** Values of one calculated column. */
function column(table, name, type, expression, nullable = true, options = {}) {
  const definition = { name, type, nullable, expression };
  const result = run([], {
    ...options,
    [table === "sales" ? "salesColumns" : "productColumns"]: [definition],
  });
  expect(result.diagnostics).toEqual([]);
  return result.calculatedColumns.find((c) => c.name === name).values;
}

const by = (tableId, columnName) => [{ tableId, column: columnName }];
const rowsOf = (result) => result.rows.map((row) => [...row.keys, ...row.values]);

afterEach(() => vi.useRealTimers());

describe("the function list", () => {
  test("the original subset is kept and the requested functions are added", () => {
    const original = [
      "BLANK", "TRUE", "FALSE", "ISBLANK", "IF", "COALESCE", "DIVIDE", "SUM", "AVERAGE", "MIN", "MAX",
      "DISTINCTCOUNT", "COUNTROWS", "SUMX", "CALCULATE", "FILTER", "ALL", "RELATED", "SELECTEDVALUE", "TOTALYTD",
    ];
    const added = [
      "COUNT", "COUNTA", "AVERAGEX", "MINX", "MAXX", "COUNTX", "VALUES", "DISTINCT", "ALLEXCEPT", "RELATEDTABLE",
      "SWITCH", "AND", "OR", "CONCATENATE", "FORMAT", "LEFT", "RIGHT", "LEN", "UPPER", "LOWER", "DATE", "YEAR",
      "MONTH", "DAY", "TODAY", "DATESYTD", "SAMEPERIODLASTYEAR", "DATEADD",
    ];
    for (const name of [...original, ...added]) expect(daxFunctionNames).toHaveProperty(name);
    expect(Object.keys(daxFunctionNames)).toHaveLength(original.length + added.length);
    expect(Object.keys(daxFunctionNames)).toHaveLength(48);
  });

  test("argument counts are enforced and unknown functions still fail", () => {
    expect(() => parseDaxExpression("SWITCH(1, 2)")).toThrow(/SWITCH expects 3–33 arguments/);
    expect(() => parseDaxExpression("LEFT(Product[Name], 1, 2)")).toThrow(/LEFT expects 1–2 arguments/);
    expect(() => parseDaxExpression("TODAY(1)")).toThrow(/TODAY expects 0 arguments/);
    expect(() => parseDaxExpression("EARLIER(Sales[Qty])")).toThrow(/Unsupported function EARLIER/);
    expect(parseDaxExpression("DATEADD(Calendar[Date], -1, MONTH)").args[2]).toEqual({ kind: "literal", value: "MONTH" });
  });
});

describe("aggregators and iterators", () => {
  test("COUNT counts numbers and dates, COUNTA counts anything not blank", () => {
    expect(total("COUNT(Sales[Qty])")).toBe(8);
    expect(total("COUNT(Sales[Day])")).toBe(8);
    expect(total("COUNTA(Sales[Note])")).toBe(4);
    expect(total("COUNTA(Sales[Region])")).toBe(8);
    // Following the filter context: Hardware has notes rush, gift, late; Software has bulk.
    const result = run([["m", "COUNTA(Sales[Note])"]], { groupBy: by("products", "Category") });
    expect(rowsOf(result)).toEqual([["Hardware", 3], ["Software", 1]]);
  });

  test("COUNT refuses a text column", () => {
    const { workbook, definition } = buildModel({ measures: [["m", "COUNT(Sales[Region])"]] });
    const result = previewDataModelOutput(workbook, {
      definition,
      query: { groupBy: [], filters: [], measureIds: ["m"] },
      outputName: "Out",
    }).result;
    expect(result.complete).toBe(false);
    expect(JSON.stringify(result)).toContain("COUNT requires a number or date column");
  });

  test("AVERAGEX, MINX, MAXX and COUNTX iterate a table expression", () => {
    // Line values Qty*Price: 20, 10, 20, 30, 100, 50, 6, 35 (sum 271).
    expect(total("AVERAGEX(Sales, Sales[Qty] * Sales[Price])")).toBeCloseTo(271 / 8, 12);
    expect(total("MINX(Sales, Sales[Qty] * Sales[Price])")).toBe(6);
    expect(total("MAXX(Sales, Sales[Qty] * Sales[Price])")).toBe(100);
    expect(total("COUNTX(Sales, Sales[Qty])")).toBe(8);
    // East rows are 1, 3, 4, 6 and 7.
    expect(total('COUNTX(FILTER(Sales, Sales[Region] = "East"), Sales[Qty])')).toBe(5);
    expect(total('AVERAGEX(FILTER(Sales, Sales[Region] = "East"), Sales[Qty])')).toBe((10 + 4 + 6 + 1 + 3) / 5);
    // COUNTX counts numbers only, so a text expression counts nothing.
    expect(total("COUNTX(Sales, Sales[Region])")).toBeNull();
  });

  test("the iterators ignore blanks and return BLANK over no rows", () => {
    expect(total("MAXX(Sales, IF(Sales[Qty] > 6, Sales[Qty], BLANK()))")).toBe(10);
    expect(total("MINX(Sales, IF(Sales[Qty] > 6, Sales[Qty], BLANK()))")).toBe(7);
    expect(total("AVERAGEX(FILTER(Sales, Sales[Qty] > 100), Sales[Qty])")).toBeNull();
    expect(total("MINX(FILTER(Sales, Sales[Qty] > 100), Sales[Qty])")).toBeNull();
  });

  test("iterators follow the filter context of a group", () => {
    const result = run([["m", "MAXX(Sales, Sales[Qty] * Sales[Price])"]], { groupBy: by("sales", "Region") });
    // East lines: 20, 20, 30, 50, 6; West lines: 10, 100, 35.
    expect(rowsOf(result)).toEqual([["East", 50], ["West", 100]]);
  });
});

describe("CALCULATE, ALL, ALLEXCEPT, FILTER, VALUES and DISTINCT", () => {
  test("CALCULATE accepts several filters on different tables", () => {
    // East and Hardware: rows 1, 3, 4, 7 -> 10 + 4 + 6 + 3.
    expect(total('CALCULATE(SUM(Sales[Qty]), Sales[Region] = "East", Product[Category] = "Hardware")')).toBe(23);
    // A filter that matches no row gives BLANK.
    expect(total('CALCULATE(SUM(Sales[Qty]), Sales[Region] = "East", Product[Category] = "Nothing")')).toBeNull();
  });

  test("ALL and ALLEXCEPT remove the right filters", () => {
    // Query filter: only rows with a note (1, 3, 5, 8). Grouped by region.
    const options = {
      groupBy: by("sales", "Region"),
      filters: [{ tableId: "sales", column: "Note", operator: "notBlank" }],
    };
    const result = run(
      [
        ["plain", "SUM(Sales[Qty])"],
        ["allRegion", "CALCULATE(SUM(Sales[Qty]), ALL(Sales[Region]))"],
        ["exceptRegion", "CALCULATE(SUM(Sales[Qty]), ALLEXCEPT(Sales, Sales[Region]))"],
        ["allSales", "CALCULATE(SUM(Sales[Qty]), ALL(Sales))"],
      ],
      options,
    );
    expect(result.diagnostics).toEqual([]);
    // East: rows 1 and 3 -> 14; West: rows 5 and 8 -> 9.
    // ALL(Region) keeps the Note filter: 10 + 4 + 2 + 7 = 23 in both groups.
    // ALLEXCEPT(Sales, Region) drops the Note filter but keeps the group: East 24, West 14.
    // ALL(Sales) drops both: 38.
    expect(rowsOf(result)).toEqual([
      ["East", 14, 23, 24, 38],
      ["West", 9, 23, 14, 38],
    ]);
  });

  test("FILTER restricts the iterated rows", () => {
    expect(total("SUMX(FILTER(Sales, Sales[Qty] >= 5), Sales[Qty])")).toBe(10 + 5 + 6 + 7);
    expect(total("COUNTROWS(FILTER(Sales, Sales[Price] > 10))")).toBe(2);
  });

  test("VALUES and DISTINCT return the values visible in the context", () => {
    expect(total("COUNTROWS(VALUES(Sales[Region]))")).toBe(2);
    expect(total("COUNTROWS(DISTINCT(Sales[Region]))")).toBe(2);
    expect(total("COUNTROWS(VALUES(Product[Category]))")).toBe(2);
    // With only East rows in view each product category still has an East sale, but Region has one value.
    const east = { filters: [{ tableId: "sales", column: "Region", operator: "equals", value: "East" }] };
    expect(total("COUNTROWS(VALUES(Sales[Region]))", east)).toBe(1);
    expect(total("COUNTROWS(DISTINCT(Product))", east)).toBe(3);
    // Software's only East sale is row 6.
    const software = run([["m", "COUNTROWS(VALUES(Product[Name]))"]], { ...east, groupBy: by("products", "Category") });
    expect(rowsOf(software)).toEqual([["Hardware", 2], ["Software", 1]]);
  });

  test("an iterator over VALUES moves each value into the filter context", () => {
    // Per region: East 24, West 14; the sum over both is every unit sold, 38.
    expect(total("SUMX(VALUES(Sales[Region]), CALCULATE(SUM(Sales[Qty])))")).toBe(38);
    expect(total("MAXX(VALUES(Sales[Region]), CALCULATE(SUM(Sales[Qty])))")).toBe(24);
    expect(total("MINX(VALUES(Sales[Region]), CALCULATE(SUM(Sales[Qty])))")).toBe(14);
    expect(total("AVERAGEX(VALUES(Sales[Region]), CALCULATE(SUM(Sales[Qty])))")).toBe(19);
    expect(total("COUNTX(VALUES(Product[Category]), CALCULATE(SUM(Sales[Qty])))")).toBe(2);
  });

  test("VALUES works as a CALCULATE filter and DISTINCT dedupes whole rows", () => {
    expect(total("CALCULATE(SUM(Sales[Qty]), VALUES(Sales[Region]))")).toBe(38);
    expect(total("COUNTROWS(DISTINCT(Sales))")).toBe(8);
  });
});

describe("RELATED and RELATEDTABLE", () => {
  test("RELATED reads the one side from a calculated column", () => {
    const values = column("sales", "Category", "text", "RELATED(Product[Category])", false);
    expect(values).toEqual(["Hardware", "Hardware", "Hardware", "Hardware", "Software", "Software", "Hardware", "Hardware"]);
  });

  test("RELATEDTABLE returns the many-side rows of the current row", () => {
    const counts = column("products", "Orders", "number", "COUNTROWS(RELATEDTABLE(Sales))");
    expect(counts).toEqual([3, 3, 2]);
    const quantities = column("products", "Units", "number", "SUMX(RELATEDTABLE(Sales), Sales[Qty])");
    // Alpha 10 + 5 + 3, Beta 4 + 6 + 7, Gamma 2 + 1.
    expect(quantities).toEqual([18, 17, 3]);
    const east = column(
      "products",
      "EastOrders",
      "number",
      'COUNTROWS(FILTER(RELATEDTABLE(Sales), Sales[Region] = "East"))',
    );
    expect(east).toEqual([2, 2, 1]);
  });

  test("RELATEDTABLE needs a row context and a relationship", () => {
    const { workbook, definition } = buildModel({ measures: [["m", "COUNTROWS(RELATEDTABLE(Product))"]] });
    const result = previewDataModelOutput(workbook, {
      definition,
      query: { groupBy: [], filters: [], measureIds: ["m"] },
      outputName: "Out",
    }).result;
    expect(result.complete).toBe(false);
  });
});

describe("logic", () => {
  test("SWITCH matches values, supports a default and the SWITCH(TRUE()) pattern", () => {
    expect(column("sales", "RegionCode", "number", 'SWITCH(Sales[Region], "East", 1, "West", 2, 0)', false)).toEqual([
      1, 2, 1, 1, 2, 1, 1, 2,
    ]);
    // No default: no match is BLANK.
    expect(column("sales", "EastOnly", "number", 'SWITCH(Sales[Region], "East", 1)')).toEqual([
      1, null, 1, 1, null, 1, 1, null,
    ]);
    expect(
      column("sales", "Size", "text", 'SWITCH(TRUE(), Sales[Qty] >= 10, "big", Sales[Qty] >= 5, "mid", "small")', false),
    ).toEqual(["big", "mid", "small", "mid", "small", "small", "small", "mid"]);
    // Matching is case-insensitive like the equality operator.
    expect(column("sales", "Lower", "number", 'SWITCH("east", Sales[Region], 7, 0)', false)[0]).toBe(7);
  });

  test("AND, OR, NOT, ISBLANK, BLANK and COALESCE", () => {
    expect(column("sales", "Big", "boolean", 'AND(Sales[Qty] > 5, Sales[Region] = "East")', false)).toEqual([
      true, false, false, true, false, false, false, false,
    ]);
    expect(column("sales", "Either", "boolean", 'OR(Sales[Qty] > 5, Sales[Region] = "West")', false)).toEqual([
      true, true, false, true, true, false, false, true,
    ]);
    expect(column("sales", "HasNote", "boolean", "NOT(ISBLANK(Sales[Note]))", false)).toEqual([
      true, false, true, false, true, false, false, true,
    ]);
    expect(column("sales", "NoteOrNone", "text", 'COALESCE(Sales[Note], "none")', false)).toEqual([
      "rush", "none", "gift", "none", "bulk", "none", "none", "late",
    ]);
    expect(column("sales", "Maybe", "number", "IF(Sales[Qty] > 100, 1, BLANK())")).toEqual(Array(8).fill(null));
  });

  test("DIVIDE returns the alternate result or BLANK for a zero denominator", () => {
    expect(total("DIVIDE(SUM(Sales[Qty]), COUNT(Sales[Qty]))")).toBe(38 / 8);
    expect(total("DIVIDE(SUM(Sales[Qty]), 0)")).toBeNull();
    expect(total("DIVIDE(SUM(Sales[Qty]), 0, -1)")).toBe(-1);
  });
});

describe("text functions", () => {
  test("CONCATENATE, LEFT, RIGHT, LEN, UPPER and LOWER", () => {
    expect(column("products", "Label", "text", 'CONCATENATE(Product[Name], " - ")', false)).toEqual([
      "Alpha - ", "Beta - ", "Gamma - ",
    ]);
    expect(column("products", "Left", "text", "LEFT(Product[Name], 2)", false)).toEqual(["Al", "Be", "Ga"]);
    expect(column("products", "First", "text", "LEFT(Product[Name])", false)).toEqual(["A", "B", "G"]);
    expect(column("products", "Right", "text", "RIGHT(Product[Name], 3)", false)).toEqual(["pha", "eta", "mma"]);
    expect(column("products", "Long", "text", "LEFT(Product[Name], 99)", false)).toEqual(["Alpha", "Beta", "Gamma"]);
    expect(column("products", "None", "text", "RIGHT(Product[Name], 0)", false)).toEqual(["", "", ""]);
    expect(column("products", "Len", "number", "LEN(Product[Name])", false)).toEqual([5, 4, 5]);
    expect(column("products", "Up", "text", "UPPER(Product[Name])", false)).toEqual(["ALPHA", "BETA", "GAMMA"]);
    expect(column("products", "Low", "text", "LOWER(Product[Category])", false)).toEqual([
      "hardware", "hardware", "software",
    ]);
  });

  test("text functions treat BLANK as empty text and numbers as their text", () => {
    expect(column("sales", "Joined", "text", 'CONCATENATE("Q", Sales[Qty])', false)[0]).toBe("Q10");
    expect(column("sales", "NoteLen", "number", "LEN(Sales[Note])", false)).toEqual([4, 0, 4, 0, 4, 0, 0, 4]);
    expect(column("sales", "NoteUp", "text", "UPPER(Sales[Note])", false)[1]).toBe("");
    expect(column("sales", "Flag", "text", "CONCATENATE(Sales[Qty] > 5, Sales[Region])", false)[0]).toBe("TRUEEast");
  });

  test("a negative LEFT length is an error", () => {
    const { workbook, definition } = buildModel({
      productColumns: [{ name: "Bad", type: "text", nullable: false, expression: "LEFT(Product[Name], -1)" }],
    });
    expect(() =>
      previewDataModelOutput(workbook, {
        definition,
        query: { groupBy: [], filters: [], measureIds: [] },
        outputName: "Out",
      }).result,
    ).not.toThrow();
    const result = previewDataModelOutput(workbook, {
      definition,
      query: { groupBy: [], filters: [], measureIds: [] },
      outputName: "Out",
    }).result;
    expect(result.complete).toBe(false);
    expect(JSON.stringify(result)).toContain("cannot be negative");
  });
});

describe("FORMAT", () => {
  test("number, percent and date patterns", () => {
    expect(column("sales", "Money", "text", 'FORMAT(Sales[Qty] * 1000.5, "#,##0.00")', false).slice(0, 2)).toEqual([
      "10,005.00", "5,002.50",
    ]);
    expect(column("sales", "Pct", "text", 'FORMAT(Sales[Qty] / 100, "0.0%")', false).slice(0, 2)).toEqual(["10.0%", "5.0%"]);
    expect(column("sales", "Whole", "text", 'FORMAT(Sales[Qty], "000")', false).slice(0, 2)).toEqual(["010", "005"]);
    // ISO date strings are dates.
    expect(column("sales", "Dated", "text", 'FORMAT(Sales[Day], "dd/mm/yyyy")', false).slice(0, 2)).toEqual([
      "15/01/2024", "10/02/2024",
    ]);
    expect(column("sales", "Month", "text", 'FORMAT(Sales[Day], "mmm yyyy")', false)[0]).toBe("Jan 2024");
  });

  test("named formats and BLANK", () => {
    expect(column("sales", "Fixed", "text", 'FORMAT(Sales[Qty] * 1.5, "Fixed")', false)[0]).toBe("15.00");
    expect(column("sales", "Standard", "text", 'FORMAT(Sales[Qty] * 1000, "Standard")', false)[0]).toBe("10,000.00");
    expect(column("sales", "YesNo", "text", 'FORMAT(Sales[Qty] > 5, "Yes/No")', false).slice(0, 3)).toEqual([
      "Yes", "No", "No",
    ]);
    expect(column("sales", "Blank", "text", 'FORMAT(BLANK(), "0.00")', false)[0]).toBe("");
    // Text passes through unchanged.
    expect(column("sales", "Plain", "text", 'FORMAT(Sales[Region], "0.00")', false)[0]).toBe("East");
  });

  test("FORMAT gives the same text as the worksheet TEXT function", () => {
    const patterns = [
      [1234.5678, "#,##0.00"],
      [0.256, "0.0%"],
      [7, "0000"],
      [-42.5, "0.0"],
      [1234567, "#,##0"],
      [0.5, "0.00E+00"],
    ];
    const workbook = createBlankWorkbook("TEXT");
    patterns.forEach(([value, pattern], index) => {
      workbook.sheets[0].cells[`A${index + 1}`] = { raw: `=TEXT(${value},"${pattern}")` };
    });
    const { calculator } = getWorkbookCalculation(workbook);
    const worksheetText = patterns.map((unused, index) => calculator.getTypedValue(workbook.sheets[0].id, `A${index + 1}`).value);
    const daxText = column(
      "products",
      "Formatted",
      "text",
      "CONCATENATE(" + patterns.map(([value, pattern]) => `FORMAT(${value}, "${pattern}")`).join(' & "|" & ') + ', "")',
      false,
    )[0];
    expect(daxText).toBe(worksheetText.join("|"));
    expect(worksheetText[0]).toBe("1,234.57");
  });
});

describe("date functions", () => {
  test("YEAR, MONTH and DAY read an ISO date", () => {
    expect(column("sales", "Year", "number", "YEAR(Sales[Day])", false)).toEqual(Array(8).fill(2024));
    expect(column("sales", "Month", "number", "MONTH(Sales[Day])", false)).toEqual([1, 2, 2, 3, 3, 4, 4, 5]);
    expect(column("sales", "DayNo", "number", "DAY(Sales[Day])", false)).toEqual([15, 10, 20, 5, 15, 1, 20, 2]);
    expect(column("sales", "NoYear", "number", "YEAR(BLANK())")).toEqual(Array(8).fill(null));
  });

  test("DATE builds a date and rolls months and days over", () => {
    expect(column("products", "D", "date", "DATE(2024, 5, 17)", false)[0]).toBe("2024-05-17");
    // Month 14 of 2024 is February 2025; day 35 of February 2025 is 7 March 2025.
    expect(column("products", "Rolled", "date", "DATE(2024, 14, 35)", false)[0]).toBe("2025-03-07");
    // 2024 is a leap year: 30 February is 1 March.
    expect(column("products", "Leap", "date", "DATE(2024, 2, 30)", false)[0]).toBe("2024-03-01");
    expect(column("products", "NextYear", "date", "DATE(YEAR(DATE(2024, 12, 31)) + 1, 1, 1)", false)[0]).toBe("2025-01-01");
  });

  test("a date column can be compared with DATE in a filter", () => {
    expect(total("CALCULATE(SUM(Sales[Qty]), Sales[Day] >= DATE(2024, 3, 1))")).toBe(6 + 2 + 1 + 3 + 7);
    expect(total("CALCULATE(SUM(Sales[Qty]), YEAR(Sales[Day]) = 2024, MONTH(Sales[Day]) = 2)")).toBe(5 + 4);
  });

  test("TODAY follows the workbook clock", () => {
    vi.useFakeTimers({ toFake: ["Date"] });
    vi.setSystemTime(new Date("2024-06-15T12:00:00Z"));
    expect(column("products", "Today", "date", "TODAY()", false)[0]).toBe("2024-06-15");
    expect(column("products", "YearNow", "number", "YEAR(TODAY())", false)[0]).toBe(2024);
  });

  test("the interval shift helper keeps whole months whole and clamps month ends", () => {
    const days = (from, to) => {
      const list = [];
      for (let day = new Date(`${from}T00:00:00Z`); day <= new Date(`${to}T00:00:00Z`); day = new Date(day.getTime() + 864e5))
        list.push(day.toISOString().slice(0, 10));
      return list;
    };
    const sorted = (set) => [...set].sort();
    // One day: 31 January plus one month is the end of February (2024 is a leap year).
    expect(sorted(shiftIsoDates(["2024-01-31"], 1, "MONTH"))).toEqual(["2024-02-29"]);
    expect(sorted(shiftIsoDates(["2024-03-31"], -1, "MONTH"))).toEqual(["2024-02-29"]);
    expect(sorted(shiftIsoDates(["2024-02-29"], -1, "YEAR"))).toEqual(["2023-02-28"]);
    expect(sorted(shiftIsoDates(["2023-12-31"], 1, "DAY"))).toEqual(["2024-01-01"]);
    expect(sorted(shiftIsoDates(["2024-01-15"], -1, "QUARTER"))).toEqual(["2023-10-15"]);
    // A whole month moves as a whole month, whatever its length.
    expect(sorted(shiftIsoDates(days("2024-02-01", "2024-02-29"), 1, "MONTH"))).toEqual(days("2024-03-01", "2024-03-31"));
    expect(sorted(shiftIsoDates(days("2024-03-01", "2024-03-31"), -1, "MONTH"))).toEqual(days("2024-02-01", "2024-02-29"));
    // A whole year moves to the same whole year.
    expect(sorted(shiftIsoDates(days("2024-01-01", "2024-12-31"), -1, "YEAR"))).toEqual(days("2023-01-01", "2023-12-31"));
    // Out-of-range years are dropped.
    expect(shiftIsoDates(["0001-01-01"], -1, "YEAR").size).toBe(0);
  });
});

describe("time intelligence over the marked calendar", () => {
  const byMonth = by("calendar", "Month");

  test("TOTALYTD and DATESYTD accumulate from 1 January", () => {
    const result = run(
      [
        ["total", "TOTALYTD(SUM(Sales[Qty]), Calendar[Date])"],
        ["datesytd", "CALCULATE(SUM(Sales[Qty]), DATESYTD(Calendar[Date]))"],
      ],
      { groupBy: byMonth },
    );
    expect(result.diagnostics).toEqual([]);
    // Cumulative units: Jan 10; Feb +5 +4 = 19; Mar +6 +2 = 27; Apr +1 +3 = 31; May +7 = 38.
    expect(rowsOf(result)).toEqual([
      [1, 10, 10],
      [2, 19, 19],
      [3, 27, 27],
      [4, 31, 31],
      [5, 38, 38],
    ]);
  });

  test("DATEADD shifts the visible dates by days, months, quarters and years", () => {
    const measures = [
      ["prevMonth", "CALCULATE(SUM(Sales[Qty]), DATEADD(Calendar[Date], -1, MONTH))"],
      ["nextMonth", "CALCULATE(SUM(Sales[Qty]), DATEADD(Calendar[Date], 1, MONTH))"],
      ["prevQuarter", "CALCULATE(SUM(Sales[Qty]), DATEADD(Calendar[Date], -1, QUARTER))"],
      ["nextYear", "CALCULATE(SUM(Sales[Qty]), DATEADD(Calendar[Date], 1, YEAR))"],
    ];
    const result = run(measures, { groupBy: byMonth });
    expect(result.diagnostics).toEqual([]);
    // Units per month: Jan 10, Feb 9, Mar 8, Apr 4, May 7. A month outside 2024 is empty (BLANK).
    expect(rowsOf(result)).toEqual([
      [1, null, 9, null, null],
      [2, 10, 8, null, null],
      [3, 9, 4, null, null],
      [4, 8, 7, 10, null],
      [5, 4, null, 9, null],
    ]);
  });

  test("DATEADD by days works on a single date", () => {
    const result = run(
      [["m", "CALCULATE(SUM(Sales[Qty]), DATEADD(Calendar[Date], -26, DAY))"]],
      { filters: [{ tableId: "calendar", column: "Date", operator: "equals", value: "2024-02-10" }] },
    );
    // 10 February minus 26 days is 15 January: 10 units.
    expect(result.totals).toEqual([10]);
  });

  test("SAMEPERIODLASTYEAR needs the earlier year in the calendar and drops dates it lacks", () => {
    const sales = [
      ["ProductID", "Qty", "Price", "Region", "Note", "Day"],
      [1, 3, 2, "East", null, "2023-03-10"],
      [1, 4, 2, "East", null, "2023-04-15"],
      [1, 7, 2, "East", null, "2023-12-25"],
      [1, 5, 2, "East", null, "2024-02-10"],
      [1, 6, 2, "East", null, "2024-03-05"],
      [1, 8, 2, "East", null, "2024-04-20"],
    ];
    const result = run(
      [
        ["lastYear", "CALCULATE(SUM(Sales[Qty]), SAMEPERIODLASTYEAR(Calendar[Date]))"],
        ["now", "SUM(Sales[Qty])"],
      ],
      {
        sales,
        calendar: ["2023-03-01", "2024-04-30"],
        groupBy: [...by("calendar", "Year"), ...by("calendar", "Month")],
      },
    );
    expect(result.diagnostics).toEqual([]);
    // Group (year, month): last year's units, this period's units.
    expect(rowsOf(result)).toEqual([
      [2023, 3, null, 3],
      [2023, 4, null, 4],
      [2023, 12, null, 7],
      [2024, 2, null, 5],
      [2024, 3, 3, 6],
      [2024, 4, 4, 8],
    ]);
  });

  test("year-to-date over a calendar that starts mid-year is refused rather than undercounted", () => {
    const sales = [
      ["ProductID", "Qty", "Price", "Region", "Note", "Day"],
      [1, 3, 2, "East", null, "2023-03-10"],
      [1, 6, 2, "East", null, "2024-03-05"],
    ];
    const options = { sales, calendar: ["2023-03-01", "2024-04-30"], groupBy: by("calendar", "Year") };
    for (const expression of [
      "TOTALYTD(SUM(Sales[Qty]), Calendar[Date])",
      "CALCULATE(SUM(Sales[Qty]), DATESYTD(Calendar[Date]))",
    ]) {
      const result = run([["m", expression]], options);
      expect(result.complete).toBe(false);
      expect(JSON.stringify(result)).toContain("include 1 January 2023");
    }
    // The 2024 YTD alone is fine because the calendar covers 1 January 2024.
    const fine = run([["m", "TOTALYTD(SUM(Sales[Qty]), Calendar[Date])"]], {
      sales,
      calendar: ["2023-01-01", "2024-04-30"],
      groupBy: by("calendar", "Year"),
    });
    expect(rowsOf(fine)).toEqual([[2023, 3], [2024, 6]]);
  });

  test("time intelligence needs the marked date column", () => {
    const result = run([["m", "CALCULATE(SUM(Sales[Qty]), DATESYTD(Sales[Day]))"]], { groupBy: byMonth });
    expect(result.complete).toBe(false);
    expect(JSON.stringify(result)).toContain("marked physical calendar date column");
  });

  test("a calendar with a gap is refused", () => {
    const { workbook, definition } = buildModel({ measures: [["m", "CALCULATE(SUM(Sales[Qty]), DATESYTD(Calendar[Date]))"]] });
    // Remove 20 January from the calendar sheet (row 21: header + 20 days).
    delete workbook.sheets[2].cells.A21;
    delete workbook.sheets[2].cells.B21;
    delete workbook.sheets[2].cells.C21;
    const result = previewDataModelOutput(workbook, {
      definition,
      query: { groupBy: [], filters: [], measureIds: ["m"] },
      outputName: "Out",
    }).result;
    expect(result.complete).toBe(false);
  });
});
