import { describe, expect, test } from "vitest";
import {
  buildPivotTableOutput,
  builtinFunctionNames,
  createBlankWorkbook,
  getWorkbookCalculation,
} from "../../src/app/03-workbook-model.js";
import {
  advancedFunctionNames,
  advancedFunctionSignatures,
  advancedFunctionTestHooks,
  evaluateAdvancedFunction,
} from "../../src/app/02c-advanced-functions.js";

const columnName = (index) => String.fromCharCode(65 + index);

function reader(workbook, sheetId) {
  const { calculator } = getWorkbookCalculation(workbook);
  const typed = (address) => calculator.getTypedValue(sheetId, address);
  return {
    typed,
    value: (address) => typed(address).value,
    /** The values of a rows x columns block whose top-left cell is `start` (like "F1"). */
    grid: (start, rows, columns) => {
      const firstColumn = start.charCodeAt(0) - 65;
      const firstRow = Number(start.slice(1));
      return Array.from({ length: rows }, (unused, row) =>
        Array.from(
          { length: columns },
          (unused2, column) =>
            typed(`${columnName(firstColumn + column)}${firstRow + row}`).value,
        ),
      );
    },
  };
}

/** Calculates a one-sheet workbook; `cells` maps address to raw value or formula. */
function calculate(cells) {
  const workbook = createBlankWorkbook("Unit");
  const sheet = workbook.sheets[0];
  for (const [address, raw] of Object.entries(cells))
    sheet.cells[address] = { raw };
  return reader(workbook, sheet.id);
}

const regionSales = {
  A1: "Region",
  B1: "Sales",
  A2: "East",
  B2: 10,
  A3: "West",
  B3: 20,
  A4: "East",
  B4: 30,
  A5: "West",
  B5: 40,
  A6: "North",
  B6: 5,
};

describe("registration", () => {
  test("every new function is a builtin with an argument signature", () => {
    for (const name of advancedFunctionNames) {
      expect(builtinFunctionNames).toContain(name);
      expect(advancedFunctionSignatures[name]).toBeTypeOf("string");
    }
    expect(advancedFunctionNames).toHaveLength(20);
  });
});

describe("regular expressions", () => {
  test("REGEXTEST honours the case-sensitivity argument", () => {
    const { value } = calculate({
      A1: "abc",
      B1: '=REGEXTEST(A1,"B")',
      B2: '=REGEXTEST(A1,"B",1)',
      B3: '=REGEXTEST(A1,"^a.c$")',
      B4: '=REGEXTEST(A1,"[0-9]")',
      B5: '=REGEXTEST(A1,"b",2)',
    });
    expect(value("B1")).toBe(false);
    expect(value("B2")).toBe(true);
    expect(value("B3")).toBe(true);
    expect(value("B4")).toBe(false);
    expect(value("B5")).toBe("#VALUE!");
  });

  test("REGEXTEST over a range spills one result per cell", () => {
    const { grid } = calculate({
      A1: "a1",
      A2: "bb",
      A3: "c3",
      B1: '=REGEXTEST(A1:A3,"\\d")',
    });
    expect(grid("B1", 3, 1)).toEqual([[true], [false], [true]]);
  });

  test("REGEXEXTRACT returns the first match, all matches or the capture groups", () => {
    const { value, grid } = calculate({
      A1: "Order 123 shipped, order 456 pending",
      B1: '=REGEXEXTRACT(A1,"\\d+")',
      B2: '=REGEXEXTRACT(A1,"\\d+",1)',
      B3: '=REGEXEXTRACT("2024-05-17","(\\d+)-(\\d+)-(\\d+)",2)',
      B4: '=REGEXEXTRACT(A1,"zzz")',
      B5: '=REGEXEXTRACT(A1,"order",0,1)',
      B6: '=REGEXEXTRACT(A1,"\\d+",2)',
    });
    expect(value("B1")).toBe("123");
    expect(grid("B2", 1, 2)).toEqual([["123", "456"]]);
    expect(grid("B3", 1, 3)).toEqual([["2024", "05", "17"]]);
    expect(value("B4")).toBe("#N/A");
    // Case-insensitive finds "Order" first.
    expect(value("B5")).toBe("Order");
    // Capture-group mode with no group in the pattern is an error.
    expect(value("B6")).toBe("#VALUE!");
  });

  test("REGEXREPLACE replaces all, the nth or the nth from the end, with $n groups", () => {
    const { value } = calculate({
      B1: '=REGEXREPLACE("a1b22c333","\\d+","#")',
      B2: '=REGEXREPLACE("a1b22c333","\\d+","#",2)',
      B3: '=REGEXREPLACE("a1b22c333","\\d+","#",-1)',
      B4: '=REGEXREPLACE("John Smith","(\\w+) (\\w+)","$2, $1")',
      B5: '=REGEXREPLACE("Hello","L","_",0,1)',
      B6: '=REGEXREPLACE("Hello","L","_")',
      B7: '=REGEXREPLACE("abc","x","y")',
      B8: '=REGEXREPLACE("abc","(","y")',
    });
    expect(value("B1")).toBe("a#b#c#");
    expect(value("B2")).toBe("a1b#c333");
    expect(value("B3")).toBe("a1b22c#");
    expect(value("B4")).toBe("Smith, John");
    expect(value("B5")).toBe("He__o");
    expect(value("B6")).toBe("Hello");
    expect(value("B7")).toBe("abc");
    expect(value("B8")).toBe("#VALUE!");
  });

  test("an unsupported or runaway pattern is a #VALUE! rather than a hang", () => {
    const { value } = calculate({
      B1: '=REGEXTEST("aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaab","(a+)+$")',
      B2: '=REGEXTEST("aaa","(?>a+)")',
      B3: '=REGEXTEST("aaa","a++")',
    });
    expect(value("B1")).toBe("#VALUE!");
    expect(value("B2")).toBe("#VALUE!");
    expect(value("B3")).toBe("#VALUE!");
  });

  test("PCRE syntax is translated where JavaScript has an equivalent", () => {
    const { translatePcre } = advancedFunctionTestHooks;
    const run = (pattern, text, insensitive = false) => {
      const { source, flags } = translatePcre(pattern, insensitive);
      return new RegExp(source, flags).test(text);
    };
    expect(run("(?i)abc", "ABC")).toBe(true);
    expect(run("\\Aabc\\z", "abc")).toBe(true);
    expect(run("\\Aabc\\z", "xabc")).toBe(false);
    expect(run("^[[:digit:]]+$", "123")).toBe(true);
    expect(run("^[[:alpha:]]+$", "12")).toBe(false);
    expect(run("(?P<year>\\d{4})-(?P=year)", "2024-2024")).toBe(true);
    expect(run("\\Qa.b\\E", "a.b")).toBe(true);
    expect(run("\\Qa.b\\E", "axb")).toBe(false);
    // PCRE $ also matches before a final newline.
    expect(run("abc$", "abc\n")).toBe(true);
    expect(() => translatePcre("(?>a)", false)).toThrow();
    expect(() => translatePcre("a*+", false)).toThrow();
  });
});

describe("PERCENTOF and TRIMRANGE", () => {
  test("PERCENTOF is the subset's sum over the whole's sum", () => {
    const { value } = calculate({
      A1: 10,
      A2: 20,
      A3: 30,
      A4: 40,
      B1: "=PERCENTOF(A1:A2,A1:A4)",
      B2: "=PERCENTOF(A1,A1:A4)",
      B3: "=PERCENTOF(A1,C1:C2)",
    });
    expect(value("B1")).toBeCloseTo(0.3, 12);
    expect(value("B2")).toBeCloseTo(0.1, 12);
    expect(value("B3")).toBe("#DIV/0!");
  });

  test("TRIMRANGE removes blank edges", () => {
    const { grid } = calculate({
      B2: 1,
      C2: 2,
      B3: 3,
      C3: 4,
      F1: "=TRIMRANGE(A1:D5)",
    });
    expect(grid("F1", 2, 2)).toEqual([
      [1, 2],
      [3, 4],
    ]);
  });

  test("the mode arguments choose which edges are trimmed", () => {
    const cells = { B2: 1, C2: 2, B3: 3, C3: 4 };
    // Rows trimmed at the top only (1), columns not at all (0): rows 2..5, columns A..D.
    const rowsOnly = calculate({ ...cells, F1: "=TRIMRANGE(A1:D5,1,0)" });
    // (Blank cells inside a returned array show as 0, as they do in Excel.)
    expect(rowsOnly.grid("F1", 4, 4)[0]).toEqual([0, 1, 2, 0]);
    // Columns only, both ends: rows 1..5, columns B..C.
    const columnsOnly = calculate({ ...cells, F1: "=TRIMRANGE(A1:D5,0,3)" });
    expect(columnsOnly.grid("F1", 5, 2)).toEqual([
      [0, 0],
      [1, 2],
      [3, 4],
      [0, 0],
      [0, 0],
    ]);
  });

  test("an all-blank range has nothing left to return", () => {
    const { value } = calculate({ F1: "=TRIMRANGE(A1:C3)" });
    expect(value("F1")).toBe("#CALC!");
  });
});

describe("GROUPBY", () => {
  test("groups, sorts ascending by label and adds a grand total", () => {
    const { grid } = calculate({
      ...regionSales,
      D1: "=GROUPBY(A2:A6,B2:B6,SUM)",
    });
    expect(grid("D1", 4, 2)).toEqual([
      ["East", 40],
      ["North", 5],
      ["West", 60],
      ["Total", 105],
    ]);
  });

  test("shows the headers, drops the totals and sorts by value descending", () => {
    const { grid } = calculate({
      ...regionSales,
      D1: "=GROUPBY(A1:A6,B1:B6,SUM,3,0,-2)",
    });
    expect(grid("D1", 4, 2)).toEqual([
      ["Region", "Sales"],
      ["West", 60],
      ["East", 40],
      ["North", 5],
    ]);
  });

  test("a negative total depth puts the grand total on top", () => {
    const { grid } = calculate({
      ...regionSales,
      D1: "=GROUPBY(A2:A6,B2:B6,SUM,0,-1)",
    });
    expect(grid("D1", 4, 2)).toEqual([
      ["Total", 105],
      ["East", 40],
      ["North", 5],
      ["West", 60],
    ]);
  });

  test("accepts a LAMBDA, a function name and a filter array", () => {
    const { grid } = calculate({
      ...regionSales,
      D1: "=GROUPBY(A2:A6,B2:B6,LAMBDA(v,MAX(v)-MIN(v)),0,0)",
      G1: "=GROUPBY(A2:A6,B2:B6,AVERAGE,0,0)",
      J1: "=GROUPBY(A2:A6,B2:B6,COUNT,0,0)",
      L1: "=GROUPBY(A2:A6,B2:B6,SUM,0,0,,B2:B6>=20)",
    });
    expect(grid("D1", 3, 2)).toEqual([
      ["East", 20],
      ["North", 0],
      ["West", 20],
    ]);
    expect(grid("G1", 3, 2)).toEqual([
      ["East", 20],
      ["North", 5],
      ["West", 30],
    ]);
    expect(grid("J1", 3, 2)).toEqual([
      ["East", 2],
      ["North", 1],
      ["West", 2],
    ]);
    expect(grid("L1", 2, 2)).toEqual([
      ["East", 30],
      ["West", 60],
    ]);
  });

  test("two row fields with subtotals (total depth 2)", () => {
    const { grid } = calculate({
      A1: "North",
      B1: "A",
      C1: 10,
      A2: "South",
      B2: "A",
      C2: 4,
      A3: "North",
      B3: "B",
      C3: 7,
      A4: "South",
      B4: "B",
      C4: 3,
      A5: "North",
      B5: "A",
      C5: 1,
      E1: "=GROUPBY(A1:B5,C1:C5,SUM,0,2)",
    });
    expect(grid("E1", 7, 3)).toEqual([
      ["North", "A", 11],
      ["North", "B", 7],
      ["North Total", "", 18],
      ["South", "A", 4],
      ["South", "B", 3],
      ["South Total", "", 7],
      ["Total", "", 25],
    ]);
  });

  test("PERCENTOF as the function gives each group's share of the whole", () => {
    const { grid } = calculate({
      ...regionSales,
      D1: "=GROUPBY(A2:A6,B2:B6,PERCENTOF,0,0)",
    });
    const [east, north, west] = grid("D1", 3, 2);
    expect(east[1]).toBeCloseTo(40 / 105, 12);
    expect(north[1]).toBeCloseTo(5 / 105, 12);
    expect(west[1]).toBeCloseTo(60 / 105, 12);
  });

  test("mismatched inputs, an empty filter and a missing function are errors", () => {
    const { value } = calculate({
      ...regionSales,
      D1: "=GROUPBY(A2:A6,B2:B5,SUM)",
      F1: "=GROUPBY(A2:A6,B2:B6,SUM,0,1,,B2:B6>100)",
      H1: "=GROUPBY(A2:A6,B2:B6)",
    });
    expect(value("D1")).toBe("#VALUE!");
    expect(value("F1")).toBe("#CALC!");
    expect(value("H1")).toBe("#VALUE!");
  });
});

describe("PIVOTBY", () => {
  const cells = {
    A1: "North",
    B1: "A",
    C1: 10,
    A2: "South",
    B2: "A",
    C2: 4,
    A3: "North",
    B3: "B",
    C3: 7,
    A4: "South",
    B4: "B",
    C4: 3,
    A5: "North",
    B5: "A",
    C5: 1,
  };

  test("cross-tabulates with row and column totals", () => {
    const { grid } = calculate({
      ...cells,
      E1: "=PIVOTBY(A1:A5,B1:B5,C1:C5,SUM)",
    });
    expect(grid("E1", 4, 4)).toEqual([
      ["", "A", "B", "Total"],
      ["North", 11, 7, 18],
      ["South", 4, 3, 7],
      ["Total", 15, 10, 25],
    ]);
  });

  test("totals can be switched off and an empty combination stays blank", () => {
    const { grid } = calculate({
      A1: "North",
      B1: "A",
      C1: 10,
      A2: "South",
      B2: "B",
      C2: 3,
      E1: "=PIVOTBY(A1:A2,B1:B2,C1:C2,SUM,0,0,,0)",
    });
    expect(grid("E1", 3, 3)).toEqual([
      ["", "A", "B"],
      ["North", 10, ""],
      ["South", "", 3],
    ]);
  });

  test("PERCENTOF relative to the column and to the grand total", () => {
    const { grid } = calculate({
      ...cells,
      E1: "=PIVOTBY(A1:A5,B1:B5,C1:C5,PERCENTOF,0,0,,0,,,0)",
      E6: "=PIVOTBY(A1:A5,B1:B5,C1:C5,PERCENTOF,0,0,,0,,,2)",
    });
    // Column A total is 15 (North 11, South 4); column B total is 10.
    expect(grid("E1", 3, 3)[1][1]).toBeCloseTo(11 / 15, 12);
    expect(grid("E1", 3, 3)[2][2]).toBeCloseTo(3 / 10, 12);
    expect(grid("E6", 3, 3)[1][1]).toBeCloseTo(11 / 25, 12);
  });

  test("multiple column fields are left out and report an error", () => {
    const { value } = calculate({
      ...cells,
      E1: "=PIVOTBY(A1:A5,A1:B5,C1:C5,SUM)",
    });
    expect(value("E1")).toBe("#VALUE!");
  });
});

describe("FORECAST.ETS family", () => {
  // y = 10 + 2t + a seasonal pattern of period 4, t = 1..16: an exact AAA process.
  const pattern = [5, -3, 2, -4];
  const seasonal = (t) => 10 + 2 * t + pattern[(t - 1) % 4];
  const seasonalSheet = () => {
    const cells = {};
    for (let t = 1; t <= 16; t++) {
      cells[`A${t}`] = t;
      cells[`B${t}`] = seasonal(t);
    }
    return cells;
  };
  const noisy = [
    12, 15, 11, 18, 14, 20, 15, 22, 17, 25, 19, 24, 21, 27, 22, 30,
  ];
  const noisySheet = () => {
    const cells = {};
    noisy.forEach((y, index) => {
      cells[`A${index + 1}`] = index + 1;
      cells[`B${index + 1}`] = y;
    });
    return cells;
  };

  test("a noise-free trend plus season is forecast exactly and its period is found", () => {
    const { value } = calculate({
      ...seasonalSheet(),
      D1: "=FORECAST.ETS(17,B1:B16,A1:A16)",
      D2: "=FORECAST.ETS(20,B1:B16,A1:A16)",
      D3: "=FORECAST.ETS.SEASONALITY(B1:B16,A1:A16)",
      D4: "=FORECAST.ETS(5,B1:B16,A1:A16)",
    });
    expect(value("D1")).toBeCloseTo(seasonal(17), 6);
    expect(value("D2")).toBeCloseTo(seasonal(20), 6);
    expect(value("D3")).toBe(4);
    // Inside the history it returns the fitted value, here exact.
    expect(value("D4")).toBeCloseTo(seasonal(5), 6);
  });

  test("a straight line has no seasonality and continues along the line", () => {
    const cells = {};
    for (let t = 1; t <= 10; t++) {
      cells[`A${t}`] = t;
      cells[`B${t}`] = 3 + 2.5 * t;
    }
    const { value } = calculate({
      ...cells,
      D1: "=FORECAST.ETS(11,B1:B10,A1:A10)",
      D2: "=FORECAST.ETS.SEASONALITY(B1:B10,A1:A10)",
      D3: "=FORECAST.ETS(15,B1:B10,A1:A10,0)",
      D4: "=FORECAST.ETS.STAT(B1:B10,A1:A10,8)",
      D5: "=FORECAST.ETS.STAT(B1:B10,A1:A10,7)",
      D6: "=FORECAST.ETS.CONFINT(11,B1:B10,A1:A10)",
    });
    expect(value("D1")).toBeCloseTo(3 + 2.5 * 11, 6);
    expect(value("D2")).toBe(1);
    expect(value("D3")).toBeCloseTo(3 + 2.5 * 15, 6);
    expect(value("D4")).toBe(1);
    expect(value("D5")).toBeCloseTo(0, 6);
    expect(value("D6")).toBeCloseTo(0, 6);
  });

  test("the smoothing parameters stay in [0,1] and the error statistics are positive", () => {
    const { value } = calculate({
      ...noisySheet(),
      D1: "=FORECAST.ETS.STAT(B1:B16,A1:A16,1)",
      D2: "=FORECAST.ETS.STAT(B1:B16,A1:A16,2)",
      D3: "=FORECAST.ETS.STAT(B1:B16,A1:A16,3)",
      D4: "=FORECAST.ETS.STAT(B1:B16,A1:A16,4)",
      D5: "=FORECAST.ETS.STAT(B1:B16,A1:A16,5)",
      D6: "=FORECAST.ETS.STAT(B1:B16,A1:A16,6)",
      D7: "=FORECAST.ETS.STAT(B1:B16,A1:A16,7)",
      D8: "=FORECAST.ETS.STAT(B1:B16,A1:A16,9)",
    });
    for (const address of ["D1", "D2", "D3"]) {
      expect(value(address)).toBeGreaterThanOrEqual(0);
      expect(value(address)).toBeLessThanOrEqual(1);
    }
    for (const address of ["D4", "D5", "D6", "D7"])
      expect(value(address)).toBeGreaterThan(0);
    // RMSE can never be below MAE.
    expect(value("D7")).toBeGreaterThanOrEqual(value("D6") - 1e-12);
    expect(value("D8")).toBe("#NUM!");
  });

  test("the confidence half-width is positive on noisy data, never shrinks with the horizon and grows with the level", () => {
    // A random-walk-like series, so the fit keeps a positive smoothing weight.
    const walk = [10, 12, 15, 14, 18, 17, 21, 25, 24, 30, 28, 27, 35, 33, 40, 38];
    const cells = {};
    walk.forEach((y, index) => {
      cells[`A${index + 1}`] = index + 1;
      cells[`B${index + 1}`] = y;
    });
    const { value } = calculate({
      ...cells,
      D1: "=FORECAST.ETS.CONFINT(17,B1:B16,A1:A16,0.95,0)",
      D2: "=FORECAST.ETS.CONFINT(22,B1:B16,A1:A16,0.95,0)",
      D3: "=FORECAST.ETS.CONFINT(17,B1:B16,A1:A16,0.8,0)",
      D4: "=FORECAST.ETS.CONFINT(17,B1:B16,A1:A16,1.5,0)",
      D5: "=FORECAST.ETS.STAT(B1:B16,A1:A16,1,0)",
      D6: "=FORECAST.ETS.STAT(B1:B16,A1:A16,2,0)",
    });
    expect(value("D1")).toBeGreaterThan(0);
    expect(value("D2")).toBeGreaterThanOrEqual(value("D1"));
    // The horizon widens the interval exactly when the level adapts (alpha > 0);
    // with alpha = 0 the fit is a fixed line and beta has no effect.
    expect(value("D6")).toBeGreaterThanOrEqual(0);
    if (value("D5") > 1e-9)
      expect(value("D2")).toBeGreaterThan(value("D1"));
    expect(value("D3")).toBeLessThan(value("D1"));
    expect(value("D4")).toBe("#NUM!");
  });

  test("duplicate timestamps are aggregated and missing points are completed", () => {
    // Timeline 1,2,2,4,5,6 (3 missing, 2 duplicated); the line y = 2t.
    const { value } = calculate({
      A1: 1,
      A2: 2,
      A3: 2,
      A4: 4,
      A5: 5,
      A6: 6,
      B1: 2,
      B2: 3,
      B3: 5,
      B4: 8,
      B5: 10,
      B6: 12,
      D1: "=FORECAST.ETS(7,B1:B6,A1:A6,0,1,1)",
      D2: "=FORECAST.ETS(7,B1:B6,A1:A6,0,1,7)",
    });
    // Averaging the duplicate gives y(2)=4 and y(3) interpolates to 6: an exact line, so y(7)=14.
    expect(value("D1")).toBeCloseTo(14, 6);
    // Summing gives y(2)=8, which breaks the line.
    expect(Math.abs(value("D2") - 14)).toBeGreaterThan(0.05);
  });

  test("bad inputs are errors", () => {
    const { value } = calculate({
      A1: 1,
      A2: 2,
      A3: 3,
      B1: 1,
      B2: 2,
      C1: 1,
      C2: 2,
      C3: 4.5,
      D1: 1,
      D2: 2,
      D3: 3,
      F1: "=FORECAST.ETS(4,B1:B2,A1:A3)",
      F2: "=FORECAST.ETS(4,D1:D3,C1:C3)",
      F3: "=FORECAST.ETS(4,D1:D3,A1:A3,0,5)",
      F4: "=FORECAST.ETS(4,D1:D3,A1:A3,0,1,9)",
    });
    expect(value("F1")).toBe("#N/A");
    expect(value("F2")).toBe("#NUM!");
    expect(value("F3")).toBe("#NUM!");
    expect(value("F4")).toBe("#NUM!");
  });

  test("the inverse normal used for the interval is accurate", () => {
    const { normalInverse } = advancedFunctionTestHooks;
    expect(normalInverse(0.975)).toBeCloseTo(1.959964, 5);
    expect(normalInverse(0.5)).toBeCloseTo(0, 9);
    expect(normalInverse(0.9)).toBeCloseTo(1.281552, 5);
    expect(normalInverse(0.001)).toBeCloseTo(-3.090232, 5);
  });
});

describe("odd-period bonds and French depreciation", () => {
  const date = (y, m, d) => `DATE(${y},${m},${d})`;

  test("ODDFPRICE and ODDFYIELD match the documented examples", () => {
    const { value } = calculate({
      A1: `=ODDFPRICE(${date(2008, 11, 11)},${date(2021, 3, 1)},${date(2008, 10, 15)},${date(2009, 3, 1)},0.0785,0.0625,100,2,1)`,
      A2: `=ODDFYIELD(${date(2008, 11, 11)},${date(2021, 3, 1)},${date(2008, 10, 15)},${date(2009, 3, 1)},0.0575,84.5,100,2,0)`,
    });
    expect(value("A1")).toBeCloseTo(113.597717, 5);
    expect(value("A2")).toBeCloseTo(0.0772, 4);
  });

  test("ODDLPRICE and ODDLYIELD match the documented examples", () => {
    const { value } = calculate({
      A1: `=ODDLPRICE(${date(2008, 2, 7)},${date(2008, 6, 15)},${date(2007, 10, 15)},0.0375,0.0405,100,2,0)`,
      A2: `=ODDLYIELD(${date(2008, 4, 20)},${date(2008, 6, 15)},${date(2007, 12, 24)},0.0375,99.875,100,2,0)`,
    });
    expect(value("A1")).toBeCloseTo(99.878286, 5);
    expect(value("A2")).toBeCloseTo(0.045192, 5);
  });

  test("yield functions invert the price functions", () => {
    const first = `${date(2008, 11, 11)},${date(2021, 3, 1)},${date(2008, 10, 15)},${date(2009, 3, 1)},0.06`;
    const last = `${date(2008, 2, 7)},${date(2008, 6, 15)},${date(2007, 10, 15)},0.05`;
    const { value } = calculate({
      A1: `=ODDFPRICE(${first},0.07,100,2,3)`,
      A2: `=ODDFYIELD(${first},A1,100,2,3)`,
      B1: `=ODDLPRICE(${last},0.065,100,4,1)`,
      B2: `=ODDLYIELD(${last},B1,100,4,1)`,
    });
    expect(value("A2")).toBeCloseTo(0.07, 8);
    expect(value("B2")).toBeCloseTo(0.065, 8);
  });

  test("a bond priced at its own coupon rate is near par, also with a long first coupon", () => {
    const { value } = calculate({
      // Issue 4 months before the first coupon on a half-yearly bond (short first coupon).
      A1: `=ODDFPRICE(${date(2020, 3, 1)},${date(2024, 7, 1)},${date(2019, 11, 1)},${date(2020, 7, 1)},0.06,0.06,100,2,0)`,
      // Issue 10 months before the first coupon: a long first coupon.
      A2: `=ODDFPRICE(${date(2020, 3, 1)},${date(2024, 7, 1)},${date(2019, 9, 1)},${date(2020, 7, 1)},0.06,0.06,100,2,0)`,
    });
    for (const address of ["A1", "A2"]) {
      expect(value(address)).toBeGreaterThan(98);
      expect(value(address)).toBeLessThan(102);
    }
    // A longer first period accrues more coupon, so the clean price is not higher.
    expect(value("A2")).toBeGreaterThan(value("A1") - 3);
  });

  test("invalid dates, frequency, rate and basis give #NUM!", () => {
    const { value } = calculate({
      A1: `=ODDFPRICE(${date(2008, 11, 11)},${date(2021, 3, 1)},${date(2008, 10, 15)},${date(2009, 3, 1)},0.0785,0.0625,100,3,1)`,
      A2: `=ODDFPRICE(${date(2008, 11, 11)},${date(2021, 3, 1)},${date(2008, 10, 15)},${date(2009, 3, 1)},-0.01,0.0625,100,2,1)`,
      A3: `=ODDFPRICE(${date(2008, 10, 1)},${date(2021, 3, 1)},${date(2008, 10, 15)},${date(2009, 3, 1)},0.0785,0.0625,100,2,1)`,
      A4: `=ODDFPRICE(${date(2008, 11, 11)},${date(2021, 3, 1)},${date(2008, 10, 15)},${date(2009, 3, 1)},0.0785,0.0625,100,2,5)`,
      A5: `=ODDLPRICE(${date(2008, 6, 15)},${date(2008, 2, 7)},${date(2007, 10, 15)},0.0375,0.0405,100,2,0)`,
      A6: `=ODDFPRICE(${date(2008, 11, 11)},${date(2021, 3, 1)},${date(2008, 10, 15)},${date(2009, 3, 1)},0.0785,0.0625,100)`,
    });
    for (const address of ["A1", "A2", "A3", "A4", "A5"])
      expect(value(address)).toBe("#NUM!");
    expect(value("A6")).toBe("#VALUE!");
  });

  test("AMORLINC matches the documented first period and the hand-computed schedule", () => {
    const base = `2400,${date(2008, 8, 19)},${date(2008, 12, 31)},300`;
    const cells = {};
    for (let period = 0; period <= 7; period++)
      cells[`A${period + 1}`] = `=AMORLINC(${base},${period},0.15,1)`;
    const { value } = calculate(cells);
    // First period: 134/366 of 15% of 2400 = 131.80; then 360 a period.
    const firstPeriod = (134 / 366) * 0.15 * 2400;
    expect(value("A1")).toBeCloseTo(firstPeriod, 9);
    for (let period = 1; period <= 5; period++)
      expect(value(`A${period + 1}`)).toBe(360);
    // Remainder: 2400 - 300 - 5*360 - first period.
    expect(value("A7")).toBeCloseTo(2100 - 1800 - firstPeriod, 9);
    expect(value("A8")).toBe(0);
    // All periods together depreciate exactly cost - salvage.
    let total = 0;
    for (let period = 0; period <= 7; period++)
      total += value(`A${period + 1}`);
    expect(total).toBeCloseTo(2100, 9);
  });

  test("AMORDEGRC uses the degressive coefficient and whole-number depreciation", () => {
    const cells = {};
    for (let period = 0; period <= 8; period++)
      cells[`A${period + 1}`] =
        `=AMORDEGRC(2400,${date(2008, 8, 19)},${date(2008, 12, 31)},300,${period},0.15,1)`;
    const { value } = calculate(cells);
    // Life 6.67 years -> coefficient 2.5 -> rate 37.5%. First period: round(134/366*0.375*2400) = 330.
    expect(value("A1")).toBe(330);
    // Then round(0.375 * (2400-330)) = 776, round(0.375 * 1294) = 485, round(0.375 * 809) = 303, round(0.375 * 506) = 190.
    expect(value("A2")).toBe(776);
    expect(value("A3")).toBe(485);
    expect(value("A4")).toBe(303);
    expect(value("A5")).toBe(190);
    // Once the salvage would be breached the remaining cost is halved (316 -> 158), then nothing.
    expect(value("A6")).toBe(158);
    expect(value("A7")).toBe(0);
    for (let period = 0; period <= 8; period++)
      expect(Number.isInteger(value(`A${period + 1}`))).toBe(true);
  });

  test("AMORDEGRC rejects a life between whole years from 1 to 4, and bad inputs fail", () => {
    const { value } = calculate({
      A1: `=AMORDEGRC(1000,${date(2008, 1, 1)},${date(2008, 12, 31)},100,1,0.4,1)`,
      A2: `=AMORLINC(1000,${date(2008, 1, 1)},${date(2008, 12, 31)},100,1,0,1)`,
      A3: `=AMORLINC(1000,${date(2008, 1, 1)},${date(2008, 12, 31)},1100,1,0.1,1)`,
    });
    expect(value("A1")).toBe("#NUM!");
    expect(value("A2")).toBe("#NUM!");
    expect(value("A3")).toBe("#NUM!");
  });

  test("coupon dates keep month ends", () => {
    const { dateHelpers } = advancedFunctionTestHooks;
    const dates = dateHelpers({ dateSystem: "1900" });
    // 31 Aug 2008 minus 6 months is 29 Feb 2008 (month end stays month end).
    const aug31 = Date.UTC(2008, 7, 31) / 86400000 + 25569;
    const result = dates.parts(dates.addMonths(aug31, -6, aug31));
    expect(result).toEqual({ year: 2008, month: 2, day: 29 });
  });
});

describe("GETPIVOTDATA", () => {
  function pivotWorkbook() {
    const book = createBlankWorkbook("Pivots");
    const cells = book.sheets[0].cells;
    [
      ["Region", "Product", "Units"],
      ["North", "A", 10],
      ["South", "A", 4],
      ["North", "B", 7],
      ["South", "B", 3],
      ["North", "A", 1],
    ].forEach((row, rowIndex) =>
      row.forEach((raw, columnIndex) => {
        cells[`${columnName(columnIndex)}${rowIndex + 1}`] = { raw };
      }),
    );
    const workbook = buildPivotTableOutput(book, {
      name: "P",
      source: { sheetId: book.sheets[0].id, range: "A1:C6" },
      rowFields: ["Region"],
      columnFields: ["Product"],
      values: [{ field: "Units", operation: "sum" }],
      grandTotals: true,
    });
    const first = workbook.sheets[0].cells;
    first.F1 = {
      raw: "=GETPIVOTDATA(\"Units\",'P'!A1,\"Region\",\"North\",\"Product\",\"A\")",
    };
    first.F2 = { raw: "=GETPIVOTDATA(\"Sum of Units\",'P'!A1)" };
    first.F3 = {
      raw: "=GETPIVOTDATA(\"Units\",'P'!A1,\"Region\",\"South\")",
    };
    first.F4 = {
      raw: "=GETPIVOTDATA(\"Units\",'P'!A1,\"Product\",\"B\")",
    };
    first.F5 = {
      raw: "=GETPIVOTDATA(\"Units\",'P'!A1,\"Region\",\"West\")",
    };
    first.F6 = { raw: '=GETPIVOTDATA("Units",A1)' };
    first.F7 = {
      raw: "=GETPIVOTDATA(\"Units\",'P'!B2,\"Region\",\"south\",\"Product\",\"b\")",
    };
    first.F8 = { raw: "=GETPIVOTDATA(\"Profit\",'P'!A1)" };
    return reader(workbook, workbook.sheets[0].id);
  }

  test("reads cells, row totals, column totals and the grand total of the app's own pivot", () => {
    const { value } = pivotWorkbook();
    expect(value("F1")).toBe(11);
    expect(value("F2")).toBe(25);
    expect(value("F3")).toBe(7);
    expect(value("F4")).toBe(10);
    // Item matching is case-insensitive and any cell of the pivot identifies it.
    expect(value("F7")).toBe(3);
  });

  test("unknown items, fields and references are #REF!", () => {
    const { value } = pivotWorkbook();
    expect(value("F5")).toBe("#REF!");
    expect(value("F6")).toBe("#REF!");
    expect(value("F8")).toBe("#REF!");
  });
});

describe("INFO and PHONETIC", () => {
  test("INFO answers the meaningful types and #N/A for the host-specific ones", () => {
    const { value } = calculate({
      A1: '=INFO("numfile")',
      A2: '=INFO("recalc")',
      A3: '=INFO("release")',
      A4: '=INFO("system")',
      A5: '=INFO("directory")',
      A6: '=INFO("osversion")',
      A7: '=INFO("origin")',
      A8: '=INFO("NUMFILE")',
    });
    expect(value("A1")).toBe(1);
    expect(value("A8")).toBe(1);
    expect(value("A2")).toBe("Automatic");
    expect(value("A3")).toBe("16.0");
    expect(value("A4")).toBe("pcdos");
    for (const address of ["A5", "A6", "A7"])
      expect(value(address)).toBe("#N/A");
  });

  test("INFO recalc and numfile read the workbook the formula belongs to", () => {
    const context = (workbook) => ({
      workbook,
      issue: (code) => ({ error: code }),
      isIssue: (value) => !!value && typeof value === "object" && "error" in value,
      retrieve: (value) => value,
    });
    expect(
      evaluateAdvancedFunction("INFO", ["recalc"], context({ calculation: { mode: "manual" } })),
    ).toBe("Manual");
    expect(
      evaluateAdvancedFunction("INFO", ["recalc"], context({ calculation: { mode: "automatic" } })),
    ).toBe("Automatic");
    expect(
      evaluateAdvancedFunction("INFO", ["numfile"], context({ sheets: [{}, {}, {}] })),
    ).toBe(3);
  });

  test("PHONETIC returns the text of the cells", () => {
    const { value } = calculate({
      A1: "ledger",
      A2: "glass",
      A3: 7,
      B1: "=PHONETIC(A1)",
      B2: "=PHONETIC(A1:A3)",
    });
    expect(value("B1")).toBe("ledger");
    expect(value("B2")).toBe("ledgerglass7");
  });
});

describe("names that every object inherits are not treated as table entries", () => {
  const valueOf = (formula) => {
    const workbook = createBlankWorkbook("Inherited names");
    workbook.sheets[0].cells.A1 = { raw: formula };
    return getWorkbookCalculation(workbook).calculator.getTypedValue(
      workbook.sheets[0].id,
      "A1",
    ).value;
  };

  test("a POSIX class named after an inherited property is refused", () => {
    for (const name of ["constructor", "toString", "hasOwnProperty", "__proto__"])
      expect(valueOf(`=REGEXTEST("abc","[[:${name}:]]")`)).toBe("#VALUE!");
    // A real class still works.
    expect(valueOf('=REGEXTEST("abc","^[[:alpha:]]+$")')).toBe(true);
  });
});
