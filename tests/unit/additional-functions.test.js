import { describe, expect, test } from "vitest";
import {
  builtinFunctionNames,
  createBlankWorkbook,
  getWorkbookCalculation,
} from "../../src/app/03-workbook-model.js";
import { additionalFunctionNames } from "../../src/app/02b-additional-functions.js";

// Expected values are the results documented in Microsoft's function reference
// (rounded as printed there) or follow directly from the documented definition.

const columnName = (index) => {
  let name = "";
  for (let n = index + 1; n > 0; n = Math.floor((n - 1) / 26))
    name = String.fromCharCode(65 + ((n - 1) % 26)) + name;
  return name;
};

/** Evaluates `formula` in Z1 of the first sheet; `cells` are raw inputs. */
function evaluate(formula, cells = {}) {
  const workbook = createBlankWorkbook("Unit");
  const sheet = workbook.sheets[0];
  for (const [address, raw] of Object.entries(cells))
    sheet.cells[address] = { raw };
  sheet.cells.Z1 = { raw: formula };
  const { calculator } = getWorkbookCalculation(workbook);
  return calculator.getTypedValue(sheet.id, "Z1");
}

/** Evaluates `formula` in Z1 and reads the spilled rows x cols block. */
function evaluateGrid(formula, rows, cols, cells = {}) {
  const workbook = createBlankWorkbook("Unit");
  const sheet = workbook.sheets[0];
  for (const [address, raw] of Object.entries(cells))
    sheet.cells[address] = { raw };
  sheet.cells.Z1 = { raw: formula };
  const { calculator } = getWorkbookCalculation(workbook);
  return Array.from({ length: rows }, (_, r) =>
    Array.from({ length: cols }, (__, c) => {
      const value = calculator.getTypedValue(
        sheet.id,
        `${columnName(25 + c)}${1 + r}`,
      );
      return value.type === "error" ? value.value : value.value;
    }),
  );
}

const num = (formula, cells) => {
  const result = evaluate(formula, cells);
  expect(result.type).toBe("number");
  return result.value;
};
const err = (formula, cells) => {
  const result = evaluate(formula, cells);
  expect(result.type).toBe("error");
  return result.value;
};

describe("registration", () => {
  test("every added function is a builtin function", () => {
    for (const name of additionalFunctionNames)
      expect(builtinFunctionNames).toContain(name);
    expect(additionalFunctionNames).toContain("BETADIST");
    expect(additionalFunctionNames).toContain("COUPPCD");
    expect(additionalFunctionNames).toContain("MAKEARRAY");
  });
});

describe("legacy statistics names", () => {
  test("distribution examples from the Excel reference", () => {
    expect(num("=BETADIST(2,8,10,1,3)")).toBeCloseTo(0.685470581, 8);
    expect(num("=BETAINV(0.685470581,8,10,1,3)")).toBeCloseTo(2, 6);
    expect(num("=BINOMDIST(6,10,0.5,FALSE)")).toBeCloseTo(0.205078, 6);
    expect(num("=CHIDIST(18.307,10)")).toBeCloseTo(0.0500006, 6);
    expect(num("=CHIINV(0.05,10)")).toBeCloseTo(18.30703, 4);
    expect(num("=CONFIDENCE(0.05,2.5,50)")).toBeCloseTo(0.692952, 6);
    expect(num("=CRITBINOM(6,0.5,0.75)")).toBe(4);
    expect(num("=EXPONDIST(0.2,10,TRUE)")).toBeCloseTo(0.864665, 6);
    expect(num("=FDIST(15.2069,6,4)")).toBeCloseTo(0.01, 5);
    expect(num("=FINV(0.01,6,4)")).toBeCloseTo(15.20686, 4);
    expect(num("=GAMMADIST(10.00001131,9,2,FALSE)")).toBeCloseTo(0.032639, 6);
    expect(num("=GAMMAINV(0.068094,9,2)")).toBeCloseTo(10.00001, 5);
    expect(num("=HYPGEOMDIST(1,4,8,20)")).toBeCloseTo(0.363261, 6);
    expect(num("=LOGINV(0.039084,3.5,1.2)")).toBeCloseTo(4.000025, 5);
    expect(num("=LOGNORMDIST(4,3.5,1.2)")).toBeCloseTo(0.0390836, 7);
    expect(num("=NEGBINOMDIST(10,5,0.25)")).toBeCloseTo(0.055049, 6);
    expect(num("=NORMDIST(42,40,1.5,TRUE)")).toBeCloseTo(0.908789, 6);
    expect(num("=NORMINV(0.908789,40,1.5)")).toBeCloseTo(42.000002, 5);
    expect(num("=NORMSDIST(1.333333)")).toBeCloseTo(0.908789, 6);
    expect(num("=NORMSINV(0.908789)")).toBeCloseTo(1.333334, 5);
    expect(num("=POISSON(2,5,TRUE)")).toBeCloseTo(0.124652, 6);
    expect(num("=WEIBULL(105,20,100,TRUE)")).toBeCloseTo(0.929581, 6);
  });

  test("the legacy forms fix the arguments the modern function takes", () => {
    // HYPGEOMDIST is the probability mass, NEGBINOMDIST too.
    expect(num("=HYPGEOMDIST(1,4,8,20)")).toBeCloseTo(
      num("=HYPGEOM.DIST(1,4,8,20,FALSE)"),
      12,
    );
    // NORMSDIST and LOGNORMDIST are always cumulative.
    expect(num("=NORMSDIST(0)")).toBeCloseTo(0.5, 12);
    expect(num("=LOGNORMDIST(1,0,1)")).toBeCloseTo(0.5, 12);
    // BETADIST is cumulative and A/B default to 0 and 1.
    expect(num("=BETADIST(0.5,2,3)")).toBeCloseTo(0.6875, 10);
  });

  test("covariance, variance and tests", () => {
    expect(num("=COVAR({3,2,4,5,6},{9,7,12,15,17})")).toBeCloseTo(5.2, 10);
    expect(num("=FTEST({6,7,9,15,21},{20,28,31,38,40})")).toBeCloseTo(
      0.648318,
      6,
    );
    expect(
      num(
        "=CHITEST({58,35;11,25;10,23},{45.35,47.65;17.56,18.44;16.09,16.91})",
      ),
    ).toBeCloseTo(0.0003082, 7);
    expect(
      num("=TTEST({3,4,5,8,9,1,2,4,5},{6,19,3,2,14,4,5,17,1},2,1)"),
    ).toBeCloseTo(0.196016, 6);
    expect(num("=ZTEST({3,6,7,8,6,5,4,2,1,9},4)")).toBeCloseTo(0.090574, 6);
    expect(num("=ZTEST({3,6,7,8,6,5,4,2,1,9},6)")).toBeCloseTo(0.863043, 6);
  });

  test("STDEV, STDEVP, VAR and VARP", () => {
    const data = "{1345,1301,1368,1322,1310,1370,1318,1350,1303,1299}";
    expect(num(`=STDEV(${data})`)).toBeCloseTo(27.46, 2);
    expect(num(`=STDEVP(${data})`)).toBeCloseTo(26.05, 2);
    expect(num(`=VAR(${data})`)).toBeCloseTo(754.27, 2);
    expect(num(`=VARP(${data})`)).toBeCloseTo(678.84, 2);
  });

  test("TDIST honours its tails argument and rejects negative x", () => {
    expect(num("=TDIST(1.959999998,60,2)")).toBeCloseTo(0.054645, 6);
    expect(num("=TDIST(1.959999998,60,1)")).toBeCloseTo(0.027322, 6);
    expect(err("=TDIST(-1,60,2)")).toBe("#NUM!");
    expect(err("=TDIST(1,60,3)")).toBe("#NUM!");
    expect(err("=TDIST(1,0,2)")).toBe("#NUM!");
  });

  test("TINV is two-tailed", () => {
    expect(num("=TINV(0.054645,60)")).toBeCloseTo(1.96, 4);
  });

  test("the argument count is checked", () => {
    expect(err("=NORMDIST(1,0,1)")).toBe("#VALUE!");
    expect(err("=CRITBINOM(6,0.5)")).toBe("#VALUE!");
  });

  test("LENB counts one byte per character", () => {
    expect(num('=LENB("abc")')).toBe(3);
  });
});

describe("PERCENTRANK, PROB and the precise error functions", () => {
  const data = "{13,12,11,8,4,3,2,1,1,1}";
  test("PERCENTRANK.INC examples", () => {
    expect(num(`=PERCENTRANK.INC(${data},2)`)).toBe(0.333);
    expect(num(`=PERCENTRANK.INC(${data},4)`)).toBe(0.555);
    expect(num(`=PERCENTRANK.INC(${data},8)`)).toBe(0.666);
    expect(num(`=PERCENTRANK.INC(${data},5)`)).toBe(0.583);
    expect(num(`=PERCENTRANK(${data},5)`)).toBe(0.583);
  });

  test("PERCENTRANK significance truncates", () => {
    expect(num(`=PERCENTRANK.INC(${data},5,1)`)).toBe(0.5);
    expect(err(`=PERCENTRANK.INC(${data},5,0)`)).toBe("#NUM!");
  });

  test("PERCENTRANK is #N/A outside the data", () => {
    expect(err(`=PERCENTRANK.INC(${data},14)`)).toBe("#N/A");
    expect(err(`=PERCENTRANK.EXC(${data},0)`)).toBe("#N/A");
  });

  test("PERCENTRANK.EXC examples", () => {
    const values = "{1,2,3,6,6,6,7,8,9}";
    expect(num(`=PERCENTRANK.EXC(${values},7)`)).toBe(0.7);
    expect(num(`=PERCENTRANK.EXC(${values},5.43)`)).toBe(0.381);
    expect(num(`=PERCENTRANK.EXC(${values},5.43,1)`)).toBe(0.3);
  });

  test("PROB", () => {
    const x = "{0,1,2,3}",
      p = "{0.2,0.3,0.1,0.4}";
    expect(num(`=PROB(${x},${p},2)`)).toBeCloseTo(0.1, 12);
    expect(num(`=PROB(${x},${p},1,3)`)).toBeCloseTo(0.8, 12);
    expect(err("=PROB({1,2},{0.5,0.4},1)")).toBe("#NUM!");
    expect(err("=PROB({1,2},{0.5,0.5,0},1)")).toBe("#N/A");
    expect(err("=PROB({1,2},{1.5,-0.5},1)")).toBe("#NUM!");
  });

  test("ERF.PRECISE and ERFC.PRECISE", () => {
    expect(num("=ERF.PRECISE(0.745)")).toBeCloseTo(0.707929, 6);
    expect(num("=ERF.PRECISE(1)")).toBeCloseTo(0.842701, 6);
    expect(num("=ERFC.PRECISE(1)")).toBeCloseTo(0.157299, 6);
    expect(num("=ERF.PRECISE(-1)")).toBeCloseTo(-0.842701, 6);
  });
});

describe("information functions", () => {
  test("ISODD", () => {
    expect(evaluate("=ISODD(3)").value).toBe(true);
    expect(evaluate("=ISODD(-3)").value).toBe(true);
    expect(evaluate("=ISODD(2)").value).toBe(false);
    expect(evaluate("=ISODD(2.9)").value).toBe(false);
    expect(evaluate('=ISODD("5")').value).toBe(true);
    expect(err('=ISODD("a")')).toBe("#VALUE!");
    expect(err("=ISODD(TRUE)")).toBe("#VALUE!");
  });

  test("ISOMITTED reports omitted LAMBDA arguments", () => {
    expect(evaluate("=LAMBDA(x,y,ISOMITTED(y))(1,)").value).toBe(true);
    expect(evaluate("=LAMBDA(x,y,ISOMITTED(y))(1,2)").value).toBe(false);
    expect(evaluate("=LAMBDA(x,y,ISOMITTED(x))(1,)").value).toBe(false);
  });

  test("SHEET and SHEETS", () => {
    const workbook = createBlankWorkbook("Unit");
    const first = workbook.sheets[0];
    const second = {
      id: "sheet-second",
      name: "Second",
      rowCount: 1048576,
      colCount: 16384,
      cells: {},
      frozenRows: 0,
    };
    workbook.sheets.push(second);
    first.cells.A1 = { raw: "=SHEET()" };
    first.cells.A2 = { raw: "=SHEETS()" };
    first.cells.A3 = { raw: '=SHEET("Second")' };
    first.cells.A4 = { raw: "=SHEET(Second!B2)" };
    first.cells.A5 = { raw: '=SHEET("Missing")' };
    first.cells.A6 = { raw: "=SHEETS(B1:C2)" };
    second.cells.A1 = { raw: "=SHEET()" };
    const { calculator } = getWorkbookCalculation(workbook);
    expect(calculator.getTypedValue(first.id, "A1").value).toBe(1);
    expect(calculator.getTypedValue(first.id, "A2").value).toBe(2);
    expect(calculator.getTypedValue(first.id, "A3").value).toBe(2);
    expect(calculator.getTypedValue(first.id, "A4").value).toBe(2);
    expect(calculator.getTypedValue(first.id, "A5").value).toBe("#N/A");
    expect(calculator.getTypedValue(first.id, "A6").value).toBe(1);
    expect(calculator.getTypedValue(second.id, "A1").value).toBe(2);
  });

  test("CELL supports address, col, row, contents and type", () => {
    const cells = { B3: "=31", A5: "hello" };
    expect(evaluate('=CELL("address",B3)', cells).value).toBe("$B$3");
    expect(evaluate('=CELL("address",$C$7:D9)', cells).value).toBe("$C$7");
    expect(num('=CELL("row",B3)', cells)).toBe(3);
    expect(num('=CELL("col",B3)', cells)).toBe(2);
    expect(num('=CELL("col",AA1)', cells)).toBe(27);
    expect(num('=CELL("contents",B3)', cells)).toBe(31);
    expect(evaluate('=CELL("contents",A5)', cells).value).toBe("hello");
    expect(evaluate('=CELL("type",A5)', cells).value).toBe("l");
    expect(evaluate('=CELL("type",B3)', cells).value).toBe("v");
    expect(evaluate('=CELL("type",Z9)', cells).value).toBe("b");
    // The info type is case-insensitive.
    expect(num('=CELL("ROW",B3)', cells)).toBe(3);
  });

  test("CELL rejects info types that need a user interface", () => {
    expect(err('=CELL("format",B3)')).toBe("#VALUE!");
    expect(err('=CELL("filename",B3)')).toBe("#VALUE!");
    expect(err('=CELL("width",B3)')).toBe("#VALUE!");
    expect(err('=CELL("nonsense",B3)')).toBe("#VALUE!");
  });
});

describe("lookup and text functions", () => {
  test("HYPERLINK returns the friendly name or the link text", () => {
    expect(evaluate('=HYPERLINK("https://example.com","Open")').value).toBe(
      "Open",
    );
    expect(evaluate('=HYPERLINK("https://example.com")').value).toBe(
      "https://example.com",
    );
    expect(num('=HYPERLINK("https://example.com",42)')).toBe(42);
  });

  test("WRAPROWS pads the last row with #N/A by default", () => {
    expect(evaluateGrid("=WRAPROWS({1,2,3,4,5,6,7},3)", 3, 3)).toEqual([
      [1, 2, 3],
      [4, 5, 6],
      [7, "#N/A", "#N/A"],
    ]);
  });

  test("WRAPCOLS fills columns and honours pad_with", () => {
    expect(evaluateGrid("=WRAPCOLS({1,2,3,4,5,6,7},3,0)", 3, 3)).toEqual([
      [1, 4, 7],
      [2, 5, 0],
      [3, 6, 0],
    ]);
  });

  test("WRAPROWS and WRAPCOLS accept a column vector", () => {
    expect(evaluateGrid("=WRAPROWS({1;2;3;4},2)", 2, 2)).toEqual([
      [1, 2],
      [3, 4],
    ]);
  });

  test("WRAPROWS and WRAPCOLS argument errors", () => {
    expect(err("=WRAPROWS({1,2;3,4},2)")).toBe("#VALUE!");
    expect(err("=WRAPCOLS({1,2,3},0)")).toBe("#NUM!");
  });

  test("VALUETOTEXT and ARRAYTOTEXT", () => {
    expect(evaluate('=VALUETOTEXT("abc")').value).toBe("abc");
    expect(evaluate('=VALUETOTEXT("abc",1)').value).toBe('"abc"');
    expect(evaluate("=VALUETOTEXT(123)").value).toBe("123");
    expect(evaluate("=VALUETOTEXT(TRUE)").value).toBe("TRUE");
    expect(err('=VALUETOTEXT("abc",2)')).toBe("#VALUE!");
    expect(evaluate("=ARRAYTOTEXT({1,2;3,4},1)").value).toBe("{1,2;3,4}");
    expect(evaluate('=ARRAYTOTEXT({"a","b"},1)').value).toBe('{"a","b"}');
  });

  test("RANDARRAY", () => {
    const grid = evaluateGrid("=RANDARRAY(2,3,1,10,TRUE)", 2, 3);
    for (const row of grid)
      for (const value of row) {
        expect(Number.isInteger(value)).toBe(true);
        expect(value).toBeGreaterThanOrEqual(1);
        expect(value).toBeLessThanOrEqual(10);
      }
    const fractions = evaluateGrid("=RANDARRAY(3,2)", 3, 2);
    for (const row of fractions)
      for (const value of row) {
        expect(value).toBeGreaterThanOrEqual(0);
        expect(value).toBeLessThan(1);
      }
    expect(num("=RANDARRAY(1,1,5,5,TRUE)")).toBe(5);
    expect(err("=RANDARRAY(1,1,6,5)")).toBe("#VALUE!");
    expect(err("=RANDARRAY(0,1)")).toBe("#VALUE!");
  });
});

describe("LAMBDA array helpers", () => {
  test("MAP applies a LAMBDA to every element", () => {
    expect(evaluateGrid("=MAP({1,2,3},LAMBDA(x,x*2))", 1, 3)).toEqual([
      [2, 4, 6],
    ]);
    expect(
      evaluateGrid("=MAP({1,2;3,4},{10,20;30,40},LAMBDA(x,y,x+y))", 2, 2),
    ).toEqual([
      [11, 22],
      [33, 44],
    ]);
  });

  test("MAP over a range and inside another function", () => {
    expect(
      evaluateGrid("=MAP(A1:A3,LAMBDA(x,x+1))", 3, 1, {
        A1: "=1",
        A2: "=2",
        A3: "=3",
      }),
    ).toEqual([[2], [3], [4]]);
    expect(num("=SUM(MAP({1,2,3},LAMBDA(x,x^2)))")).toBe(14);
  });

  test("MAP errors", () => {
    expect(err("=MAP({1,2,3},5)")).toBe("#VALUE!");
    expect(err("=MAP({1,2,3},LAMBDA(x,{1,2}))")).toBe("#CALC!");
  });

  test("REDUCE", () => {
    expect(num("=REDUCE(1,{1,2,3},LAMBDA(a,b,a+b))")).toBe(7);
    expect(num("=REDUCE(0,{1,2,3,4},LAMBDA(a,b,a+b*b))")).toBe(30);
    // Without an initial value the first element starts the accumulation.
    expect(num("=REDUCE(,{2,3,4},LAMBDA(a,b,a*b))")).toBe(24);
  });

  test("SCAN returns every intermediate accumulator", () => {
    expect(evaluateGrid("=SCAN(0,{1,2,3},LAMBDA(a,b,a+b))", 1, 3)).toEqual([
      [1, 3, 6],
    ]);
    expect(evaluateGrid("=SCAN(,{1,2,3},LAMBDA(a,b,a+b))", 1, 3)).toEqual([
      [1, 3, 6],
    ]);
    expect(evaluateGrid("=SCAN(1,{1,2;3,4},LAMBDA(a,b,a*b))", 2, 2)).toEqual([
      [1, 2],
      [6, 24],
    ]);
  });

  test("BYROW and BYCOL", () => {
    const cells = {
      A1: "=1",
      B1: "=2",
      C1: "=3",
      A2: "=4",
      B2: "=5",
      C2: "=6",
    };
    expect(
      evaluateGrid("=BYROW(A1:C2,LAMBDA(rw,SUM(rw)))", 2, 1, cells),
    ).toEqual([[6], [15]]);
    expect(
      evaluateGrid("=BYCOL(A1:C2,LAMBDA(cl,MAX(cl)))", 1, 3, cells),
    ).toEqual([[4, 5, 6]]);
  });

  test("MAKEARRAY passes one-based row and column numbers", () => {
    expect(
      evaluateGrid("=MAKEARRAY(2,3,LAMBDA(ri,ci,ri*10+ci))", 2, 3),
    ).toEqual([
      [11, 12, 13],
      [21, 22, 23],
    ]);
    expect(err("=MAKEARRAY(0,3,LAMBDA(ri,ci,1))")).toBe("#VALUE!");
  });

  test("a named LAMBDA can be passed to a helper", () => {
    const workbook = createBlankWorkbook("Unit");
    const sheet = workbook.sheets[0];
    workbook.definedNames = [{ name: "Double", refersTo: "=LAMBDA(x,x*2)" }];
    sheet.cells.Z1 = { raw: "=SUM(MAP({1,2,3},Double))" };
    const { calculator } = getWorkbookCalculation(workbook);
    expect(calculator.getTypedValue(sheet.id, "Z1").value).toBe(12);
  });
});

describe("rates, loans and discounting", () => {
  test("EFFECT and NOMINAL", () => {
    expect(num("=EFFECT(0.0525,4)")).toBeCloseTo(0.053543, 6);
    expect(num("=NOMINAL(0.053543,4)")).toBeCloseTo(0.0525, 6);
    expect(err("=EFFECT(0.05,0)")).toBe("#NUM!");
    expect(err("=EFFECT(-0.05,4)")).toBe("#NUM!");
    expect(err("=NOMINAL(0,4)")).toBe("#NUM!");
  });

  test("CUMIPMT and CUMPRINC", () => {
    expect(num("=CUMIPMT(0.09/12,360,125000,13,24,0)")).toBeCloseTo(
      -11135.23213,
      4,
    );
    expect(num("=CUMIPMT(0.09/12,360,125000,1,1,0)")).toBeCloseTo(-937.5, 6);
    expect(num("=CUMPRINC(0.09/12,360,125000,13,24,0)")).toBeCloseTo(
      -934.1071234,
      5,
    );
    expect(num("=CUMPRINC(0.09/12,360,125000,1,1,0)")).toBeCloseTo(
      -68.27827118,
      6,
    );
  });

  test("CUMIPMT and CUMPRINC reject invalid arguments", () => {
    expect(err("=CUMIPMT(0,360,125000,1,12,0)")).toBe("#NUM!");
    expect(err("=CUMIPMT(0.01,360,125000,5,4,0)")).toBe("#NUM!");
    expect(err("=CUMIPMT(0.01,12,125000,1,13,0)")).toBe("#NUM!");
    expect(err("=CUMPRINC(0.01,12,125000,1,12,2)")).toBe("#NUM!");
    expect(err("=CUMPRINC(0.01,12,-1,1,12,0)")).toBe("#NUM!");
  });

  test("interest and principal add up to the payments", () => {
    const interest = num("=CUMIPMT(0.01,12,1000,1,12,0)"),
      principal = num("=CUMPRINC(0.01,12,1000,1,12,0)"),
      payments = num("=PMT(0.01,12,1000)") * 12;
    expect(interest + principal).toBeCloseTo(payments, 8);
    expect(principal).toBeCloseTo(-1000, 8);
  });

  test("FVSCHEDULE", () => {
    expect(num("=FVSCHEDULE(1,{0.09,0.11,0.1})")).toBeCloseTo(1.33089, 5);
    expect(err('=FVSCHEDULE(1,{0.09,"a"})')).toBe("#VALUE!");
  });

  test("ISPMT", () => {
    expect(num("=ISPMT(0.1/12,1,36,8000000)")).toBeCloseTo(-64814.81, 2);
    expect(num("=ISPMT(0.1,0,3,8000000)")).toBeCloseTo(-800000, 6);
    expect(err("=ISPMT(0.1,1,0,1000)")).toBe("#DIV/0!");
  });

  test("PDURATION and RRI", () => {
    expect(num("=PDURATION(0.025,2000,2200)")).toBeCloseTo(3.86, 2);
    expect(num("=RRI(96,10000,11000)")).toBeCloseTo(0.0009933, 6);
    expect(err("=PDURATION(0,2000,2200)")).toBe("#NUM!");
    expect(err("=RRI(0,10000,11000)")).toBe("#NUM!");
  });

  test("DOLLARDE and DOLLARFR", () => {
    expect(num("=DOLLARDE(1.02,16)")).toBeCloseTo(1.125, 12);
    expect(num("=DOLLARDE(1.1,32)")).toBeCloseTo(1.3125, 12);
    expect(num("=DOLLARFR(1.125,16)")).toBeCloseTo(1.02, 12);
    expect(num("=DOLLARFR(1.125,32)")).toBeCloseTo(1.04, 12);
    expect(err("=DOLLARDE(1.02,0)")).toBe("#DIV/0!");
    expect(err("=DOLLARFR(1.125,-1)")).toBe("#NUM!");
  });
});

describe("securities", () => {
  test("DISC, INTRATE, RECEIVED", () => {
    expect(
      num("=DISC(DATE(2018,1,25),DATE(2018,6,15),97.975,100,1)"),
    ).toBeCloseTo(0.05242, 6);
    expect(
      num("=INTRATE(DATE(2008,2,15),DATE(2008,5,15),1000000,1014420,2)"),
    ).toBeCloseTo(0.05768, 8);
    expect(
      num("=RECEIVED(DATE(2008,2,15),DATE(2008,5,15),1000000,0.0575,2)"),
    ).toBeCloseTo(1014584.654, 3);
  });

  test("PRICEDISC, PRICEMAT, YIELDDISC, YIELDMAT", () => {
    expect(
      num("=PRICEDISC(DATE(2008,2,16),DATE(2008,3,1),0.0525,100,2)"),
    ).toBeCloseTo(99.79583, 5);
    expect(
      num(
        "=PRICEMAT(DATE(2008,2,15),DATE(2008,4,13),DATE(2007,11,11),0.061,0.061,0)",
      ),
    ).toBeCloseTo(99.98449888, 7);
    expect(
      num("=YIELDDISC(DATE(2008,2,16),DATE(2008,3,1),99.795,100,2)"),
    ).toBeCloseTo(0.052823, 6);
    expect(
      num(
        "=YIELDMAT(DATE(2008,3,15),DATE(2008,11,3),DATE(2007,11,8),0.0625,100.0123,0)",
      ),
    ).toBeCloseTo(0.060954, 6);
  });

  test("security date and basis validation", () => {
    expect(err("=DISC(DATE(2018,6,15),DATE(2018,1,25),97.975,100,1)")).toBe(
      "#NUM!",
    );
    expect(err("=DISC(DATE(2018,1,25),DATE(2018,6,15),97.975,100,5)")).toBe(
      "#NUM!",
    );
    expect(err("=DISC(DATE(2018,1,25),DATE(2018,6,15),0,100,1)")).toBe("#NUM!");
    expect(err('=DISC("not a date",DATE(2018,6,15),97.975,100,1)')).toBe(
      "#VALUE!",
    );
  });

  test("Treasury bills", () => {
    expect(num("=TBILLEQ(DATE(2008,3,31),DATE(2008,6,1),0.0914)")).toBeCloseTo(
      0.094151,
      6,
    );
    expect(num("=TBILLPRICE(DATE(2008,3,31),DATE(2008,6,1),0.09)")).toBeCloseTo(
      98.45,
      8,
    );
    expect(
      num("=TBILLYIELD(DATE(2008,3,31),DATE(2008,6,1),98.45)"),
    ).toBeCloseTo(0.0914, 4);
    // More than one year to maturity is invalid.
    expect(err("=TBILLPRICE(DATE(2008,3,31),DATE(2009,6,1),0.09)")).toBe(
      "#NUM!",
    );
    expect(err("=TBILLEQ(DATE(2008,6,1),DATE(2008,3,31),0.0914)")).toBe(
      "#NUM!",
    );
  });

  test("DURATION and MDURATION", () => {
    expect(
      num("=DURATION(DATE(2018,7,1),DATE(2048,1,1),0.08,0.09,2,1)"),
    ).toBeCloseTo(10.9191453, 6);
    expect(
      num("=MDURATION(DATE(2008,1,1),DATE(2016,1,1),0.08,0.09,2,1)"),
    ).toBeCloseTo(5.73567, 5);
    expect(err("=DURATION(DATE(2018,7,1),DATE(2048,1,1),-0.08,0.09,2,1)")).toBe(
      "#NUM!",
    );
    expect(err("=DURATION(DATE(2018,7,1),DATE(2048,1,1),0.08,0.09,3,1)")).toBe(
      "#NUM!",
    );
  });

  test("a zero-coupon duration equals the time to maturity", () => {
    // 3 whole years, annual frequency, settlement on a coupon date.
    expect(
      num("=DURATION(DATE(2020,1,1),DATE(2023,1,1),0,0.05,1,1)"),
    ).toBeCloseTo(3, 10);
  });
});

describe("coupon dates", () => {
  const args = "DATE(2011,1,25),DATE(2011,11,15),2,1";
  test("COUPDAYBS, COUPDAYS, COUPDAYSNC", () => {
    expect(num(`=COUPDAYBS(${args})`)).toBe(71);
    expect(num(`=COUPDAYS(${args})`)).toBe(181);
    expect(num(`=COUPDAYSNC(${args})`)).toBe(110);
  });

  test("COUPNCD, COUPPCD, COUPNUM", () => {
    expect(evaluate(`=COUPNCD(${args})`).value).toBe(
      evaluate("=DATE(2011,5,15)").value,
    );
    expect(evaluate(`=COUPPCD(${args})`).value).toBe(
      evaluate("=DATE(2010,11,15)").value,
    );
    expect(num(`=COUPNUM(${args})`)).toBe(2);
    expect(num("=COUPNUM(DATE(2007,1,25),DATE(2008,11,15),2,1)")).toBe(4);
  });

  test("30/360 and actual/360 day counts use the nominal coupon period", () => {
    expect(num("=COUPDAYS(DATE(2011,1,25),DATE(2011,11,15),2,0)")).toBe(180);
    expect(num("=COUPDAYS(DATE(2011,1,25),DATE(2011,11,15),4,2)")).toBe(90);
    expect(num("=COUPDAYS(DATE(2011,1,25),DATE(2011,11,15),2,3)")).toBe(182.5);
    expect(num("=COUPDAYBS(DATE(2011,1,25),DATE(2011,11,15),2,0)")).toBe(70);
  });

  test("a settlement on a coupon date starts a new period", () => {
    const onDate = "DATE(2011,5,15),DATE(2011,11,15),2,1";
    expect(num(`=COUPDAYBS(${onDate})`)).toBe(0);
    expect(evaluate(`=COUPPCD(${onDate})`).value).toBe(
      evaluate("=DATE(2011,5,15)").value,
    );
    expect(num(`=COUPNUM(${onDate})`)).toBe(1);
  });

  test("argument validation", () => {
    expect(err("=COUPNUM(DATE(2011,1,25),DATE(2011,11,15),3,1)")).toBe("#NUM!");
    expect(err("=COUPNUM(DATE(2011,1,25),DATE(2011,11,15),2,5)")).toBe("#NUM!");
    expect(err("=COUPNUM(DATE(2012,1,25),DATE(2011,11,15),2,1)")).toBe("#NUM!");
  });
});

describe("VDB", () => {
  test("Excel reference examples", () => {
    expect(num("=VDB(2400,300,10*365,0,1)")).toBeCloseTo(1.32, 2);
    expect(num("=VDB(2400,300,10*12,0,1)")).toBeCloseTo(40, 6);
    expect(num("=VDB(2400,300,10,0,1)")).toBeCloseTo(480, 6);
    expect(num("=VDB(2400,300,10*12,6,18)")).toBeCloseTo(396.31, 2);
    expect(num("=VDB(2400,300,10*12,6,18,1.5)")).toBeCloseTo(311.81, 2);
    expect(num("=VDB(2400,300,10,0,0.875,1.5)")).toBeCloseTo(315, 6);
  });

  test("total depreciation over the whole life is cost less salvage", () => {
    expect(num("=VDB(2400,300,10,0,10)")).toBeCloseTo(2100, 6);
    expect(num("=VDB(2400,300,10,0,10,2,TRUE)")).toBeCloseTo(2100, 6);
  });

  test("switching to straight line depreciates at least as much", () => {
    const switching = num("=VDB(2400,300,10,5,10)"),
      declining = num("=VDB(2400,300,10,5,10,2,TRUE)");
    expect(switching).toBeGreaterThanOrEqual(declining);
  });

  test("invalid arguments", () => {
    expect(err("=VDB(2400,300,10,0,11)")).toBe("#NUM!");
    expect(err("=VDB(2400,300,10,3,2)")).toBe("#NUM!");
    expect(err("=VDB(-1,300,10,0,1)")).toBe("#NUM!");
    expect(err("=VDB(2400,300,10,0,1,0)")).toBe("#NUM!");
  });
});

describe("array arguments", () => {
  test("scalar financial functions broadcast over arrays", () => {
    expect(evaluateGrid("=EFFECT({0.05,0.1},1)", 1, 2)).toEqual([
      [expect.closeTo(0.05, 12), expect.closeTo(0.1, 12)],
    ]);
  });
});
