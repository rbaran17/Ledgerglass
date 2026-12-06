import { describe, expect, test } from "vitest";
import {
  applyCellPatchTransaction,
  createBlankWorkbook,
  getWorkbookCalculation,
  withCalculationSettings,
} from "../../src/app/03-workbook-model.js";
import { applyStructuralEdit } from "../../src/app/27-validation-and-structural-edits.js";

/** A workbook whose only sheet holds `cells` (address -> raw). */
function build(cells) {
  const workbook = createBlankWorkbook("Range dependencies");
  for (const [address, raw] of Object.entries(cells))
    workbook.sheets[0].cells[address] = { raw };
  return workbook;
}
const sheetIdOf = (workbook) => workbook.sheets[0].id;
const valueOf = (workbook, address) =>
  getWorkbookCalculation(workbook).calculator.getTypedValue(
    sheetIdOf(workbook),
    address,
  );
const scalar = (workbook, address) => valueOf(workbook, address).value;
const edit = (workbook, changes) =>
  applyCellPatchTransaction(
    workbook,
    Object.entries(changes).map(([address, raw]) => ({
      sheetId: sheetIdOf(workbook),
      address,
      cell: { raw },
    })),
  );
/** Column A holds 1..rows; `count` formulas in column C each sum `range`. */
function sumSheet(count, range = "A1:A5000", rows = 5000) {
  const cells = {};
  for (let row = 1; row <= rows; row++) cells[`A${row}`] = row;
  for (let index = 1; index <= count; index++)
    cells[`C${index}`] = `=SUM(${range})`;
  return build(cells);
}
const triangle = (rows) => (rows * (rows + 1)) / 2;
const withTimeBudget = (workbook, timeBudgetMs) =>
  withCalculationSettings(workbook, {
    ...getWorkbookCalculation(workbook).report.settings,
    timeBudgetMs,
  });

describe("many formulas over one large range", () => {
  // Before the range-marker dependency, 41 or more of these returned #LIMIT!
  // for every formula: each read recorded 5,000 per-cell edges and the cap on
  // dependency edges per calculation was 200,000.
  test.each([39, 40, 200])("%i formulas of =SUM(A1:A5000)", (count) => {
    const workbook = sumSheet(count);
    const { report } = getWorkbookCalculation(workbook);
    for (let index = 1; index <= count; index++)
      expect(scalar(workbook, `C${index}`)).toBe(triangle(5000));
    expect(report.cells.filter((cell) => cell.status === "error")).toEqual([]);
    expect(
      getWorkbookCalculation(workbook).calculator.getOperationalErrors(),
    ).toEqual([]);
    // One marker per formula, not one edge per cell.
    expect(report.dependencyEdges).toBeLessThanOrEqual(count * 2);
  });

  test("a large range is one dependency record on the formula", () => {
    const { report } = getWorkbookCalculation(sumSheet(1));
    const [cell] = report.cells;
    expect(cell.dependencies).toHaveLength(1);
    expect(cell.dependencies[0]).toMatch(/:@1:1:5000:1$/);
  });

  test("a total over subtotals is not charged for the subtotals' reads", () => {
    // The total is first in the sheet, so it calculates the 30 subtotals (150,000
    // cell reads) while it is itself being calculated.
    const cells = { D1: "=SUM(B1:B30)" };
    for (let row = 1; row <= 5000; row++) cells[`A${row}`] = row;
    for (let row = 1; row <= 30; row++) cells[`B${row}`] = "=SUM(A1:A5000)";
    const workbook = build(cells);
    expect(scalar(workbook, "D1")).toBe(30 * triangle(5000));
  });

  test("a range under the threshold keeps per-cell dependencies", () => {
    const { report } = getWorkbookCalculation(sumSheet(1, "A1:A10", 10));
    expect(report.cells[0].dependencies).toHaveLength(10);
  });

  test("1,000 formulas over different 1,000-cell ranges", () => {
    const cells = {};
    for (let row = 1; row <= 2000; row++) cells[`A${row}`] = row;
    for (let index = 1; index <= 1000; index++)
      cells[`C${index}`] = `=SUM(A${index}:A${index + 999})`;
    const workbook = build(cells);
    const { report } = getWorkbookCalculation(workbook);
    expect(report.cells.filter((cell) => cell.status === "error")).toEqual([]);
    expect(scalar(workbook, "C1")).toBe(triangle(1000));
    expect(scalar(workbook, "C1000")).toBe(triangle(1999) - triangle(999));
    expect(report.dependencyEdges).toBe(1000);
  });

  test("2-D ranges and other functions use the marker too", () => {
    const cells = {};
    for (let row = 1; row <= 200; row++) {
      cells[`A${row}`] = row;
      cells[`B${row}`] = row % 7;
    }
    cells.D1 = "=SUMIF(B1:B200,3,A1:A200)";
    cells.D2 = "=COUNT(A1:B200)";
    cells.D3 = "=SUBTOTAL(9,A1:A200)";
    cells.D4 = "=INDEX(A1:B200,150,1)";
    const workbook = build(cells);
    expect(scalar(workbook, "D2")).toBe(400 - 0);
    expect(scalar(workbook, "D3")).toBe(triangle(200));
    expect(scalar(workbook, "D4")).toBe(150);
    const { report } = getWorkbookCalculation(workbook);
    for (const cell of report.cells)
      expect(cell.dependencies.length).toBeLessThanOrEqual(3);
    // Editing a cell the SUBTOTAL and INDEX read, but not SUMIF's criteria.
    const edited = edit(workbook, { A150: 1000 });
    expect(scalar(edited, "D3")).toBe(triangle(200) - 150 + 1000);
    expect(scalar(edited, "D4")).toBe(1000);
  });

  test("thousands of formulas still fit when each reads a small range", () => {
    const cells = {};
    for (let row = 1; row <= 60; row++) cells[`A${row}`] = row;
    for (let index = 1; index <= 3000; index++)
      cells[`C${index}`] = `=SUM(A1:A60)+A${(index % 60) + 1}`;
    const workbook = build(cells);
    expect(scalar(workbook, "C1")).toBe(triangle(60) + 2);
    expect(
      getWorkbookCalculation(workbook).report.cells.filter(
        (cell) => cell.status === "error",
      ),
    ).toEqual([]);
  });

  test("the edge cap still stops a genuinely excessive calculation", () => {
    // 3,400 formulas each reading 63 cells (one under the marker threshold)
    // need more than 200,000 per-cell edges.
    const cells = {};
    for (let row = 1; row <= 63; row++) cells[`A${row}`] = row;
    for (let index = 1; index <= 3400; index++)
      cells[`C${index}`] = `=SUM(A1:A63)`;
    const workbook = withTimeBudget(build(cells), 10000);
    const { report, calculator } = getWorkbookCalculation(workbook);
    expect(scalar(workbook, "C1")).toBe("#LIMIT!");
    expect(calculator.getOperationalErrors()).toContain("#LIMIT!");
    expect(report.limits.dependencyEdges).toBe(200000);
  });
});

describe("recalculation through range markers", () => {
  test("editing any cell in the range recalculates every reader", () => {
    const count = 25;
    let workbook = sumSheet(count, "A1:A5000", 4000);
    expect(scalar(workbook, "C1")).toBe(triangle(4000));
    let expected = triangle(4000);
    for (const [address, raw, change] of [
      ["A1", 100, 99],
      ["A2500", 0, -2500],
      ["A4000", 5, -3995],
      // Blank before the edit: no per-cell edge ever existed for these.
      ["A4001", 10, 10],
      ["A4999", 20, 20],
      ["A5000", 30, 30],
    ]) {
      workbook = edit(workbook, { [address]: raw });
      expected += change;
      const { report } = getWorkbookCalculation(workbook);
      expect(report.reason).toBe("Changed inputs and transitive dependents");
      expect(report.evaluated).toBe(count);
      for (let index = 1; index <= count; index++)
        expect(scalar(workbook, `C${index}`)).toBe(expected);
    }
  });

  test("an edit outside the range leaves the readers alone", () => {
    let workbook = sumSheet(10);
    getWorkbookCalculation(workbook);
    workbook = edit(workbook, { A5001: 7, B100: 3, Z1: "x" });
    const { report } = getWorkbookCalculation(workbook);
    expect(report.evaluated).toBe(0);
    expect(report.reused).toBe(10);
    expect(scalar(workbook, "C1")).toBe(triangle(5000));
  });

  test("a 2-D range responds to edits at its corners and in empty columns", () => {
    const cells = { D1: "=SUM(A1:C100)", D2: "=COUNTA(A1:C100)" };
    let workbook = build(cells);
    expect(scalar(workbook, "D1")).toBe(0);
    for (const [address, expectedSum, expectedCount] of [
      ["A1", 5, 1],
      ["C100", 12, 2],
      ["B50", 15, 3],
    ]) {
      workbook = edit(workbook, {
        [address]: address === "A1" ? 5 : address === "C100" ? 7 : 3,
      });
      expect(scalar(workbook, "D1")).toBe(expectedSum);
      expect(scalar(workbook, "D2")).toBe(expectedCount);
    }
    workbook = edit(workbook, { D100: 99, A101: 99, C101: 99 });
    expect(scalar(workbook, "D1")).toBe(15);
  });

  test("a clean reader on another sheet is not dirtied by a different sheet", () => {
    let workbook = sumSheet(2);
    workbook = {
      ...workbook,
      sheets: [
        ...workbook.sheets,
        {
          id: "sheet-other",
          name: "Other",
          rowCount: 1000,
          colCount: 26,
          cells: { A10: { raw: 1 } },
          frozenRows: 0,
        },
      ],
    };
    getWorkbookCalculation(workbook);
    const changed = applyCellPatchTransaction(workbook, [
      { sheetId: "sheet-other", address: "A10", cell: { raw: 2 } },
    ]);
    expect(getWorkbookCalculation(changed).report.evaluated).toBe(0);
    expect(scalar(changed, "C1")).toBe(triangle(5000));
  });
});

describe("ordering through ranges", () => {
  test("a formula inside a range is calculated before the formula that reads the range", () => {
    // E1 comes first in the sheet and reads A150, which is a formula that in
    // turn reads another large range.
    const cells = { E1: "=SUM(A1:A200)", A150: "=SUM(C1:C100)*2" };
    for (let row = 1; row <= 100; row++) {
      cells[`C${row}`] = 1;
      if (row !== 150) cells[`A${row}`] = 1;
    }
    let workbook = build(cells);
    expect(scalar(workbook, "A150")).toBe(200);
    expect(scalar(workbook, "E1")).toBe(100 + 200);
    // Edit a precedent of the inner formula: both must follow, in order.
    workbook = edit(workbook, { C50: 11 });
    expect(scalar(workbook, "A150")).toBe(220);
    expect(scalar(workbook, "E1")).toBe(100 + 220);
    // Edit a blank cell the inner formula reads.
    workbook = edit(workbook, { C101: 1 });
    expect(scalar(workbook, "A150")).toBe(220);
    workbook = edit(workbook, { C100: 4 });
    expect(scalar(workbook, "A150")).toBe(226);
    expect(scalar(workbook, "E1")).toBe(100 + 226);
  });

  test("a chain of formulas, each in the next one's range, stays in order", () => {
    const cells = { A1: 1 };
    // B(n) reads the whole of column A up to row n*100 and writes to A(n*100).
    for (let level = 1; level <= 5; level++)
      cells[`A${level * 100}`] = `=SUM(A1:A${level * 100 - 1})+1`;
    let workbook = build(cells);
    // A100 = 1+1, A200 = (1+2)+1, A300 = (1+2+4)+1 ...
    expect(
      [100, 200, 300, 400, 500].map((row) => scalar(workbook, `A${row}`)),
    ).toEqual([2, 4, 8, 16, 32]);
    workbook = edit(workbook, { A1: 2 });
    expect(
      [100, 200, 300, 400, 500].map((row) => scalar(workbook, `A${row}`)),
    ).toEqual([3, 6, 12, 24, 48]);
    workbook = edit(workbook, { A50: 1 });
    expect(
      [100, 200, 300, 400, 500].map((row) => scalar(workbook, `A${row}`)),
    ).toEqual([4, 8, 16, 32, 64]);
  });
});

describe("circular references through ranges", () => {
  test("a formula that sums a range containing itself is #CYCLE!", () => {
    const workbook = build({ A1: 1, A2: 2, A3: "=SUM(A1:A5000)", B1: 5 });
    expect(scalar(workbook, "A3")).toBe("#CYCLE!");
    expect(getWorkbookCalculation(workbook).report.cycles.flat()).toContain(
      `${sheetIdOf(workbook)}:A3`,
    );
  });

  test("so does every reader that reaches it, without looping", () => {
    const workbook = build({
      A3: "=SUM(A1:A5000)",
      C1: "=SUM(A1:A5000)",
      C2: "=SUM(C1:C100)",
      D1: "=SUM(B1:B100)",
    });
    expect(scalar(workbook, "C1")).toBe("#CYCLE!");
    expect(scalar(workbook, "C2")).toBe("#CYCLE!");
    expect(scalar(workbook, "D1")).toBe(0);
  });

  test("an indirect cycle through two ranges is found", () => {
    const workbook = build({
      A100: "=SUM(B1:B200)",
      B150: "=SUM(A1:A200)",
      C1: "=1",
    });
    expect(scalar(workbook, "A100")).toBe("#CYCLE!");
    expect(scalar(workbook, "B150")).toBe("#CYCLE!");
    expect(scalar(workbook, "C1")).toBe(1);
  });

  test("breaking the cycle and creating it again recalculates", () => {
    let workbook = build({ A1: 1, A3: "=SUM(A1:A5000)", C1: "=SUM(A1:A100)" });
    expect(scalar(workbook, "C1")).toBe("#CYCLE!");
    workbook = edit(workbook, { A3: 10 });
    expect(scalar(workbook, "C1")).toBe(11);
    workbook = edit(workbook, { A3: "=SUM(A1:A5000)" });
    expect(scalar(workbook, "A3")).toBe("#CYCLE!");
    expect(scalar(workbook, "C1")).toBe("#CYCLE!");
  });

  test("a spill that lands in a range its own formula read is #CYCLE!", () => {
    const workbook = build({ A1: "=SEQUENCE(2,2+SUM(B1:B100))" });
    expect(scalar(workbook, "A1")).toBe("#CYCLE!");
  });
});

describe("structural edits, sorting and pasting", () => {
  const fixture = () => {
    const cells = { C1: "=SUM(A1:A100)", C2: "=COUNT(A1:A100)" };
    for (let row = 1; row <= 100; row++) cells[`A${row}`] = row;
    return build(cells);
  };

  test("inserting a row inside the range widens it", () => {
    const workbook = fixture();
    expect(scalar(workbook, "C1")).toBe(5050);
    const inserted = applyStructuralEdit(workbook, sheetIdOf(workbook), {
      axis: "row",
      index: 49,
      count: 2,
      remove: false,
    });
    expect(inserted.sheets[0].cells.C1.raw).toBe("=SUM(A1:A102)");
    expect(scalar(inserted, "C1")).toBe(5050);
    const filled = edit(inserted, { A50: 1000, A51: 2000 });
    expect(scalar(filled, "C1")).toBe(8050);
    expect(scalar(filled, "C2")).toBe(102);
  });

  test("inserting rows above the range moves it", () => {
    const workbook = fixture();
    getWorkbookCalculation(workbook);
    const inserted = applyStructuralEdit(workbook, sheetIdOf(workbook), {
      axis: "row",
      index: 0,
      count: 3,
      remove: false,
    });
    expect(inserted.sheets[0].cells.C4.raw).toBe("=SUM(A4:A103)");
    expect(scalar(inserted, "C4")).toBe(5050);
    expect(scalar(edit(inserted, { A3: 7 }), "C4")).toBe(5050);
    expect(scalar(edit(inserted, { A103: 7 }), "C4")).toBe(5050 - 100 + 7);
  });

  test("deleting rows inside the range shrinks it", () => {
    const workbook = fixture();
    getWorkbookCalculation(workbook);
    const deleted = applyStructuralEdit(workbook, sheetIdOf(workbook), {
      axis: "row",
      index: 9,
      count: 10,
      remove: true,
    });
    expect(deleted.sheets[0].cells.C1.raw).toBe("=SUM(A1:A90)");
    expect(scalar(deleted, "C1")).toBe(5050 - (10 + 19) * 5);
    expect(scalar(deleted, "C2")).toBe(90);
  });

  test("inserting and deleting columns moves a 2-D range", () => {
    const cells = { F1: "=SUM(A1:C100)" };
    for (let row = 1; row <= 100; row++) cells[`B${row}`] = 1;
    const workbook = build(cells);
    getWorkbookCalculation(workbook);
    const inserted = applyStructuralEdit(workbook, sheetIdOf(workbook), {
      axis: "column",
      index: 0,
      count: 1,
      remove: false,
    });
    expect(inserted.sheets[0].cells.G1.raw).toBe("=SUM(B1:D100)");
    expect(scalar(inserted, "G1")).toBe(100);
    expect(scalar(edit(inserted, { D100: 5 }), "G1")).toBe(105);
    const deleted = applyStructuralEdit(workbook, sheetIdOf(workbook), {
      axis: "column",
      index: 1,
      count: 1,
      remove: true,
    });
    expect(scalar(deleted, "E1")).toBe(0);
  });

  test("sorting, which rewrites the cells under a reader", () => {
    // A sort commits as one transaction that writes the reordered records.
    const cells = {
      C1: "=SUM(A1:A100)",
      C2: "=A1*10",
      C3: "=INDEX(A1:A100,1)",
    };
    for (let row = 1; row <= 100; row++) cells[`A${row}`] = 101 - row;
    const workbook = build(cells);
    expect(scalar(workbook, "C3")).toBe(100);
    const sortedCells = {};
    for (let row = 1; row <= 100; row++) sortedCells[`A${row}`] = row;
    const sorted = edit(workbook, sortedCells);
    expect(scalar(sorted, "C1")).toBe(5050);
    expect(scalar(sorted, "C2")).toBe(10);
    expect(scalar(sorted, "C3")).toBe(1);
    const partlySorted = edit(workbook, { A1: 1, A100: 100 });
    expect(scalar(partlySorted, "C1")).toBe(5050);
    expect(scalar(partlySorted, "C3")).toBe(1);
  });

  test("pasting a block, with blanks, over part of the range", () => {
    let workbook = fixture();
    getWorkbookCalculation(workbook);
    const block = {};
    for (let row = 20; row <= 59; row++) block[`A${row}`] = row % 2 ? 1 : null;
    workbook = edit(workbook, block);
    const odd = 20;
    let expected = 5050;
    for (let row = 20; row <= 59; row++) expected += (row % 2 ? 1 : 0) - row;
    expect(scalar(workbook, "C1")).toBe(expected);
    expect(scalar(workbook, "C2")).toBe(100 - odd);
  });
});

describe("spilled cells inside a range", () => {
  test("a spill is read as it is today, and follows its source", () => {
    let workbook = build({
      A1: "=SEQUENCE(D1)",
      D1: 100,
      C1: "=SUM(A1:A5000)",
      C2: "=SUM(A50:A200)",
      C3: "=COUNT(A1:A5000)",
    });
    expect(scalar(workbook, "C1")).toBe(5050);
    expect(scalar(workbook, "C2")).toBe(triangle(100) - triangle(49));
    expect(scalar(workbook, "C3")).toBe(100);
    workbook = edit(workbook, { D1: 150 });
    expect(scalar(workbook, "C1")).toBe(triangle(150));
    expect(scalar(workbook, "C3")).toBe(150);
    workbook = edit(workbook, { D1: 10 });
    expect(scalar(workbook, "C1")).toBe(55);
    expect(scalar(workbook, "C2")).toBe(0);
  });

  test("an obstruction under a range reader blocks the spill", () => {
    const workbook = build({
      A1: "=SEQUENCE(100)",
      A60: 5,
      C1: "=SUM(A1:A5000)",
    });
    expect(scalar(workbook, "A1")).toBe("#SPILL!");
    expect(scalar(workbook, "C1")).toBe("#SPILL!");
    expect(scalar(edit(workbook, { A1: 0 }), "C1")).toBe(5);
  });
});

describe("cost", () => {
  test("200 large-range formulas calculate and recalculate in bounded time", () => {
    // Measured about 0.3 s to calculate and 0.3 s to recalculate on a laptop;
    // the bound is for a quadratic blow-up, not for the machine.
    let workbook = sumSheet(200);
    let started = performance.now();
    expect(scalar(workbook, "C200")).toBe(triangle(5000));
    expect(performance.now() - started).toBeLessThan(5000);
    workbook = edit(workbook, { A2500: 7 });
    started = performance.now();
    expect(scalar(workbook, "C200")).toBe(triangle(5000) - 2500 + 7);
    expect(performance.now() - started).toBeLessThan(5000);
  });

  test("400 SUMIF formulas over the same two ranges", () => {
    const cells = {};
    for (let row = 1; row <= 5000; row++) {
      cells[`A${row}`] = row % 10;
      cells[`B${row}`] = row;
    }
    for (let index = 1; index <= 400; index++) {
      cells[`C${index}`] = index % 10;
      cells[`D${index}`] = `=SUMIF($A$1:$A$5000,C${index},$B$1:$B$5000)`;
    }
    const workbook = withTimeBudget(build(cells), 10000);
    const { report } = getWorkbookCalculation(workbook);
    expect(report.cells.filter((cell) => cell.status === "error")).toEqual([]);
    expect(report.dependencyEdges).toBeLessThanOrEqual(400 * 3);
    expect(scalar(workbook, "D10")).toBe(
      Array.from({ length: 500 }, (_, index) => index * 10 + 10).reduce(
        (total, row) => total + row,
        0,
      ) - 0,
    );
  });
});
