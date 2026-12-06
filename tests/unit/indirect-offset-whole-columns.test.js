import { describe, expect, test } from "vitest";
import {
  applyCellPatchTransaction,
  createBlankWorkbook,
  getWorkbookCalculation,
  shiftFormulaReferences,
} from "../../src/app/03-workbook-model.js";
import { applyStructuralEdit } from "../../src/app/27-validation-and-structural-edits.js";
import {
  applyCellChangePreview,
  buildFillPreview,
} from "../../src/app/04-cell-input-paste-and-fill.js";

/**
 * Builds a workbook whose first sheet ("Sheet1") holds `cells` (address -> raw)
 * and whose second sheet ("Other") holds `otherCells`.
 */
function build(cells, otherCells = {}, definedNames) {
  const workbook = createBlankWorkbook("Unit");
  const sheet = workbook.sheets[0];
  for (const [address, raw] of Object.entries(cells))
    sheet.cells[address] = { raw };
  const other = {
    id: "sheet-other",
    name: "Other",
    rowCount: 1048576,
    colCount: 16384,
    cells: {},
    frozenRows: 0,
  };
  for (const [address, raw] of Object.entries(otherCells))
    other.cells[address] = { raw };
  workbook.sheets.push(other);
  if (definedNames) workbook.definedNames = definedNames;
  return workbook;
}

function valueOf(workbook, address, sheetIndex = 0) {
  const { calculator } = getWorkbookCalculation(workbook);
  return calculator.getTypedValue(workbook.sheets[sheetIndex].id, address);
}

/** Calculates one formula placed in Z1 of `workbook`'s first sheet. */
function evaluate(formula, cells = {}, otherCells = {}, definedNames) {
  const workbook = build({ ...cells, Z1: formula }, otherCells, definedNames);
  return valueOf(workbook, "Z1");
}

// Column A: number, number, text, blank, number, boolean. Column B holds keys,
// column C numbers. Rows 5 and 7 are blank in every column.
const data = {
  A1: "Amount",
  A2: 10,
  A3: 20.5,
  A4: "text",
  A6: 5,
  A8: true,
  B1: "Key",
  B2: "a",
  B3: "b",
  B4: "c",
  B6: "a",
  C2: 1,
  C3: 2,
  C4: 3,
  C6: 4,
};

describe("whole-column and whole-row references", () => {
  test.each([
    ["=SUM(A:A)", 35.5],
    ["=COUNT(A:A)", 3],
    ["=COUNTA(A:A)", 6],
    ["=AVERAGE(A:A)", 35.5 / 3],
    ["=MAX(A:A)", 20.5],
    ["=MIN(A:A)", 5],
    ["=SUM(A:C)", 35.5 + 10],
    ["=SUM($A:$A)", 35.5],
    ["=SUM(A2:A1048576)", 35.5],
    ['=COUNTIF(B:B,"a")', 2],
    ['=COUNTIF(A:A,">9")', 2],
    ['=SUMIF(B:B,"a",C:C)', 5],
    ['=SUMIFS(C:C,B:B,"a")', 5],
    ['=COUNTIFS(B:B,"a",C:C,">3")', 1],
    ["=SUMPRODUCT(A:A,C:C)", 10 + 41 + 20],
    ['=SUMPRODUCT((B:B="a")*C:C)', 5],
  ])("%s", (formula, expected) => {
    const result = evaluate(formula, data);
    expect(result.type).toBe("number");
    expect(result.value).toBeCloseTo(expected, 10);
  });

  test("a whole column holding only blanks and text behaves like an empty range", () => {
    expect(evaluate("=SUM(Q:Q)", data)).toMatchObject({ value: 0 });
    expect(evaluate("=COUNT(B:B)", data)).toMatchObject({ value: 0 });
    expect(evaluate("=MAX(Q:Q)", data)).toMatchObject({ value: 0 });
    expect(evaluate("=AVERAGE(Q:Q)", data)).toMatchObject({
      type: "error",
      value: "#DIV/0!",
    });
  });

  test("whole-row references read the used columns of the row", () => {
    const cells = { A1: 1, B1: 2, D1: 4, A2: 100 };
    expect(
      valueOf(build({ ...cells, A5: "=SUM(1:1)", A6: "=SUM(1:2)" }), "A5"),
    ).toMatchObject({ value: 7 });
    expect(
      valueOf(build({ ...cells, A5: "=SUM(1:1)", A6: "=SUM(1:2)" }), "A6"),
    ).toMatchObject({ value: 107 });
  });

  test("a formula inside the column it reads is a circular reference", () => {
    const workbook = build({ A1: 1, A2: 2, A3: "=SUM(A:A)" });
    expect(valueOf(workbook, "A3")).toMatchObject({
      type: "error",
      value: "#CYCLE!",
    });
  });

  test("lookups over whole columns", () => {
    expect(evaluate('=VLOOKUP("b",B:C,2,FALSE)', data).value).toBe(2);
    expect(evaluate('=VLOOKUP("a",B:C,2,FALSE)', data).value).toBe(1);
    expect(evaluate('=XLOOKUP("c",B:B,C:C)', data).value).toBe(3);
    expect(evaluate('=XLOOKUP("zz",B:B,C:C,"none")', data).value).toBe("none");
    expect(evaluate('=MATCH("c",B:B,0)', data).value).toBe(4);
    expect(evaluate("=INDEX(C:C,4)", data).value).toBe(3);
    expect(evaluate("=INDEX(C:C,6)", data).value).toBe(4);
    expect(evaluate("=INDEX(B:C,3,2)", data).value).toBe(2);
    // Past the used part of the column the cell is blank, as in Excel.
    expect(evaluate("=INDEX(C:C,900000)", data).value).toBe(0);
    expect(evaluate('=VLOOKUP("nope",B:C,2,FALSE)', data)).toMatchObject({
      value: "#N/A",
    });
    expect(evaluate("=LOOKUP(2,A:A)", { A1: 1, A2: 2, A3: 5 })).toMatchObject({
      value: 2,
    });
    expect(
      evaluate("=MATCH(1E+307,A:A)", { A1: 1, A2: 2, A3: 5, A5: 9 }).value,
    ).toBe(5);
  });

  test("a whole-column lookup table is not held to the rectangle limit", () => {
    const cells = {};
    for (let row = 1; row <= 12000; row++) {
      cells[`A${row}`] = `key${row}`;
      cells[`B${row}`] = row * 2;
    }
    expect(evaluate('=VLOOKUP("key11999",A:B,2,FALSE)', cells).value).toBe(
      23998,
    );
    // An ordinary rectangle within the 100,000 cell limit works; a larger one is refused.
    expect(evaluate('=VLOOKUP("key9",A1:B12000,2,FALSE)', cells).value).toBe(
      18,
    );
    expect(evaluate('=VLOOKUP("key9",A1:B50001,2,FALSE)', cells)).toMatchObject(
      { type: "error", value: "#LIMIT!" },
    );
  });

  test("ROWS and COLUMNS see the full Excel dimensions", () => {
    expect(evaluate("=ROWS(A:A)", data).value).toBe(1048576);
    expect(evaluate("=COLUMNS(1:1)", data).value).toBe(16384);
    expect(evaluate("=ROWS(A:C)", data).value).toBe(1048576);
    expect(evaluate("=COLUMNS(A:C)", data).value).toBe(3);
    expect(evaluate("=ROWS(3:5)", data).value).toBe(3);
    expect(evaluate("=ROW(B:B)", data).value).toBe(1);
    // Neither reads the cells, so a formula may sit inside the reference.
    expect(
      valueOf(build({ A1: 1, A2: "=ROWS(A:A)", A3: "=ROW(A:A)" }), "A2").value,
    ).toBe(1048576);
    expect(valueOf(build({ A1: "=COLUMNS(1:1)" }), "A1").value).toBe(16384);
    expect(evaluate("=COLUMN(C:E)", data).value).toBe(3);
  });

  test("cross-sheet whole columns", () => {
    const other = { A1: 7, A3: 8, A9: "x", B2: "q" };
    expect(evaluate("=SUM(Other!A:A)", data, other).value).toBe(15);
    expect(evaluate("=SUM(Other!$A:$A)", data, other).value).toBe(15);
    expect(evaluate("=COUNTA(Other!A:B)", data, other).value).toBe(4);
    expect(evaluate("=SUM(A:A)+SUM(Other!A:A)", data, other).value).toBe(50.5);
    expect(evaluate('=MATCH("x",Other!A:A,0)', data, other).value).toBe(9);
    expect(evaluate("=SUM('Other'!A:A)", data, other).value).toBe(15);
  });

  test("SUBTOTAL and AGGREGATE accept whole columns", () => {
    expect(evaluate("=SUBTOTAL(9,A:A)", data).value).toBeCloseTo(35.5);
    expect(evaluate("=AGGREGATE(9,6,A:A)", data).value).toBeCloseTo(35.5);
  });

  test("a whole column is charged for the cells it uses, not for 1,048,576", () => {
    // Several hundred formulas each read a whole column; every one of them would
    // be refused if the column were counted as a rectangle of a million cells.
    const cells = { A1: 1, A2: 2 };
    for (let row = 1; row <= 300; row++) cells[`C${row}`] = "=SUM(A:A)";
    const workbook = build(cells);
    expect(valueOf(workbook, "C300")).toMatchObject({ value: 3 });
    const report = getWorkbookCalculation(workbook).report;
    expect(report.resources.stopped).toBeUndefined();
  });

  test("a column that would need more than a million cells is refused", () => {
    const cells = { A1: 1, A1048576: 2, B1: 1, C1: 1 };
    expect(evaluate("=SUM(A:C)", cells)).toMatchObject({
      type: "error",
      value: "#LIMIT!",
    });
    // One column of the same height is within the limit.
    expect(evaluate("=SUM(A:A)", cells).value).toBe(3);
  });

  test("whole-column references survive row and column insertion", () => {
    const workbook = build({
      A1: 1,
      A2: 2,
      B1: "=SUM(A:A)",
      B2: "=SUM($A:$A)",
    });
    const sheetId = workbook.sheets[0].id;
    const withRow = applyStructuralEdit(workbook, sheetId, {
      axis: "row",
      index: 0,
      count: 2,
      remove: false,
    });
    expect(withRow.sheets[0].cells.B3.raw).toBe("=SUM(A:A)");
    expect(withRow.sheets[0].cells.B4.raw).toBe("=SUM($A:$A)");
    expect(valueOf(withRow, "B3")).toMatchObject({ value: 3 });
    const withColumn = applyStructuralEdit(workbook, sheetId, {
      axis: "column",
      index: 0,
      count: 1,
      remove: false,
    });
    expect(withColumn.sheets[0].cells.C1.raw).toBe("=SUM(B:B)");
    expect(withColumn.sheets[0].cells.C2.raw).toBe("=SUM($B:$B)");
    expect(valueOf(withColumn, "C1")).toMatchObject({ value: 3 });
  });

  test("whole-column references shift when a formula is filled sideways", () => {
    expect(shiftFormulaReferences("=SUM(A:A)", 5, 1)).toBe("=SUM(B:B)");
    expect(shiftFormulaReferences("=SUM($A:A)", 0, 2)).toBe("=SUM($A:C)");
    expect(shiftFormulaReferences("=SUM(1:1)", 3, 4)).toBe("=SUM(4:4)");
    const workbook = build({ A1: 1, B1: 10, C1: 100, A2: "=SUM(A:A)" });
    const sheetId = workbook.sheets[0].id;
    const preview = buildFillPreview(workbook, sheetId, "A2:C2", "right");
    const filled = applyCellChangePreview(workbook, preview);
    expect(filled.sheets[0].cells.B2.raw).toBe("=SUM(B:B)");
    expect(filled.sheets[0].cells.C2.raw).toBe("=SUM(C:C)");
  });

  test("whole-column references stay put when a formula is filled down", () => {
    const workbook = build({ B1: 5, B2: 6, D1: "=SUM(B:B)" });
    const sheetId = workbook.sheets[0].id;
    const preview = buildFillPreview(workbook, sheetId, "D1:D3", "down");
    const filled = applyCellChangePreview(workbook, preview);
    expect(filled.sheets[0].cells.D3.raw).toBe("=SUM(B:B)");
    expect(valueOf(filled, "D3")).toMatchObject({ value: 11 });
  });
});

describe("whole columns and array formulas", () => {
  test("spilled cells that land in the column are included", () => {
    const workbook = build({ C1: "=SEQUENCE(3)", D1: "=SUM(C:C)" });
    expect(valueOf(workbook, "D1").value).toBe(6);
  });

  test("an array function can take a whole column", () => {
    const workbook = build({ A1: 3, A2: 1, A3: 2, C1: "=SORT(A:A)" });
    expect(valueOf(workbook, "C1").value).toBe(1);
    expect(valueOf(workbook, "C2").value).toBe(2);
    expect(valueOf(workbook, "C3").value).toBe(3);
  });

  test("LET and named-formula evaluation accept whole columns", () => {
    expect(evaluate("=LET(x,A:A,SUM(x))", { A1: 3, A2: 4 }).value).toBe(7);
  });
});

describe("recalculation with whole-column references", () => {
  const edit = (workbook, address, raw) =>
    applyCellPatchTransaction(workbook, [
      { sheetId: workbook.sheets[0].id, address, cell: { raw } },
    ]);

  test("editing a cell that was empty recalculates the sum", () => {
    let workbook = build({ A1: 1, A2: 2, C1: "=SUM(A:A)", C2: "=COUNT(A:A)" });
    expect(valueOf(workbook, "C1").value).toBe(3);
    workbook = edit(workbook, "A40", 10);
    expect(valueOf(workbook, "C1").value).toBe(13);
    expect(valueOf(workbook, "C2").value).toBe(3);
    // Far below the used area.
    workbook = edit(workbook, "A5000", 100);
    expect(valueOf(workbook, "C1").value).toBe(113);
    // Clearing a cell again.
    workbook = edit(workbook, "A40", null);
    expect(valueOf(workbook, "C1").value).toBe(103);
  });

  test("editing a cell in a whole row or other sheet's column recalculates", () => {
    let workbook = build(
      { A3: 1, C1: "=SUM(3:3)", C2: "=SUM(Other!B:B)" },
      { B1: 5 },
    );
    expect(valueOf(workbook, "C1").value).toBe(1);
    workbook = edit(workbook, "H3", 9);
    expect(valueOf(workbook, "C1").value).toBe(10);
    workbook = applyCellPatchTransaction(workbook, [
      { sheetId: "sheet-other", address: "B77", cell: { raw: 2 } },
    ]);
    expect(valueOf(workbook, "C2").value).toBe(7);
  });

  test("a change flowing through a formula inside the column is picked up", () => {
    let workbook = build({
      A1: 1,
      A2: "=B1*2",
      B1: 4,
      C1: "=SUM(A:A)",
    });
    expect(valueOf(workbook, "C1").value).toBe(9);
    workbook = edit(workbook, "B1", 10);
    expect(valueOf(workbook, "C1").value).toBe(21);
  });

  test("unrelated edits keep results that did not depend on the column", () => {
    let workbook = build({ A1: 1, C1: "=SUM(A:A)", C2: "=SUM(B:B)", B1: 3 });
    expect(valueOf(workbook, "C2").value).toBe(3);
    workbook = edit(workbook, "A9", 4);
    expect(valueOf(workbook, "C1").value).toBe(5);
    expect(valueOf(workbook, "C2").value).toBe(3);
  });
});

describe("INDIRECT", () => {
  test("a cell reference as text", () => {
    expect(evaluate('=INDIRECT("A2")', data).value).toBe(10);
    expect(evaluate('=INDIRECT("$A$3")', data).value).toBe(20.5);
    expect(evaluate('=INDIRECT("a2")', data).value).toBe(10);
    expect(evaluate('=INDIRECT("A"&2)', data).value).toBe(10);
    expect(evaluate('=INDIRECT("B"&MATCH("c",B:B,0))', data).value).toBe("c");
  });

  test("a range as text, inside another function", () => {
    expect(evaluate('=SUM(INDIRECT("A2:A3"))', data).value).toBe(30.5);
    expect(evaluate('=SUM(INDIRECT("A:A"))', data).value).toBe(35.5);
    expect(evaluate('=COUNTA(INDIRECT("2:3"))', data).value).toBe(6);
    expect(evaluate('=ROWS(INDIRECT("A2:A9"))', data).value).toBe(8);
  });

  test("a range spills when it is the whole result", () => {
    const workbook = build({ ...data, F1: '=INDIRECT("A2:A3")' });
    expect(valueOf(workbook, "F1").value).toBe(10);
    expect(valueOf(workbook, "F2").value).toBe(20.5);
  });

  test("sheet-qualified text", () => {
    const other = { A1: 7, A3: 8, B2: "q" };
    expect(evaluate('=INDIRECT("Other!A3")', data, other).value).toBe(8);
    expect(evaluate("=INDIRECT(\"'Other'!A3\")", data, other).value).toBe(8);
    expect(evaluate('=SUM(INDIRECT("Other!A1:A3"))', data, other).value).toBe(
      15,
    );
    expect(evaluate('=INDIRECT("Sheet1!A2")', data, other).value).toBe(10);
    expect(evaluate('=INDIRECT("Missing!A1")', data, other)).toMatchObject({
      value: "#REF!",
    });
  });

  test("a defined name", () => {
    const names = [
      { name: "Amounts", refersTo: "=Sheet1!$A$2:$A$3" },
      { name: "Total", refersTo: "=Other!$A$3" },
    ];
    expect(
      evaluate('=SUM(INDIRECT("Amounts"))', data, { A3: 8 }, names).value,
    ).toBe(30.5);
    expect(evaluate('=INDIRECT("Total")', data, { A3: 8 }, names).value).toBe(
      8,
    );
    expect(evaluate('=INDIRECT("NoSuchName")', data, {}, names)).toMatchObject({
      value: "#REF!",
    });
  });

  test("bad text gives #REF!", () => {
    for (const text of [
      "",
      "hello world",
      "A",
      "1",
      "A0",
      "A1:",
      "A1:B",
      "ZZZZ1",
      "A1:B2:C3",
      "[Book]Sheet1!A1",
      "A1048577",
    ])
      expect(evaluate(`=INDIRECT("${text}")`, data)).toMatchObject({
        type: "error",
        value: "#REF!",
      });
    expect(evaluate("=INDIRECT(A1:A2)", data)).toMatchObject({ type: "error" });
    expect(evaluate("=INDIRECT(#REF!)", data)).toMatchObject({ type: "error" });
  });

  test("R1C1 style when the second argument is FALSE", () => {
    expect(evaluate('=INDIRECT("R2C1",FALSE)', data).value).toBe(10);
    expect(evaluate('=INDIRECT("R[1]C[-26]",0)', data)).toMatchObject({
      value: "#REF!",
    });
    expect(evaluate('=INDIRECT("R[1]C[-25]",0)', data).value).toBe(10);
    expect(
      valueOf(build({ ...data, D5: '=INDIRECT("R[-3]C[-3]",FALSE)' }), "D5")
        .value,
    ).toBe(10);
    expect(
      valueOf(build({ ...data, D5: '=INDIRECT("R[1]C[-3]",FALSE)' }), "D5")
        .value,
    ).toBe(5);
    expect(evaluate('=SUM(INDIRECT("R2C1:R3C1",FALSE))', data).value).toBe(
      30.5,
    );
    expect(evaluate('=SUM(INDIRECT("C1",FALSE))', data).value).toBe(35.5);
    expect(evaluate('=INDIRECT("A2",FALSE)', data)).toMatchObject({
      value: "#REF!",
    });
    expect(evaluate('=INDIRECT("A2",TRUE)', data).value).toBe(10);
  });

  test("a reference to the formula's own cell is a circular reference", () => {
    const workbook = build({ A1: '=INDIRECT("A1")' });
    expect(valueOf(workbook, "A1")).toMatchObject({
      type: "error",
      value: "#CYCLE!",
    });
    const range = build({ A1: 1, A2: '=SUM(INDIRECT("A1:A3"))' });
    expect(valueOf(range, "A2")).toMatchObject({
      type: "error",
      value: "#CYCLE!",
    });
    const pair = build({
      A1: '=INDIRECT("B1")+1',
      B1: '=INDIRECT("A1")+1',
    });
    expect(valueOf(pair, "A1").value).toBe("#CYCLE!");
  });

  test("recalculates when the cell it points at changes", () => {
    let workbook = build({ A1: "B1", B1: 5, C1: "=INDIRECT(A1)*2" });
    expect(valueOf(workbook, "C1").value).toBe(10);
    workbook = applyCellPatchTransaction(workbook, [
      { sheetId: workbook.sheets[0].id, address: "B1", cell: { raw: 8 } },
    ]);
    expect(valueOf(workbook, "C1").value).toBe(16);
    // Changing the text moves the target to a cell nothing else referenced.
    workbook = applyCellPatchTransaction(workbook, [
      { sheetId: workbook.sheets[0].id, address: "B9", cell: { raw: 100 } },
      { sheetId: workbook.sheets[0].id, address: "A1", cell: { raw: "B9" } },
    ]);
    expect(valueOf(workbook, "C1").value).toBe(200);
  });
});

describe("OFFSET", () => {
  test("shifts a reference", () => {
    expect(evaluate("=OFFSET(A1,1,0)", data).value).toBe(10);
    expect(evaluate("=OFFSET(A1,2,1)", data).value).toBe("b");
    expect(evaluate("=OFFSET(C6,-2,-2)", data).value).toBe("text");
    expect(evaluate("=OFFSET(A2,0,0)", data).value).toBe(10);
    expect(evaluate("=OFFSET(A1,,1)", data).value).toBe("Key");
  });

  test("height and width", () => {
    expect(evaluate("=SUM(OFFSET(A1,1,0,3,1))", data).value).toBe(30.5);
    expect(evaluate("=SUM(OFFSET(A1,1,0,2,3))", data).value).toBe(
      10 + 20.5 + 1 + 2,
    );
    expect(evaluate("=ROWS(OFFSET(A1,0,0,7,1))", data).value).toBe(7);
    expect(evaluate("=COLUMNS(OFFSET(A1,0,0,1,4))", data).value).toBe(4);
    expect(evaluate("=SUM(OFFSET(A2:A3,0,2))", data).value).toBe(3);
    expect(evaluate("=SUM(OFFSET(A2:A3,0,2,3,1))", data).value).toBe(6);
    expect(evaluate("=COUNT(OFFSET(A1,1,0,COUNT(A:A),1))", data).value).toBe(2);
  });

  test("a negative height or width extends upwards or to the left", () => {
    expect(evaluate("=SUM(OFFSET(A3,0,0,-2,1))", data).value).toBe(30.5);
    expect(evaluate("=SUM(OFFSET(C3,0,0,1,-2))", data).value).toBe(2);
  });

  test("a multi-cell result spills when it is the whole result", () => {
    const workbook = build({ ...data, F1: "=OFFSET(A1,1,0,3,2)" });
    expect(valueOf(workbook, "F1").value).toBe(10);
    expect(valueOf(workbook, "G1").value).toBe("a");
    expect(valueOf(workbook, "F2").value).toBe(20.5);
    expect(valueOf(workbook, "G3").value).toBe("c");
    // Another formula can read the spilled cells.
    const reader = build({
      ...data,
      F1: "=OFFSET(A1,1,0,3,1)",
      H1: "=SUM(F1:F3)",
    });
    expect(valueOf(reader, "H1").value).toBe(10 + 20.5 + 0);
  });

  test("a result outside the sheet is #REF!", () => {
    expect(evaluate("=OFFSET(A1,-1,0)", data)).toMatchObject({
      value: "#REF!",
    });
    expect(evaluate("=OFFSET(A1,0,-1)", data)).toMatchObject({
      value: "#REF!",
    });
    expect(evaluate("=OFFSET(A1,1048576,0)", data)).toMatchObject({
      value: "#REF!",
    });
    expect(evaluate("=OFFSET(A1,0,16384)", data)).toMatchObject({
      value: "#REF!",
    });
    expect(evaluate("=OFFSET(A1,0,0,0,1)", data)).toMatchObject({
      value: "#REF!",
    });
    expect(evaluate("=SUM(OFFSET(A1,1048570,0,10,1))", data)).toMatchObject({
      value: "#REF!",
    });
    expect(evaluate("=OFFSET(A:A,1,0)", data)).toMatchObject({
      value: "#REF!",
    });
  });

  test("bad arguments", () => {
    expect(evaluate("=OFFSET(A1,1)", data)).toMatchObject({ value: "#VALUE!" });
    expect(evaluate("=OFFSET(5,1,1)", data)).toMatchObject({
      value: "#VALUE!",
    });
    expect(evaluate('=OFFSET(A1,"x",1)', data)).toMatchObject({
      value: "#VALUE!",
    });
  });

  test("works across sheets and on whole columns", () => {
    expect(evaluate("=OFFSET(Other!A1,2,0)", data, { A3: 8 }).value).toBe(8);
    expect(evaluate("=SUM(OFFSET(A:A,0,2))", data).value).toBe(10);
    expect(
      evaluate("=SUM(OFFSET(Other!A1,0,0,3,1))", data, { A3: 8, A1: 1 }).value,
    ).toBe(9);
  });

  test("a reference to the formula's own cell is a circular reference", () => {
    const workbook = build({ A1: 1, A2: "=SUM(OFFSET(A1,0,0,3,1))" });
    expect(valueOf(workbook, "A2")).toMatchObject({
      type: "error",
      value: "#CYCLE!",
    });
  });

  test("recalculates when anything in the workbook changes", () => {
    let workbook = build({
      A1: 1,
      A2: 2,
      A3: 3,
      B1: 2,
      C1: "=SUM(OFFSET(A1,0,0,B1,1))",
    });
    expect(valueOf(workbook, "C1").value).toBe(3);
    workbook = applyCellPatchTransaction(workbook, [
      { sheetId: workbook.sheets[0].id, address: "B1", cell: { raw: 3 } },
    ]);
    expect(valueOf(workbook, "C1").value).toBe(6);
    workbook = applyCellPatchTransaction(workbook, [
      { sheetId: workbook.sheets[0].id, address: "A3", cell: { raw: 30 } },
    ]);
    expect(valueOf(workbook, "C1").value).toBe(33);
  });
});

describe("performance", () => {
  test("200 formulas reading a column of 5,000 filled cells calculate quickly", () => {
    const cells = {};
    for (let row = 1; row <= 5000; row++) cells[`A${row}`] = row;
    for (let row = 1; row <= 200; row++)
      cells[`C${row}`] =
        row % 4 === 0
          ? `=COUNTIF(A:A,">${row}")`
          : row % 4 === 1
            ? "=SUM(A:A)"
            : row % 4 === 2
              ? `=VLOOKUP(${row},A:A,1,FALSE)`
              : `=MATCH(${row},A:A,0)`;
    const workbook = build(cells);
    const started = performance.now();
    const { calculator } = getWorkbookCalculation(workbook);
    const elapsed = performance.now() - started;
    const sheetId = workbook.sheets[0].id;
    console.info(
      `[perf] 200 whole-column formulas over 5,000 cells: ${elapsed.toFixed(0)} ms`,
    );
    expect(calculator.getTypedValue(sheetId, "C1").value).toBe(12502500);
    expect(calculator.getTypedValue(sheetId, "C4").value).toBe(4996);
    expect(calculator.getTypedValue(sheetId, "C2").value).toBe(2);
    expect(calculator.getTypedValue(sheetId, "C3").value).toBe(3);
    // About 0.5 s on a quiet machine. The bound is loose on purpose: it is there to catch work
    // that grows with the million addresses of a column, not to time the machine it runs on.
    expect(elapsed).toBeLessThan(5000);
  });

  test("an edit recalculates incrementally and quickly", () => {
    const cells = {};
    for (let row = 1; row <= 5000; row++) cells[`A${row}`] = row;
    for (let row = 1; row <= 200; row++) cells[`C${row}`] = "=SUM(A:A)";
    let workbook = build(cells);
    getWorkbookCalculation(workbook);
    workbook = applyCellPatchTransaction(workbook, [
      { sheetId: workbook.sheets[0].id, address: "A6000", cell: { raw: 1 } },
    ]);
    const started = performance.now();
    const { calculator } = getWorkbookCalculation(workbook);
    const elapsed = performance.now() - started;
    console.info(
      `[perf] recalculation after one edit: ${elapsed.toFixed(0)} ms`,
    );
    expect(calculator.getTypedValue(workbook.sheets[0].id, "C200").value).toBe(
      12502501,
    );
    // About 0.5 s on a quiet machine. The bound is loose on purpose: it is there to catch work
    // that grows with the million addresses of a column, not to time the machine it runs on.
    expect(elapsed).toBeLessThan(5000);
  });
});
