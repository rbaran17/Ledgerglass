import { describe, expect, test } from "vitest";
import {
  createBlankWorkbook,
  getWorkbookCalculation,
  normalizeWorkbookInput,
} from "../../src/app/03-workbook-model.js";

/*
 * Data table used by every test (rows 2-6):
 *
 *      A      B    C        D (date)
 *  2   pen    10   x        2024-03-05
 *  3   cup    20   #DIV/0!  2024-04-01
 *  4   pen    30   3        2024-03-20
 *  5   pen     4   4        2024-05-02
 *  6   cup    50   5        2024-03-31
 *
 * pen rows = 2,4,5 -> B sum 10+30+4 = 44;  cup rows = 3,6 -> 20+50 = 70
 * March rows = 2,4,6 -> 10+30+50 = 90;  B>5 rows = 2,3,4,6;  sum(B) = 114
 */
const data = {
  A2: "pen", B2: 10, C2: "x", D2: "=DATE(2024,3,5)",
  A3: "cup", B3: 20, C3: "=1/0", D3: "=DATE(2024,4,1)",
  A4: "pen", B4: 30, C4: 3, D4: "=DATE(2024,3,20)",
  A5: "pen", B5: 4, C5: 4, D5: "=DATE(2024,5,2)",
  A6: "cup", B6: 50, C6: 5, D6: "=DATE(2024,3,31)",
};

function run(formula) {
  const workbook = createBlankWorkbook("Unit");
  const sheet = workbook.sheets[0];
  for (const [a, raw] of Object.entries(data)) sheet.cells[a] = { raw };
  sheet.cells.F1 = { raw: formula.startsWith("=") ? formula : `=${formula}` };
  normalizeWorkbookInput(workbook);
  const { calculator } = getWorkbookCalculation(workbook);
  return {
    value: calculator.getTypedValue(sheet.id, "F1"),
    at: (a) => calculator.getTypedValue(sheet.id, a),
  };
}
// Typed value -> plain JS value (errors become their "#..." text).
const v = (f) => run(f).value.value;

describe("array coercion in function arguments (Excel semantics)", () => {
  const cases = [
    ['SUMPRODUCT(--(A2:A6="pen"),B2:B6)', 44],
    ['SUMPRODUCT(-(-(A2:A6="pen")),B2:B6)', 44],
    ['SUMPRODUCT((A2:A6="pen")*1,B2:B6)', 44],
    ['SUMPRODUCT((A2:A6="pen")+0,B2:B6)', 44],
    ["SUMPRODUCT(1*(B2:B6>5))", 4],
    ["SUMPRODUCT(--(B2:B6>5))", 4],
    ['N(A2="pen")', 1],
    ['SUM(--(A2:A6="pen"))', 3],
    ['SUM((A2:A6="pen")*(B2:B6))', 44],
    ['SUMPRODUCT((A2:A6="pen")*(B2:B6))', 44],
    ['SUM(IF(A2:A6="pen",B2:B6))', 44],
    ['MAX(IF(A2:A6="pen",B2:B6))', 30],
    ['AVERAGE(IF(A2:A6="pen",B2:B6))', 44 / 3],
    ['COUNT(IF(A2:A6="pen",B2:B6))', 3],
    ['SUMPRODUCT((A2:A6="pen")*(B2:B6>5))', 2],
    ['SUMPRODUCT((A2:A6="pen")+(A2:A6="cup"),B2:B6)', 114],
    ['SUMPRODUCT(--(LEFT(A2:A6,1)="p"),B2:B6)', 44],
    ["SUMPRODUCT(--(MONTH(D2:D6)=3),B2:B6)", 90],
    ['SUMPRODUCT(--ISNUMBER(SEARCH("e",A2:A6)))', 3],
    ["SUM(-B2:B6)", -114],
    ["SUM(+B2:B6)", 114],
    ["SUMPRODUCT(-B2:B6)", -114],
    ["SUMPRODUCT(+B2:B6)", 114],
    ["SUMPRODUCT(--B2:B6)", 114],
    ["SUMPRODUCT(B2:B6%)", 1.14],
    ["SUM(B2:B6%)", 1.14],
    ["SUMPRODUCT(B2:B6)", 114],
    ["SUMPRODUCT(B2:B6,B2:B6)", 100 + 400 + 900 + 16 + 2500],
    ["SUMPRODUCT(LEN(A2:A6))", 15],
    ["SUMPRODUCT(ABS(-B2:B6))", 114],
    ["--TRUE", 1],
    // SUMPRODUCT treats booleans and text inside arrays as zero.
    ['SUMPRODUCT(A2:A6="pen",B2:B6)', 0],
    ["SUMPRODUCT(A2:A6,B2:B6)", 0],
  ];
  test.each(cases)("%s", (formula, expected) => {
    expect(v(formula)).toBeCloseTo(expected, 9);
  });

  test("mismatched dimensions give #VALUE!", () => {
    expect(String(v("SUMPRODUCT(B2:B6,B2:B5)"))).toContain("#VALUE!");
    expect(String(v('SUMPRODUCT(--(A2:A5="pen"),B2:B6)'))).toContain("#VALUE!");
  });

  test("errors inside arrays propagate", () => {
    expect(String(v("SUMPRODUCT(C2:C6,B2:B6)"))).toContain("#DIV/0!");
    expect(String(v("SUMPRODUCT(--(C2:C6>3),B2:B6)"))).toContain("#DIV/0!");
    expect(String(v("SUM(--(C2:C6>3))"))).toContain("#DIV/0!");
  });

  test("scalar and spilling behaviour is unchanged", () => {
    expect(v("-5")).toBe(-5);
    expect(v("-(2+3)")).toBe(-5);
    expect(v("--5")).toBe(5);
    expect(v("50%")).toBe(0.5);
    expect(v("-B2")).toBe(-10);
    expect(v('--("3")')).toBe(3);
    expect(v('IF(A2="pen",B2,0)')).toBe(10);
    const spill = run("B2:B3*2");
    expect([spill.at("F1").value, spill.at("F2").value]).toEqual([20, 40]);
    const seq = run("SEQUENCE(3)");
    expect([seq.at("F1").value, seq.at("F2").value, seq.at("F3").value]).toEqual([1, 2, 3]);
    const neg = run("-B2:B3");
    expect([neg.at("F1").value, neg.at("F2").value]).toEqual([-10, -20]);
  });
});
