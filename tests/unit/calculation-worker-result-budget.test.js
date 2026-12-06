import { beforeAll, describe, expect, test } from "vitest";
import {
  calculationBudgetScaling,
  resolveCalculationResultBudgetBytes,
  resolveWorkbookCalculationBudget,
} from "../../src/app/01-schemas-date-functions-and-validation.js";
import {
  createBlankWorkbook,
  getWorkbookCalculation,
  normalizeWorkbookInput,
  withCalculationSettings,
} from "../../src/app/03-workbook-model.js";

/*
 * A worker's result holds a signature of the inputs and one record per formula, so a workbook with
 * many formulas has a result much larger than its inputs. These tests run the real worker module
 * (with a stand-in for the worker's `self`) on a workbook that is half formulas.
 */

/** `rows` rows of three numbers and three formulas, plus one total. */
function formulaHeavyWorkbook(rows) {
  const workbook = createBlankWorkbook("Formula heavy");
  const cells = workbook.sheets[0].cells;
  for (let row = 1; row <= rows; row++) {
    cells[`A${row}`] = { raw: row % 100 };
    cells[`B${row}`] = { raw: (row * 7) % 100 };
    cells[`C${row}`] = { raw: (row * 3) % 100 };
    cells[`D${row}`] = { raw: `=A${row}+B${row}` };
    cells[`E${row}`] = { raw: `=D${row}*2` };
    cells[`F${row}`] = { raw: `=SUM(A${row}:C${row})` };
  }
  cells.H1 = { raw: `=SUM(F1:F${rows})` };
  return normalizeWorkbookInput(workbook);
}

let runWorker;
beforeAll(async () => {
  const replies = [];
  globalThis.self = { postMessage: (reply) => replies.push(reply) };
  await import("../../src/workers/calculation.worker.js");
  runWorker = (request) => {
    globalThis.self.onmessage({ data: request });
    return replies.pop();
  };
});

describe("the size a worker result may have", () => {
  test("a large workbook that is half formulas gets its result", () => {
    const rows = 12000,
      workbook = formulaHeavyWorkbook(rows),
      budget = resolveWorkbookCalculationBudget(workbook);
    // Large enough for the scaled budgets to apply.
    expect(budget.inputBytes).toBeGreaterThan(
      calculationBudgetScaling.inputBytes,
    );
    const reply = runWorker({
      id: 1,
      force: false,
      workbook: structuredClone(workbook),
      extensionAvailability: [],
    });
    expect(reply.error).toBeUndefined();
    expect(reply.result.report.cells).toHaveLength(rows * 3 + 1);
    expect(
      reply.result.report.cells.filter((cell) => cell.status === "error"),
    ).toEqual([]);
    let expectedTotal = 0;
    for (let row = 1; row <= rows; row++)
      expectedTotal += (row % 100) + ((row * 7) % 100) + ((row * 3) % 100);
    expect(
      reply.result.report.cells.find((cell) => cell.address === "H1").result
        .value,
    ).toBe(expectedTotal);
    // The result is larger than the working-data budget, which is why it has its own allowance.
    expect(
      resolveCalculationResultBudgetBytes(workbook, budget, reply.result),
    ).toBeGreaterThan(budget.memoryBudgetBytes);
  }, 60000);

  test("a configured memory budget is used as given", () => {
    const workbook = formulaHeavyWorkbook(12000);
    const configured = withCalculationSettings(workbook, {
      ...getWorkbookCalculation(formulaHeavyWorkbook(1)).report.settings,
      memoryBudgetMiB: 32,
    });
    const budget = resolveWorkbookCalculationBudget(configured);
    expect(budget.memoryBudgetBytes).toBe(32 * 1024 * 1024);
    expect(
      resolveCalculationResultBudgetBytes(configured, budget, {
        inputSignature: "x".repeat(1000),
        report: { cells: new Array(36001) },
      }),
    ).toBe(32 * 1024 * 1024);
    const reply = runWorker({
      id: 2,
      force: false,
      workbook: structuredClone(configured),
      extensionAvailability: [],
    });
    expect(reply.result).toBeUndefined();
    expect(reply.error).toMatch(/^#LIMIT!/);
  }, 60000);

  test("a small workbook keeps the memory budget as its result limit", () => {
    const workbook = formulaHeavyWorkbook(50),
      budget = resolveWorkbookCalculationBudget(workbook);
    expect(
      resolveCalculationResultBudgetBytes(workbook, budget, {
        inputSignature: "x".repeat(1000),
        report: { cells: new Array(151) },
      }),
    ).toBe(budget.memoryBudgetBytes);
  });

  test("the allowance is capped", () => {
    const workbook = formulaHeavyWorkbook(12000),
      budget = resolveWorkbookCalculationBudget(workbook);
    expect(
      resolveCalculationResultBudgetBytes(workbook, budget, {
        inputSignature: "",
        report: { cells: new Array(5_000_000) },
      }),
    ).toBe(calculationBudgetScaling.maxScaledResultBytes);
  });
});
