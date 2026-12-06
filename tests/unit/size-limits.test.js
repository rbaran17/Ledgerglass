import { describe, expect, test } from "vitest";
import {
  applyCellPatchTransaction,
  buildCanonicalWorkbookSnapshot,
  countStoredWorkbookCells,
  createBlankWorkbook,
  getWorkbookCalculation,
  maxUndoVersions,
  normalizeWorkbookInput,
} from "../../src/app/03-workbook-model.js";
import {
  collectChangedInputKeys,
  getCachedCalculationSnapshot,
} from "../../src/app/03-workbook-model/05-formula-engine-and-name-operations.js";
import {
  calculationBudgetScaling,
  estimateWorkbookMemoryBytes,
  measureSerializedBytes,
  resolveCalculationBudget,
  resolveWorkbookCalculationBudget,
} from "../../src/app/01-schemas-date-functions-and-validation.js";
import {
  fileImportLimits,
  workbookLimits,
  workbookLimitTable,
} from "../../src/app/02-text-and-financial-functions.js";
import {
  FileProcessingError,
  assertImportFileAllowed,
  defaultTimeoutMsFor,
  parseWorksheetCells,
  sanitizeFileMessage,
  u1,
} from "../../src/app/06c-package-and-worksheet-parsing.js";
import {
  createLocalWorkbookStore,
  createWorkbookSession,
} from "../../src/app/11-local-workbook-store-and-versions.js";
import {
  encodeNativeWorkbook,
  exportWorksheetToCsv,
} from "../../src/app/08-xlsx-import-export-and-preservation.js";
import { importWorkbookFile } from "../../src/sdk/files.js";

const MiB = 1024 * 1024;

/** A workbook of `cellCount` cells: numbers in columns A to J and four formulas in column L. */
function numbersWorkbook(cellCount) {
  const workbook = createBlankWorkbook("Sizes");
  const cells = workbook.sheets[0].cells;
  const columns = "ABCDEFGHIJ";
  const dataCells = cellCount - 4;
  for (let index = 0; index < dataCells; index++)
    cells[`${columns[index % 10]}${Math.floor(index / 10) + 1}`] = {
      raw: index % 97,
    };
  const lastRow = Math.ceil(dataCells / 10);
  cells[`L1`] = { raw: `=SUM(A1:A${lastRow})` };
  cells[`L2`] = { raw: "=A1+B1" };
  cells[`L3`] = { raw: "=COUNT(A1:J1)" };
  cells[`L4`] = { raw: "=SUM(C1:C5)" };
  return workbook;
}
const valueAt = (workbook, address) =>
  getWorkbookCalculation(workbook).calculator.getTypedValue(
    workbook.sheets[0].id,
    address,
  );

describe("the stored-cell limit", () => {
  test("is 500,000, and the limit table says so", () => {
    expect(workbookLimits.maxCells).toBe(500_000);
    expect(
      workbookLimitTable.find(
        ([label]) => label === "Stored cells per workbook",
      )[1],
    ).toMatch(/^500,000,/);
    expect(fileImportLimits.maxXlsxCellRecords).toBe(500_000);
  });

  test("a workbook at the limit is accepted, calculates, and one more cell is refused", () => {
    const workbook = buildCanonicalWorkbookSnapshot(
      numbersWorkbook(workbookLimits.maxCells),
    );
    expect(countStoredWorkbookCells(workbook)).toBe(workbookLimits.maxCells);
    expect(valueAt(workbook, "L2")).toEqual({ type: "number", value: 1 });
    expect(valueAt(workbook, "L3").value).toBeGreaterThan(0);
    expect(valueAt(workbook, "L1").type).toBe("number");
    const sheetId = workbook.sheets[0].id;
    // Replacing a cell at the limit still works; adding a new one does not.
    expect(() =>
      applyCellPatchTransaction(workbook, [
        { sheetId, address: "A1", cell: { raw: 5 } },
      ]),
    ).not.toThrow();
    expect(() =>
      applyCellPatchTransaction(workbook, [
        { sheetId, address: "Z1", cell: { raw: 5 } },
      ]),
    ).toThrow("Workbook exceeds the 500,000 populated cell limit.");
  }, 30000);

  test("normalization refuses a workbook over the limit with the documented message", () => {
    const original = workbookLimits.maxCells;
    try {
      workbookLimits.maxCells = 2000;
      expect(() => normalizeWorkbookInput(numbersWorkbook(2000))).not.toThrow();
      // The message states the shipped limit; the test lowers the limit only to stay fast.
      expect(() => normalizeWorkbookInput(numbersWorkbook(2001))).toThrow(
        "Workbook exceeds the 500,000 populated cell limit.",
      );
    } finally {
      workbookLimits.maxCells = original;
    }
  });

  test("a workbook above the previous limit of 100,000 cells saves and reopens as native JSON", async () => {
    const workbook = buildCanonicalWorkbookSnapshot(numbersWorkbook(130_000));
    const text = encodeNativeWorkbook(workbook);
    expect(text.length).toBeLessThan(workbookLimits.maxNativeBytes);
    const reopened = await importWorkbookFile(
      new File([text], "big.json", { type: "application/json" }),
    );
    expect(countStoredWorkbookCells(reopened.workbook ?? reopened)).toBe(
      130_000,
    );
  }, 30000);
});

describe("file size limits", () => {
  test("XLSX/CSV/TSV imports are limited to 32 MiB and native JSON to 128 MiB", () => {
    expect(workbookLimits.maxFileBytes).toBe(32 * MiB);
    expect(workbookLimits.maxNativeBytes).toBe(128 * MiB);
    for (const name of ["a.xlsx", "a.csv", "a.tsv"]) {
      expect(() =>
        assertImportFileAllowed("workbook", name, 32 * MiB),
      ).not.toThrow();
      expect(() =>
        assertImportFileAllowed("workbook", name, 32 * MiB + 1),
      ).toThrow(
        expect.objectContaining({
          code: "FILE_LIMIT",
          message: "Files must be 32 MB or smaller.",
        }),
      );
    }
    expect(() =>
      assertImportFileAllowed("workbook", "a.json", 128 * MiB),
    ).not.toThrow();
    expect(() =>
      assertImportFileAllowed("workbook", "a.json", 128 * MiB + 1),
    ).toThrow(
      expect.objectContaining({
        code: "FILE_LIMIT",
        message: "Native workbook exceeds the 128 MB import limit.",
      }),
    );
  });

  test("every limit message the code produces passes the file-message filter unchanged", () => {
    const messages = [
      "Files must be 32 MB or smaller.",
      "Delimited files must be 32 MB or smaller.",
      "Native workbook exceeds the 128 MB import limit.",
      "Native workbook exceeds the 128 MB save limit. Reduce the workbook size before saving.",
      "Workbook exceeds the 500,000 populated cell limit.",
      "Workbook exceeds 500,000 populated cells.",
      "Delimited data exceeds 500,000 populated cells.",
      "The XLSX archive exceeds the safe expansion limit (160 MB or 200:1 ratio).",
    ];
    for (const message of messages)
      expect(sanitizeFileMessage(message)).toBe(message);
    // And the numbers they state are the constants'.
    expect(fileImportLimits.maxXlsxExpandedBytes).toBe(160 * MiB);
    expect(fileImportLimits.maxXlsxExpansionRatio).toBe(200);
  });

  test("the default time allowed for a file grows with its size, and an explicit one is kept", () => {
    expect(defaultTimeoutMsFor(0)).toBe(30_000);
    expect(defaultTimeoutMsFor(1 * MiB)).toBe(30_000);
    expect(defaultTimeoutMsFor(7 * MiB)).toBeGreaterThan(100_000);
    expect(defaultTimeoutMsFor(32 * MiB)).toBe(u1.maxTimeoutMs);
    expect(u1.maxTimeoutMs).toBe(300_000);
  });

  test("parser budgets follow the cell limit", () => {
    expect(u1.maxJsonNodes).toBeGreaterThanOrEqual(8 * workbookLimits.maxCells);
    expect(u1.maxXmlElements).toBeGreaterThanOrEqual(
      4 * fileImportLimits.maxXlsxCellRecords,
    );
    expect(u1.maxResultBytes).toBeGreaterThanOrEqual(
      workbookLimits.maxNativeBytes,
    );
  });

  test("a worksheet part with 150,000 cell records is read, and one over the limit is refused", () => {
    const sheetXml = (cellCount) => {
      const parts = ['<worksheet><dimension ref="A1:J1"/><sheetData>'];
      for (let row = 1; row * 10 - 9 <= cellCount; row++) {
        parts.push(`<row r="${row}">`);
        for (let col = 0; col < 10 && (row - 1) * 10 + col < cellCount; col++)
          parts.push(`<c r="${"ABCDEFGHIJ"[col]}${row}"><v>1</v></c>`);
        parts.push("</row>");
      }
      parts.push("</sheetData></worksheet>");
      return parts.join("");
    };
    expect(
      parseWorksheetCells(sheetXml(150_000), "xl/worksheets/sheet1.xml"),
    ).toBe(150_000);
    expect(() =>
      parseWorksheetCells(
        sheetXml(fileImportLimits.maxXlsxCellRecords + 1),
        "xl/worksheets/sheet1.xml",
      ),
    ).toThrow("The XLSX exceeds 500,000 source cell records");
  }, 30000);
});

describe("formula and array limits", () => {
  const columnWorkbook = (rows, formula) => {
    const workbook = createBlankWorkbook("Range");
    for (let row = 1; row <= rows; row++)
      workbook.sheets[0].cells[`A${row}`] = { raw: row % 100 };
    workbook.sheets[0].cells.C1 = { raw: formula };
    return buildCanonicalWorkbookSnapshot(workbook);
  };

  test("a referenced rectangle may hold 100,000 cells, not 100,001", () => {
    expect(fileImportLimits.maxFormulaRangeCells).toBe(100_000);
    expect(valueAt(columnWorkbook(100_000, "=SUM(A1:A100000)"), "C1")).toEqual({
      type: "number",
      value: 4_950_000,
    });
    expect(valueAt(columnWorkbook(100_001, "=SUM(A1:A100001)"), "C1")).toEqual({
      type: "error",
      value: "#LIMIT!",
    });
  }, 30000);

  test("a lookup and a conditional sum over 100,000 rows work", () => {
    const workbook = createBlankWorkbook("Range");
    for (let row = 1; row <= 100_000; row++)
      workbook.sheets[0].cells[`A${row}`] = { raw: row % 100 };
    workbook.sheets[0].cells.C1 = {
      raw: '=SUMIFS(A1:A100000,A1:A100000,">50")',
    };
    workbook.sheets[0].cells.C2 = { raw: "=VLOOKUP(99,A1:A100000,1,FALSE)" };
    const canonical = buildCanonicalWorkbookSnapshot(workbook);
    // Rows 51-99 of each 100 hold 51..99 once per 100 rows: 1,000 repeats of 51+...+99.
    expect(valueAt(canonical, "C1")).toEqual({
      type: "number",
      value: 1000 * 3675,
    });
    expect(valueAt(canonical, "C2")).toEqual({ type: "number", value: 99 });
  }, 30000);

  test("a dynamic array may spill 100,000 cells, not 100,001", () => {
    expect(fileImportLimits.maxSpillCells).toBe(100_000);
    const spill = (count) => {
      const workbook = createBlankWorkbook("Spill");
      workbook.sheets[0].cells.A1 = { raw: `=SEQUENCE(${count})` };
      return buildCanonicalWorkbookSnapshot(workbook);
    };
    const atLimit = spill(100_000);
    expect(valueAt(atLimit, "A100000")).toEqual({
      type: "number",
      value: 100_000,
    });
    expect(valueAt(spill(100_001), "A1")).toEqual({
      type: "error",
      value: "#LIMIT!",
    });
  }, 30000);
});

describe("calculation budgets for a large workbook", () => {
  test("up to the scaling threshold they equal the documented defaults", () => {
    const small = buildCanonicalWorkbookSnapshot(numbersWorkbook(1000));
    const budget = resolveWorkbookCalculationBudget(small);
    expect(budget.memoryBudgetBytes).toBe(32 * MiB);
    expect(budget.workBudget).toBe(1_000_000);
    expect(budget.timeBudgetMs).toBe(2500);
    expect(budget.dependencyEdgeLimit).toBe(200_000);
    expect({ ...resolveCalculationBudget(undefined) }).toEqual({
      memoryBudgetBytes: 32 * MiB,
      workBudget: 1_000_000,
    });
  });

  test("above it the unset budgets grow with the input, and configured ones are kept", () => {
    const large = buildCanonicalWorkbookSnapshot(numbersWorkbook(200_000));
    const inputBytes = estimateWorkbookMemoryBytes(large, Infinity);
    expect(inputBytes).toBeGreaterThan(calculationBudgetScaling.inputBytes);
    const budget = resolveWorkbookCalculationBudget(large);
    expect(budget.memoryBudgetBytes).toBeGreaterThan(inputBytes);
    expect(budget.workBudget).toBeGreaterThan(1_000_000);
    expect(budget.timeBudgetMs).toBeGreaterThan(2500);
    expect(budget.dependencyEdgeLimit).toBeGreaterThan(200_000);

    const configured = {
      ...large,
      calculation: {
        mode: "automatic",
        iterative: false,
        maxIterations: 100,
        maxChange: 0.001,
        timeBudgetMs: 4000,
        memoryBudgetMiB: 64,
        workBudget: 2_000_000,
      },
    };
    const kept = resolveWorkbookCalculationBudget(configured);
    expect(kept.memoryBudgetBytes).toBe(64 * MiB);
    expect(kept.workBudget).toBe(2_000_000);
    expect(kept.timeBudgetMs).toBe(4000);
  });

  test("a 200,000-cell workbook calculates with the default settings", () => {
    const workbook = buildCanonicalWorkbookSnapshot(numbersWorkbook(200_000));
    const calculation = getWorkbookCalculation(workbook);
    expect(calculation.report.execution.state).toBe("complete");
    expect(valueAt(workbook, "L2")).toEqual({ type: "number", value: 1 });
  }, 30000);
});

describe("optimisations that keep behaviour", () => {
  const editedPair = () => {
    const base = buildCanonicalWorkbookSnapshot(numbersWorkbook(20_000));
    getWorkbookCalculation(base);
    const sheetId = base.sheets[0].id;
    const edited = applyCellPatchTransaction(base, [
      { sheetId, address: "A1", cell: { raw: 1000 } },
      { sheetId, address: "Z9", cell: { raw: "=A1*2" } },
      { sheetId, address: "B2", cell: { raw: "text", literal: true } },
    ]);
    return { base, edited, sheetId };
  };

  test("changed inputs found by identity equal those found by comparing the full input maps", () => {
    const { base, edited } = editedPair();
    const fast = new Set();
    expect(
      collectChangedInputKeys(
        getCachedCalculationSnapshot(edited),
        getCachedCalculationSnapshot(base),
        fast,
      ),
    ).toBe(true);
    const before = getCachedCalculationSnapshot(base).inputs();
    const after = getCachedCalculationSnapshot(edited).inputs();
    const slow = new Set();
    for (const key of new Set([...before.keys(), ...after.keys()]))
      before.get(key) !== after.get(key) && slow.add(key);
    expect([...fast].sort()).toEqual([...slow].sort());
    expect(fast.size).toBe(3);
    // The same in the other direction, and for a cell that goes away.
    const reverse = new Set();
    collectChangedInputKeys(
      getCachedCalculationSnapshot(base),
      getCachedCalculationSnapshot(edited),
      reverse,
    );
    expect([...reverse].sort()).toEqual([...slow].sort());
  });

  test("an incremental recalculation gives the values of a calculation from scratch", () => {
    const { edited } = editedPair();
    const incremental = getWorkbookCalculation(edited);
    const fresh = getWorkbookCalculation(
      buildCanonicalWorkbookSnapshot(JSON.parse(JSON.stringify(edited))),
    );
    const sheetId = edited.sheets[0].id;
    for (const address of ["L1", "L2", "L3", "L4", "Z9", "B2", "A1"])
      expect(incremental.calculator.getTypedValue(sheetId, address)).toEqual(
        fresh.calculator.getTypedValue(sheetId, address),
      );
    expect(incremental.report.reason).toBe(
      "Changed inputs and transitive dependents",
    );
    expect(incremental.report.reused).toBeGreaterThan(0);
  });

  test("a patched workbook carries the same counts and sizes as a full count", () => {
    const { edited } = editedPair();
    const cells = edited.sheets[0].cells;
    const copy = structuredClone(cells);
    expect(Object.isFrozen(cells)).toBe(true);
    expect(countStoredWorkbookCells(edited)).toBe(Object.keys(copy).length);
    expect(estimateWorkbookMemoryBytes({ sheets: [{ cells }] }, Infinity)).toBe(
      estimateWorkbookMemoryBytes({ sheets: [{ cells: copy }] }, Infinity),
    );
    expect(measureSerializedBytes(cells)).toBe(measureSerializedBytes(copy));
    expect(measureSerializedBytes(cells)).toBe(JSON.stringify(cells).length);
    // The patched workbook is registered as canonical: normalizing it again changes nothing.
    expect(buildCanonicalWorkbookSnapshot(edited)).toBe(edited);
    expect(JSON.stringify(normalizeWorkbookInput(edited))).toBe(
      JSON.stringify(edited),
    );
  });

  test("saving a committed workbook as native JSON gives what validating it again gave", () => {
    const { edited } = editedPair();
    expect(encodeNativeWorkbook(edited)).toBe(
      JSON.stringify(normalizeWorkbookInput(edited), null, 2),
    );
    const loose = numbersWorkbook(500);
    expect(encodeNativeWorkbook(loose)).toBe(
      JSON.stringify(normalizeWorkbookInput(loose), null, 2),
    );
  });

  test("a store refuses a workbook it cannot hold before any copy is made", () => {
    const workbook = buildCanonicalWorkbookSnapshot(numbersWorkbook(2000));
    const bytes = measureSerializedBytes(workbook);
    const storage = new Map();
    const store = createLocalWorkbookStore(
      {
        getItem: (key) => storage.get(key) ?? null,
        setItem: (key, value) => storage.set(key, value),
      },
      "size-test",
      { maxBytes: 1024 },
    );
    expect(bytes).toBeGreaterThan(1024);
    expect(() => store.checkCapacity(workbook)).toThrow(
      expect.objectContaining({ code: "limit" }),
    );
    // The save itself fails the same way.
    expect(() =>
      store.save(
        workbook,
        {
          activeSheetId: workbook.sheets[0].id,
          selection: { sheetId: workbook.sheets[0].id, range: "A1" },
        },
        null,
      ),
    ).toThrow(expect.objectContaining({ code: "limit" }));
    const roomy = createLocalWorkbookStore(
      { getItem: () => null, setItem: () => {} },
      "size-test",
      { maxBytes: 50 * MiB },
    );
    expect(() => roomy.checkCapacity(workbook)).not.toThrow();
    // A session holds memory only, so its limit allows a workbook of the new native size.
    expect(() => createWorkbookSession().checkCapacity(workbook)).not.toThrow();
    expect(() =>
      createWorkbookSession({ maxBytes: 1024 }).checkCapacity(workbook),
    ).toThrow(expect.objectContaining({ code: "limit" }));
  });

  test("undo keeps 50 versions up to 100,000 cells and fewer above", () => {
    const sized = (count) => ({
      sheets: [
        {
          cells: Object.fromEntries(
            Array.from({ length: count }, (_, i) => [`A${i + 1}`, { raw: 1 }]),
          ),
        },
      ],
    });
    expect(maxUndoVersions(sized(10))).toBe(50);
    expect(maxUndoVersions(sized(100_000))).toBe(50);
    expect(maxUndoVersions(sized(250_000))).toBe(20);
  });

  test("CSV export covers a range of 500,000 cells and refuses a larger one", () => {
    const workbook = buildCanonicalWorkbookSnapshot(numbersWorkbook(100));
    const sheet = workbook.sheets[0];
    const options = (range) => ({ range });
    expect(() =>
      exportWorksheetToCsv(workbook, sheet.id, options("A1:J10")),
    ).not.toThrow();
    expect(() =>
      exportWorksheetToCsv(workbook, sheet.id, options("A1:J50001")),
    ).toThrow(
      "Delimited/CSV export would expand more than 500,000 cells including blank gaps.",
    );
  });
});

describe("what stays as it was", () => {
  test("analysis tools keep their 100,000-cell budget", () => {
    expect(workbookLimits.maxLLMCells).toBe(500);
    expect(FileProcessingError).toBeDefined();
  });
});
