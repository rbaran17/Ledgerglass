#!/usr/bin/env node
/**
 * Measures how the workbook model, the file import/export paths and the calculation engine behave
 * at 100k, 250k, 500k and 1M stored cells. Plain Node, no dependencies beyond the repository's own.
 *
 *   node scripts/benchmark-limits.mjs                      # all sizes, one child process per size
 *   node scripts/benchmark-limits.mjs --sizes 100000,250000
 *   node scripts/benchmark-limits.mjs --size 500000        # one size, in this process (JSON line)
 *   node scripts/benchmark-limits.mjs --heap 4096          # --max-old-space-size for the children (MiB)
 *   node scripts/benchmark-limits.mjs --json               # machine-readable rows only
 *   node scripts/benchmark-limits.mjs --calc-max           # give the workbook the largest calculation
 *                                                          # budgets the settings allow (10 s, 128 MiB,
 *                                                          # 10,000,000 work units) instead of the defaults
 *
 * Each size runs in its own child process so that "peak RSS" belongs to that size alone. A stage
 * the application refuses (cell limit, file-size limit) is reported as "refused: <message>"
 * instead of failing the run; a child that runs out of memory is reported as a crash. Times are
 * wall-clock milliseconds on the machine that runs this.
 *
 * The workbook is 20 columns wide: two text columns, seventeen number columns and one formula
 * column of row arithmetic (5% of cells), plus a Summary sheet whose SUM per column covers every
 * data row (18 extra formulas); the total stored cell count equals the stated size exactly.
 *
 * Stages: build (test data only), normalize (normalizeWorkbookInput), canonicalize
 * (buildCanonicalWorkbookSnapshot: the deep-frozen snapshot the editor commits), firstCalc
 * (getWorkbookCalculation on the normalized workbook), editRecalc and editRecalcSecond (one cell
 * edit through applyCellPatchTransaction, then getWorkbookCalculation), stringify (JSON.stringify),
 * nativeEncode (encodeNativeWorkbook), nativeImport (importWorkbookFile with a .json name, as the editor opens native files), xlsxExport
 * (exportWorkbookToXlsx), xlsxImport (importWorkbookFile).
 */
import { spawnSync } from "node:child_process";
import { fileURLToPath } from "node:url";

const COLUMNS = 20;
const args = process.argv.slice(2);
const option = (name, fallback) => {
  const index = args.indexOf(name);
  return index >= 0 ? args[index + 1] : fallback;
};
const asJson = args.includes("--json");
const calcMax = args.includes("--calc-max");
const heapMiB = Number(option("--heap", 0)) || undefined;
const MiB = 1024 * 1024;

const stageNames = [
  "normalize",
  "canonicalize",
  "firstCalc",
  "editRecalc",
  "editRecalcSecond",
  "stringify",
  "nativeEncode",
  "nativeImport",
  "xlsxExport",
  "xlsxImport",
];

function printTable(rows) {
  const text = (entry) =>
    entry === undefined
      ? "-"
      : typeof entry === "string"
        ? entry.length > 70
          ? entry.slice(0, 67) + "..."
          : entry
        : `${Math.round(entry.ms)} ms`;
  const header = rows.map((row) => `${row.size.toLocaleString("en-US")} cells`);
  console.log(["stage", ...header].join(" | "));
  for (const stage of stageNames)
    console.log(
      [
        stage,
        ...rows.map((row) => (row.crashed ? "CRASH" : text(row.stages[stage]))),
      ].join(" | "),
    );
  const line = (label, pick) =>
    console.log(
      [label, ...rows.map((row) => (row.crashed ? "CRASH" : pick(row)))].join(
        " | ",
      ),
    );
  line("peak RSS MiB", (row) => row.peakRssMiB);
  line("max heapUsed MiB", (row) => row.maxHeapMiB);
  line(
    "native JSON / XLSX MiB",
    (row) => `${row.jsonMiB ?? "-"} / ${row.xlsxMiB ?? "-"}`,
  );
  for (const key of ["checkFirst", "checkEdit"])
    line(key, (row) => row.stages[key] ?? "-");
  for (const row of rows)
    if (row.crashed)
      console.log(
        `${row.size}: crashed (${row.signal ?? row.status}) ${row.stderr}`,
      );
}

if (!option("--size")) {
  const sizes = option("--sizes", "100000,250000,500000,1000000")
    .split(",")
    .map(Number);
  const rows = [];
  for (const size of sizes) {
    const nodeArgs = [
      ...(heapMiB ? [`--max-old-space-size=${heapMiB}`] : []),
      "--expose-gc",
      fileURLToPath(import.meta.url),
      "--size",
      String(size),
      ...(calcMax ? ["--calc-max"] : []),
    ];
    const run = spawnSync(process.execPath, nodeArgs, {
      encoding: "utf8",
      maxBuffer: 1 << 28,
    });
    const last = (run.stdout || "").trim().split("\n").pop();
    try {
      rows.push(JSON.parse(last));
    } catch {
      rows.push({
        size,
        crashed: true,
        status: run.status,
        signal: run.signal,
        stderr: (run.stderr || "").split("\n").slice(0, 6).join(" | "),
      });
    }
  }
  if (asJson) console.log(JSON.stringify(rows, null, 2));
  else printTable(rows);
  process.exit(0);
}

// ---- child: one size ------------------------------------------------------------------------
const size = Number(option("--size"));
// The sources import their workers as `file.worker.js?worker-source`, which the build resolves.
// Node needs the same: a resolve/load hook that bundles the worker with esbuild, as the build does.
{
  const { register } = await import("node:module");
  const hooks = `
    import { build } from ${JSON.stringify(import.meta.resolve("esbuild"))};
    export async function load(url, context, nextLoad) {
      if (!url.endsWith("?worker-source")) return nextLoad(url, context);
      const file = new URL(url.slice(0, -"?worker-source".length));
      const result = await build({ entryPoints: [file.pathname], bundle: true, write: false, format: "iife",
        platform: "browser", target: "es2022", minify: true, legalComments: "none",
        define: { "process.env.NODE_ENV": '"production"' }, logLevel: "warning" });
      return { format: "module", shortCircuit: true, source: "export default " + JSON.stringify(result.outputFiles[0].text) };
    }`;
  register(
    "data:text/javascript," + encodeURIComponent(hooks),
    import.meta.url,
  );
}
const model = await import("../src/app/03-workbook-model.js");
const files = await import("../src/sdk/files.js");
const {
  createBlankWorkbook,
  normalizeWorkbookInput,
  buildCanonicalWorkbookSnapshot,
  getWorkbookCalculation,
  applyCellPatchTransaction,
} = model;
const { encodeNativeWorkbook, exportWorkbookToXlsx, importWorkbookFile } =
  files;
const importOptions = {}; // the importer scales its default timeout with the file size

let maxHeap = 0;
const sample = () => {
  maxHeap = Math.max(maxHeap, process.memoryUsage().heapUsed);
};
const sampler = setInterval(sample, 50);
const stages = {};
async function stage(name, work) {
  globalThis.gc?.();
  const started = performance.now();
  try {
    const value = await work();
    stages[name] = { ms: performance.now() - started };
    sample();
    return value;
  } catch (error) {
    stages[name] =
      `refused: ${String(error?.code ?? "")} ${String(error?.message ?? error)}`.trim();
    return undefined;
  }
}

const letters = (index) => String.fromCharCode(65 + index);
function buildWorkbook(totalCells) {
  const cellTarget = totalCells - (COLUMNS - 2); // the Summary sheet's SUM cells count too
  const rows = Math.ceil(cellTarget / COLUMNS);
  const workbook = createBlankWorkbook("Benchmark");
  const sheet = workbook.sheets[0];
  sheet.name = "Ledger";
  const cells = sheet.cells;
  const categories = [
    "Rent",
    "Food",
    "Travel",
    "Payroll",
    "Tax",
    "Supplies",
    "Fees",
    "Misc",
  ];
  let count = 0;
  for (let row = 1; row <= rows && count < cellTarget; row++) {
    for (let col = 0; col < COLUMNS && count < cellTarget; col++, count++) {
      const address = `${letters(col)}${row}`;
      if (row === 1) cells[address] = { raw: `Column ${letters(col)}` };
      else if (col === 0) cells[address] = { raw: `INV-${100000 + row}` };
      else if (col === 1)
        cells[address] = { raw: categories[row % categories.length] };
      else if (col === COLUMNS - 1)
        cells[address] = { raw: `=C${row}*D${row}+E${row}` };
      else
        cells[address] = {
          raw: Math.round(((row * 31 + col * 17) % 100000) * 7) / 100,
        };
    }
  }
  const summary = {
    id: "summary",
    name: "Summary",
    rowCount: 1048576,
    colCount: 16384,
    cells: {},
  };
  for (let col = 2; col < COLUMNS; col++)
    summary.cells[`${letters(col)}1`] = {
      raw: `=SUM(Ledger!${letters(col)}2:${letters(col)}${rows})`,
    };
  workbook.sheets.push(summary);
  if (calcMax)
    workbook.calculation = {
      mode: "automatic",
      iterative: false,
      maxIterations: 100,
      maxChange: 0.001,
      timeBudgetMs: 10000,
      memoryBudgetMiB: 128,
      workBudget: 1e7,
    };
  return workbook;
}

let workbook = buildWorkbook(size);
const normalized = await stage("normalize", () =>
  normalizeWorkbookInput(workbook),
);
if (!normalized) {
  // The application refuses a workbook over its cell limit; nothing after this stage can run.
  console.log(
    JSON.stringify({
      size,
      stages,
      peakRssMiB: Math.round(process.resourceUsage().maxRSS / 1024),
      maxHeapMiB: 0,
    }),
  );
  process.exit(0);
}
workbook = normalized;
// What the editor does with a workbook it commits: a deep-frozen canonical snapshot.
const canonical = await stage("canonicalize", () =>
  buildCanonicalWorkbookSnapshot(workbook),
);
workbook = canonical ?? workbook;
const first = await stage("firstCalc", () => getWorkbookCalculation(workbook));
const rowsInLedger = Math.ceil((size - (COLUMNS - 2)) / COLUMNS);
const show = (value) =>
  value?.type === "number"
    ? String(value.value)
    : String(value?.value ?? value?.type);
function check(calculation, label) {
  // A calculation that stopped on a budget leaves "#LIMIT!"/"#TIMEOUT!" in its cells; say so.
  const sheetId = workbook.sheets[0].id;
  const lastFormulaAddress = `T${rowsInLedger - 1}`;
  return `${label}: state=${calculation.report.execution.state}${calculation.report.resources?.reason ? " (" + calculation.report.resources.reason + ")" : ""} T2=${show(calculation.calculator.getTypedValue(sheetId, "T2"))} ${lastFormulaAddress}=${show(calculation.calculator.getTypedValue(sheetId, lastFormulaAddress))} Summary!C1=${show(calculation.calculator.getTypedValue("summary", "C1"))}`;
}
if (first) {
  stages.checkFirst = check(first, "first");
  const sheetId = workbook.sheets[0].id;
  let edited;
  const editedCalc = await stage("editRecalc", () => {
    edited = applyCellPatchTransaction(workbook, [
      { sheetId, address: "C2", cell: { raw: 12345.67 } },
    ]);
    return getWorkbookCalculation(edited);
  });
  if (editedCalc) stages.checkEdit = check(editedCalc, "edit");
  await stage("editRecalcSecond", () => {
    const again = applyCellPatchTransaction(edited, [
      { sheetId, address: "D3", cell: { raw: 98.76 } },
    ]);
    return getWorkbookCalculation(again);
  });
}
const json = await stage("stringify", () => JSON.stringify(workbook));
const native = await stage("nativeEncode", () =>
  encodeNativeWorkbook(workbook),
);
if (native)
  await stage("nativeImport", () =>
    importWorkbookFile(
      new File([native], "bench.json", { type: "application/json" }),
      importOptions,
    ),
  );
const xlsx = await stage("xlsxExport", async () => {
  const result = await exportWorkbookToXlsx(workbook);
  return new Uint8Array(await result.blob.arrayBuffer());
});
if (xlsx)
  await stage("xlsxImport", () =>
    importWorkbookFile(
      new File([xlsx], "bench.xlsx", {
        type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      }),
      importOptions,
    ),
  );
clearInterval(sampler);
console.log(
  JSON.stringify({
    size,
    stages,
    peakRssMiB: Math.round(process.resourceUsage().maxRSS / 1024),
    maxHeapMiB: Math.round(maxHeap / MiB),
    jsonMiB: native ? +(native.length / MiB).toFixed(1) : undefined,
    xlsxMiB: xlsx ? +(xlsx.length / MiB).toFixed(1) : undefined,
  }),
);
process.exit(0);
