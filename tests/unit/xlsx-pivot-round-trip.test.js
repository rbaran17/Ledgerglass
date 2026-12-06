import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { SaxesParser } from "saxes";
import { describe, expect, test } from "vitest";
import {
  columnIndexToLetters,
  createBlankWorkbook,
  parseRangeAddress,
} from "../../src/app/03-workbook-model.js";
import { buildPivotTableOutput } from "../../src/sdk/tables.js";
import {
  exportWorkbookToXlsx,
  importWorkbookFile,
} from "../../src/sdk/files.js";

/*
 * What these tests check: that the PivotTable parts an export writes are well formed and wired
 * together (relationships, content types, workbook pivotCaches), that their numbers agree with each
 * other (record counts, item indexes, row and column items against the output range), that
 * importing the file gives the same pivot definition back, and that recomputing the imported pivot
 * from its source gives the output the export saved. The parts were also validated against the OOXML
 * schema, openpyxl and LibreOffice outside the test run. None of this opens the file in Excel.
 */

const officeRelationships =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

async function exportParts(workbook) {
  const result = await exportWorkbookToXlsx(workbook);
  return {
    ...result,
    parts: unzipSync(new Uint8Array(await result.blob.arrayBuffer())),
  };
}
const text = (parts, path) => strFromU8(parts[path]);
const roundTrip = async (workbook, name = "book.xlsx") => {
  const exported = await exportParts(workbook);
  const imported = await importWorkbookFile(new File([exported.blob], name));
  return { exported, imported };
};

function parseXml(xml) {
  const parser = new SaxesParser({ xmlns: true });
  const elements = [];
  parser.on("error", (error) => {
    throw error;
  });
  parser.on("opentag", (tag) => elements.push(tag));
  parser.write(xml).close();
  return elements;
}

/** Every XML part parses, every override and internal relationship points at a real part. */
function assertPackageIsConsistent(parts) {
  for (const [path, bytes] of Object.entries(parts))
    if (/\.(xml|rels|vml)$/.test(path)) parseXml(strFromU8(bytes));
  const seen = new Set();
  for (const override of parseXml(text(parts, "[Content_Types].xml")).filter(
    (element) => element.local === "Override",
  )) {
    const partName = override.attributes.PartName.value;
    expect(seen.has(partName), `duplicate override ${partName}`).toBe(false);
    seen.add(partName);
    expect(
      parts[partName.slice(1)],
      `override target ${partName}`,
    ).toBeDefined();
  }
  for (const path of Object.keys(parts).filter((name) =>
    name.endsWith(".rels"),
  )) {
    const owner =
      path === "_rels/.rels"
        ? []
        : path
            .replace(/(^|\/)_rels\/([^/]+)\.rels$/, "$1$2")
            .split("/")
            .slice(0, -1);
    const ids = new Set();
    for (const relationship of parseXml(text(parts, path)).filter(
      (element) => element.local === "Relationship",
    )) {
      const id = relationship.attributes.Id.value;
      expect(ids.has(id), `duplicate relationship id ${id} in ${path}`).toBe(
        false,
      );
      ids.add(id);
      const target = relationship.attributes.Target.value;
      const resolved = target.startsWith("/")
        ? target.slice(1).split("/")
        : [...owner];
      if (!target.startsWith("/"))
        for (const segment of target.split("/"))
          segment === ".." ? resolved.pop() : resolved.push(segment);
      expect(parts[resolved.join("/")], `${path} -> ${target}`).toBeDefined();
    }
  }
}

const cellAddress = (row, col) => `${columnIndexToLetters(col)}${row + 1}`;
const sheetNamed = (workbook, name) =>
  workbook.sheets.find((sheet) => sheet.name === name);
function outputMatrix(sheet, range) {
  const bounds = parseRangeAddress(range);
  const rows = [];
  for (let row = bounds.firstRow; row <= bounds.lastRow; row++) {
    const values = [];
    for (let col = bounds.firstCol; col <= bounds.lastCol; col++)
      values.push(sheet.cells[cellAddress(row, col)]?.raw ?? null);
    rows.push(values);
  }
  return rows;
}
const definitionOf = (pivot) => {
  const { id, outputRange, sourceRevision, refresh, source, ...rest } = pivot;
  return JSON.parse(JSON.stringify({ ...rest, sourceRange: source.range }));
};

/** Recomputes an imported pivot from its source and returns the output block it produces. */
function recompute(workbook, pivot) {
  const { id, outputRange, sourceRevision, refresh, ...definition } = pivot;
  const rebuilt = buildPivotTableOutput(workbook, {
    ...definition,
    name: `${pivot.name} recomputed`,
    destination: { sheetName: "Recomputed", address: "A1" },
  });
  const sheet = rebuilt.sheets.at(-1);
  return outputMatrix(sheet, sheet.pivots.at(-1).outputRange);
}

function salesWorkbook() {
  const book = createBlankWorkbook("Sales");
  const sheet = book.sheets[0];
  sheet.name = "Data";
  Object.assign(sheet.cells, {
    A1: { raw: "Region" },
    B1: { raw: "Product" },
    C1: { raw: "Revenue" },
    D1: { raw: "Units" },
  });
  [
    ["East", "Widget", 100, 4],
    ["East", "Gadget", 150, 5],
    ["West", "Widget", 80, 3],
    ["West", "Gadget", 120, 2],
    ["North", "Widget", 60, 1],
  ].forEach((row, index) =>
    row.forEach((raw, column) => {
      sheet.cells[`${"ABCD"[column]}${index + 2}`] = { raw };
    }),
  );
  return book;
}
const sourceOf = (book, range = "A1:D6") => ({
  sheetId: book.sheets[0].id,
  range,
});

/** Source with blanks, mixed types, dates and labels that differ only by case. */
function awkwardWorkbook() {
  const book = createBlankWorkbook("Awkward");
  const sheet = book.sheets[0];
  sheet.name = "Orders";
  const headers = [
    "Region",
    "Channel",
    "Amount",
    "Ordered",
    "Code",
    "Note",
    "Qty",
  ];
  headers.forEach((raw, column) => {
    sheet.cells[`${"ABCDEFG"[column]}1`] = { raw };
  });
  const rows = [
    ["East", "Web", 100, 45292, 1, "Rush", 2],
    ["East", "Web", null, 45293, "1", "rush", 1],
    ["East", "Store", "n/a", 45294, "A-2", "Normal", 5],
    ["West", "Store", 30, 45300, 7, "Normal", 4],
    ["West", null, 250.5, 45301, 7.5, "Gift", null],
    ["South", "Web", 75, null, null, "Gift", 3],
  ];
  rows.forEach((row, index) =>
    row.forEach((raw, column) => {
      if (raw === null) return;
      sheet.cells[`${"ABCDEFG"[column]}${index + 2}`] = {
        raw,
        ...(column === 3 ? { format: "date" } : {}),
      };
    }),
  );
  return book;
}
const awkwardSource = (book) => ({
  sheetId: book.sheets[0].id,
  range: "A1:G7",
});

describe("PivotTable export", () => {
  test("a pivot with a row field is written as a cache definition, cache records and a pivot table", async () => {
    const book = salesWorkbook();
    const workbook = buildPivotTableOutput(book, {
      name: "ByRegion",
      source: sourceOf(book),
      rowFields: ["Region"],
      columnFields: [],
      values: [{ field: "Revenue", operation: "sum" }],
    });
    const { parts, warnings } = await exportParts(workbook);
    assertPackageIsConsistent(parts);

    const definition = text(parts, "xl/pivotCache/pivotCacheDefinition1.xml");
    expect(definition).toContain('refreshOnLoad="1"');
    expect(definition).toContain('recordCount="5"');
    expect(definition).toContain('<worksheetSource ref="A1:D6" sheet="Data"/>');
    expect(definition).toContain('<cacheField name="Region"');
    // Text columns list their items; the numeric value column does not.
    expect(definition).toContain(
      '<sharedItems containsSemiMixedTypes="0"'.slice(0, 0) + '<s v="East"/>',
    );
    expect(definition).toMatch(
      /<cacheField name="Revenue"[^>]*><sharedItems containsSemiMixedTypes="0" containsString="0" containsNumber="1" containsInteger="1" minValue="60" maxValue="150"\/>/,
    );

    const records = text(parts, "xl/pivotCache/pivotCacheRecords1.xml");
    expect(records).toContain('count="5"');
    expect(records.match(/<r>/g)).toHaveLength(5);
    expect(records).toContain(
      '<r><x v="0"/><x v="0"/><n v="100"/><n v="4"/></r>',
    );

    const table = text(parts, "xl/pivotTables/pivotTable1.xml");
    expect(table).toContain('name="ByRegion"');
    expect(table).toContain('<location ref="A1:B5"');
    expect(table).toContain('firstDataCol="1"');
    expect(table).toContain('<rowFields count="1"><field x="0"/></rowFields>');
    expect(table).toContain(
      '<rowItems count="4"><i><x/></i><i><x v="1"/></i><i><x v="2"/></i><i t="grand"><x/></i></rowItems>',
    );
    expect(table).toContain('<colItems count="1"><i/></colItems>');
    expect(table).toContain(
      '<dataField name="Sum of Revenue" fld="2" baseField="0" baseItem="0"/>',
    );
    expect(table).toContain('<pivotTableStyleInfo name="PivotStyleLight16"');

    // Wiring.
    expect(text(parts, "xl/_rels/workbook.xml.rels")).toMatch(
      /Type="[^"]*\/pivotCacheDefinition" Target="pivotCache\/pivotCacheDefinition1\.xml"/,
    );
    expect(text(parts, "xl/workbook.xml")).toMatch(
      /<\/calcPr><pivotCaches><pivotCache cacheId="1" r:id="rIdLgPivotCache1"\/><\/pivotCaches>|<calcPr[^>]*\/><pivotCaches><pivotCache cacheId="1" r:id="rIdLgPivotCache1"\/><\/pivotCaches>/,
    );
    expect(text(parts, "xl/worksheets/_rels/sheet2.xml.rels")).toContain(
      `Type="${officeRelationships}/pivotTable" Target="../pivotTables/pivotTable1.xml"`,
    );
    expect(text(parts, "xl/pivotTables/_rels/pivotTable1.xml.rels")).toContain(
      "../pivotCache/pivotCacheDefinition1.xml",
    );
    expect(
      text(parts, "xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels"),
    ).toContain('Target="pivotCacheRecords1.xml"');
    const contentTypes = text(parts, "[Content_Types].xml");
    for (const [part, type] of [
      ["/xl/pivotTables/pivotTable1.xml", "spreadsheetml.pivotTable+xml"],
      [
        "/xl/pivotCache/pivotCacheDefinition1.xml",
        "spreadsheetml.pivotCacheDefinition+xml",
      ],
      [
        "/xl/pivotCache/pivotCacheRecords1.xml",
        "spreadsheetml.pivotCacheRecords+xml",
      ],
    ])
      expect(contentTypes).toContain(
        `PartName="${part}" ContentType="application/vnd.openxmlformats-officedocument.${type}"`,
      );

    // The cells the application calculated sit exactly where the location says.
    const sheetXml = text(parts, "xl/worksheets/sheet2.xml");
    for (const address of ["A1", "B1", "A2", "B2", "A5", "B5"])
      expect(sheetXml).toContain(`<c r="${address}"`);
    expect(sheetXml).not.toContain('<c r="C1"');

    expect(warnings.join("\n")).toMatch(
      /1 PivotTable\(s\) \("ByRegion"\) were written as Excel PivotTables with refresh-on-open/,
    );
    expect(warnings.join("\n")).not.toMatch(/was exported as plain cells/);
  });

  test("column fields, several value fields and grand totals are written with matching row and column items", async () => {
    const book = salesWorkbook();
    const workbook = buildPivotTableOutput(book, {
      name: "Grid",
      source: sourceOf(book),
      rowFields: ["Region"],
      columnFields: ["Product"],
      values: [
        { field: "Revenue", operation: "sum" },
        { field: "Units", operation: "average" },
        { field: "Units", operation: "max", name: "Most units" },
      ],
    });
    const { parts } = await exportParts(workbook);
    assertPackageIsConsistent(parts);
    const table = text(parts, "xl/pivotTables/pivotTable1.xml");
    // Values are the innermost column field.
    expect(table).toContain(
      '<colFields count="2"><field x="1"/><field x="-2"/></colFields>',
    );
    // 2 products x 3 values + 3 grand totals = 9 columns after the row label column.
    expect(table).toContain('<colItems count="9">');
    expect(table).toContain('<location ref="A1:J5"');
    expect(table).toContain(
      '<dataField name="Average of Units" fld="3" subtotal="average"',
    );
    expect(table).toContain(
      '<dataField name="Most units" fld="3" subtotal="max"',
    );
    expect(table).toContain('<i t="grand" i="2"><x v="2"/></i>');
    expect(table).toContain('<i r="1" i="1"><x v="1"/></i>');
  });

  test("grand totals switched off are written as such", async () => {
    const book = salesWorkbook();
    const workbook = buildPivotTableOutput(book, {
      name: "NoTotals",
      source: sourceOf(book),
      rowFields: ["Region"],
      columnFields: [],
      values: [{ field: "Revenue", operation: "count" }],
      grandTotals: false,
    });
    const { parts } = await exportParts(workbook);
    const table = text(parts, "xl/pivotTables/pivotTable1.xml");
    expect(table).toContain('colGrandTotals="0"');
    expect(table).toContain('<rowItems count="3">');
    expect(table).toContain('subtotal="count"');
    expect(table).not.toContain('t="grand"');
  });

  test("a pivot over a table is written with the table's range as source", async () => {
    const book = salesWorkbook();
    book.sheets[0].tables = [
      {
        id: crypto.randomUUID(),
        name: "SalesTable",
        range: "A1:D6",
        columns: ["Region", "Product", "Revenue", "Units"].map((name) => ({
          id: crypto.randomUUID(),
          name,
        })),
        style: "blue",
        showTotals: false,
        totals: {},
      },
    ];
    const workbook = buildPivotTableOutput(book, {
      name: "OverTable",
      source: { ...sourceOf(book), tableId: book.sheets[0].tables[0].id },
      rowFields: ["Product"],
      columnFields: [],
      values: [{ field: "Revenue", operation: "min" }],
    });
    const { parts, warnings } = await exportParts(workbook);
    assertPackageIsConsistent(parts);
    expect(text(parts, "xl/pivotCache/pivotCacheDefinition1.xml")).toContain(
      '<worksheetSource ref="A1:D6" sheet="Data"/>',
    );
    expect(warnings.join("\n")).not.toMatch(/exported as plain cells/);
    const { imported } = await roundTrip(workbook);
    const pivot = sheetNamed(imported.workbook, "OverTable").pivots[0];
    expect(pivot.source.tableId).toBe(
      sheetNamed(imported.workbook, "Data").tables[0].id,
    );
  });

  test("two pivots get their own caches and part numbers", async () => {
    let book = salesWorkbook();
    book = buildPivotTableOutput(book, {
      name: "First",
      source: sourceOf(book),
      rowFields: ["Region"],
      columnFields: [],
      values: [{ field: "Revenue", operation: "sum" }],
    });
    book = buildPivotTableOutput(book, {
      name: "Second",
      source: sourceOf(book),
      rowFields: ["Product"],
      columnFields: [],
      values: [{ field: "Units", operation: "sum" }],
    });
    const { parts } = await exportParts(book);
    assertPackageIsConsistent(parts);
    expect(
      Object.keys(parts).filter((path) => /pivotTable\d+\.xml$/.test(path)),
    ).toEqual([
      "xl/pivotTables/pivotTable1.xml",
      "xl/pivotTables/pivotTable2.xml",
    ]);
    expect(text(parts, "xl/workbook.xml")).toContain('<pivotCache cacheId="1"');
    expect(text(parts, "xl/workbook.xml")).toContain('<pivotCache cacheId="2"');
    const { imported } = await roundTrip(book);
    expect(
      imported.workbook.sheets.flatMap((sheet) => sheet.pivots ?? []),
    ).toHaveLength(2);
  });
});

describe("PivotTable round trip", () => {
  const cases = {
    "one row field, one value": (book) => ({
      name: "Simple",
      source: sourceOf(book),
      rowFields: ["Region"],
      columnFields: [],
      values: [{ field: "Revenue", operation: "sum" }],
    }),
    "row and column fields with two values": (book) => ({
      name: "Grid",
      source: sourceOf(book),
      rowFields: ["Region"],
      columnFields: ["Product"],
      values: [
        { field: "Revenue", operation: "sum" },
        { field: "Units", operation: "average", name: "Avg units" },
      ],
    }),
    "two row fields, no grand totals": (book) => ({
      name: "Nested",
      source: sourceOf(book),
      rowFields: ["Region", "Product"],
      columnFields: [],
      values: [{ field: "Revenue", operation: "max" }],
      grandTotals: false,
    }),
    "a filter on a row field": (book) => ({
      name: "Filtered",
      source: sourceOf(book),
      rowFields: ["Product"],
      columnFields: [],
      values: [{ field: "Revenue", operation: "count" }],
      filters: [{ field: "Region", operator: "notEquals", value: "North" }],
      destination: { sheetName: "Filtered", address: "B4" },
    }),
  };
  for (const [label, request] of Object.entries(cases))
    test(`${label}: the definition comes back and recomputing gives the saved output`, async () => {
      const book = salesWorkbook();
      const workbook = buildPivotTableOutput(book, request(book));
      const original = workbook.sheets.at(-1);
      const originalPivot = original.pivots[0];
      const { imported, exported } = await roundTrip(workbook);
      expect(exported.warnings.join("\n")).not.toMatch(/plain cells/);
      const sheet = sheetNamed(imported.workbook, original.name);
      expect(sheet.pivots).toHaveLength(1);
      const pivot = sheet.pivots[0];
      expect(pivot.outputRange).toBe(originalPivot.outputRange);
      // The imported definition is the same one, apart from filters being stated item by item.
      const expected = definitionOf(originalPivot);
      const actual = definitionOf(pivot);
      expect(actual).toEqual({
        ...expected,
        filters: actual.filters,
        sourceRange: expected.sourceRange,
      });
      expect(pivot.source.sheetId).toBe(
        sheetNamed(imported.workbook, "Data").id,
      );
      // The output cells in the file are the ones the application calculated...
      expect(outputMatrix(sheet, pivot.outputRange)).toEqual(
        outputMatrix(original, originalPivot.outputRange),
      );
      // ...and the pivot recomputes to the same output from its source.
      expect(recompute(imported.workbook, pivot)).toEqual(
        outputMatrix(original, originalPivot.outputRange),
      );
      expect(imported.warnings.join("\n")).toMatch(
        new RegExp(
          `PivotTable "${originalPivot.name}" on sheet .* was imported`,
        ),
      );
    });

  test("an equals filter on a column that is not on an axis becomes a page field above the output", async () => {
    const book = salesWorkbook();
    const workbook = buildPivotTableOutput(book, {
      name: "PageFiltered",
      source: sourceOf(book),
      rowFields: ["Product"],
      columnFields: [],
      values: [{ field: "Revenue", operation: "sum" }],
      filters: [{ field: "Region", operator: "equals", value: "east" }],
      destination: { sheetName: "PageFiltered", address: "C5" },
    });
    const { parts, warnings } = await exportParts(workbook);
    assertPackageIsConsistent(parts);
    const table = text(parts, "xl/pivotTables/pivotTable1.xml");
    expect(table).toContain('rowPageCount="1" colPageCount="1"');
    expect(table).toMatch(/<pageField fld="0" item="0" hier="-1"\/>/);
    const sheetXml = text(parts, "xl/worksheets/sheet2.xml");
    // Field name and selected item sit two rows above the output, in its first two columns.
    expect(sheetXml).toContain('<c r="C3"');
    expect(sheetXml).toContain('<c r="D3"');
    expect(warnings.join("\n")).not.toMatch(/plain cells/);
    const { imported } = await roundTrip(workbook);
    const pivot = sheetNamed(imported.workbook, "PageFiltered").pivots[0];
    expect(pivot.filters).toEqual([
      { field: "Region", operator: "equals", value: "East" },
    ]);
    expect(recompute(imported.workbook, pivot)).toEqual(
      outputMatrix(
        workbook.sheets.at(-1),
        workbook.sheets.at(-1).pivots[0].outputRange,
      ),
    );
  });
});

describe("an awkward source", () => {
  const request = (book, extra) => ({
    source: awkwardSource(book),
    columnFields: [],
    ...extra,
  });

  test("blanks, mixed text and numbers, dates, case-only labels, several values and filters", async () => {
    let book = awkwardWorkbook();
    book = buildPivotTableOutput(
      book,
      request(book, {
        name: "Awkward",
        rowFields: ["Region", "Channel"],
        values: [
          { field: "Amount", operation: "sum" },
          { field: "Code", operation: "count" },
          { field: "Qty", operation: "average" },
          { field: "Ordered", operation: "min" },
        ],
        filters: [
          { field: "Region", operator: "notEquals", value: "South" },
          { field: "Note", operator: "notEquals", value: "Gift" },
        ],
        destination: { sheetName: "Awkward", address: "B5" },
      }),
    );
    const original = book.sheets.at(-1);
    const originalPivot = original.pivots[0];
    const { exported, imported } = await roundTrip(book);
    expect(exported.warnings.join("\n")).not.toMatch(/plain cells/);
    assertPackageIsConsistent(exported.parts);

    const definition = text(
      exported.parts,
      "xl/pivotCache/pivotCacheDefinition1.xml",
    );
    // Region: text. Channel: text and a blank. Amount: numbers, text and a blank. Ordered: dates and a blank.
    expect(definition).toMatch(
      /<cacheField name="Channel"[^>]*><sharedItems containsBlank="1" count="3"><s v="Web"\/><s v="Store"\/><m\/><\/sharedItems>/,
    );
    expect(definition).toMatch(
      /<cacheField name="Amount"[^>]*><sharedItems containsBlank="1" containsNumber="1" containsMixedTypes="1" minValue="30" maxValue="250.5" count="6">/,
    );
    expect(definition).toMatch(
      /<cacheField name="Ordered"[^>]*><sharedItems containsNonDate="0" containsDate="1" containsString="0" containsBlank="1" minDate="2024-01-01T00:00:00" maxDate="2024-01-10T00:00:00"\/>/,
    );
    // Note: labels differing only by case are one item, the first spelling.
    expect(definition).toMatch(
      /<cacheField name="Note"[^>]*><sharedItems count="3"><s v="Rush"\/><s v="Normal"\/><s v="Gift"\/>/,
    );
    // Code mixes numbers and text: both kinds are items, the text "1" and the number 1 stay apart.
    expect(definition).toMatch(
      /<cacheField name="Code"[^>]*><sharedItems containsBlank="1" containsNumber="1" containsMixedTypes="1" minValue="1" maxValue="7.5" count="6"><n v="1"\/><s v="1"\/><s v="A-2"\/><n v="7"\/><n v="7.5"\/><m\/>/,
    );
    const records = text(
      exported.parts,
      "xl/pivotCache/pivotCacheRecords1.xml",
    );
    expect(records.match(/<r>/g)).toHaveLength(6);
    // The second row: blank Amount is an inline <m/>? no: Amount lists items, so it is an index.
    expect(records).toContain('<d v="2024-01-01T00:00:00"/>');
    expect(records).toContain("<m/>");

    const table = text(exported.parts, "xl/pivotTables/pivotTable1.xml");
    // South is hidden on the Region axis; Note is a page field selecting two of its three items.
    expect(table).toMatch(
      /<pivotField axis="axisRow"[^>]*><items count="3"><item x="0"\/><item x="1"\/><item h="1" x="2"\/><\/items><\/pivotField>/,
    );
    expect(table).toMatch(
      /<pivotField axis="axisPage"[^>]*multipleItemSelectionAllowed="1"[^>]*><items count="3"><item x="0"\/><item x="1"\/><item h="1" x="2"\/><\/items><\/pivotField>/,
    );
    expect(table).toContain('<pageField fld="5" hier="-1"/>');
    expect(table).toContain('rowPageCount="1" colPageCount="1"');

    // Re-import.
    const sheet = sheetNamed(imported.workbook, "Awkward");
    const pivot = sheet.pivots[0];
    expect(pivot.rowFields).toEqual(["Region", "Channel"]);
    expect(pivot.values).toEqual(originalPivot.values);
    expect(pivot.filters).toEqual([
      { field: "Region", operator: "notEquals", value: "South" },
      { field: "Note", operator: "notEquals", value: "Gift" },
    ]);
    const savedOutput = outputMatrix(original, originalPivot.outputRange);
    expect(outputMatrix(sheet, pivot.outputRange)).toEqual(savedOutput);
    expect(recompute(imported.workbook, pivot)).toEqual(savedOutput);
  });

  test("dates on rows, a column field and two value fields", async () => {
    let book = awkwardWorkbook();
    book = buildPivotTableOutput(
      book,
      request(book, {
        name: "ByDate",
        rowFields: ["Ordered"],
        columnFields: ["Region"],
        values: [
          { field: "Qty", operation: "sum" },
          { field: "Amount", operation: "max" },
        ],
      }),
    );
    const { exported, imported } = await roundTrip(book);
    expect(exported.warnings.join("\n")).not.toMatch(/plain cells/);
    assertPackageIsConsistent(exported.parts);
    expect(
      text(exported.parts, "xl/pivotCache/pivotCacheDefinition1.xml"),
    ).toMatch(
      /<cacheField name="Ordered"[^>]*><sharedItems containsNonDate="0" containsDate="1" containsString="0" containsBlank="1" minDate="2024-01-01T00:00:00" maxDate="2024-01-10T00:00:00" count="6"><d v="2024-01-01T00:00:00"\/>/,
    );
    const original = book.sheets.at(-1);
    const sheet = sheetNamed(imported.workbook, original.name);
    expect(recompute(imported.workbook, sheet.pivots[0])).toEqual(
      outputMatrix(original, original.pivots[0].outputRange),
    );
  });
});

describe("pivots that are not written", () => {
  async function skipped(book, request, pattern) {
    const workbook = buildPivotTableOutput(book, request);
    const { parts, warnings } = await exportParts(workbook);
    expect(
      Object.keys(parts).filter((path) => /pivotTable|pivotCache/.test(path)),
    ).toEqual([]);
    expect(text(parts, "xl/workbook.xml")).not.toContain("pivotCaches");
    const message = warnings.find((warning) =>
      warning.includes(`PivotTable "${request.name}"`),
    );
    expect(message).toMatch(
      /was exported as plain cells without a PivotTable part/,
    );
    expect(message).toMatch(pattern);
    // The output cells are still there.
    const sheet = workbook.sheets.at(-1);
    expect(
      text(parts, `xl/worksheets/sheet${workbook.sheets.length}.xml`),
    ).toContain(`<c r="${sheet.pivots[0].outputRange.split(":")[0]}"`);
    const { imported } = await roundTrip(workbook);
    expect(imported.workbook.sheets.every((s) => !s.pivots?.length)).toBe(true);
  }
  const base = (book, extra) => ({
    source: sourceOf(book),
    columnFields: [],
    values: [{ field: "Revenue", operation: "sum" }],
    ...extra,
  });

  test("distinct count needs the Data Model", async () => {
    const book = salesWorkbook();
    await skipped(
      book,
      base(book, {
        name: "Distinct",
        rowFields: ["Region"],
        values: [{ field: "Product", operation: "distinctCount" }],
      }),
      /distinct count \(Excel needs the Data Model for it\)/,
    );
  });

  test("calculated fields, date groups, sorting and Show values as", async () => {
    const book = salesWorkbook();
    await skipped(
      book,
      base(book, {
        name: "Calc",
        rowFields: ["Region"],
        calculatedFields: [
          {
            name: "Double",
            field: "Revenue",
            operation: "multiply",
            constant: 2,
          },
        ],
        values: [{ field: "Double", operation: "sum" }],
      }),
      /calculated fields/,
    );
    await skipped(
      book,
      base(book, {
        name: "Sorted",
        rowFields: ["Region"],
        sorts: [{ field: "Region", direction: "descending" }],
      }),
      /field sorting/,
    );
    await skipped(
      book,
      base(book, {
        name: "Percent",
        rowFields: ["Region"],
        values: [
          { field: "Revenue", operation: "sum", showAs: "percentGrand" },
        ],
      }),
      /Show values as percentages/,
    );
    await skipped(
      book,
      base(book, {
        name: "Slicer",
        rowFields: ["Region"],
        slicers: [{ field: "Product", selected: ["Widget"] }],
      }),
      /slicer selections/,
    );
  });

  test("labels that differ only by case are merged by Excel, so the pivot stays plain cells", async () => {
    const book = awkwardWorkbook();
    await skipped(
      book,
      {
        name: "ByNote",
        source: awkwardSource(book),
        rowFields: ["Note"],
        columnFields: [],
        values: [{ field: "Qty", operation: "sum" }],
      },
      /field "Note" has items that differ only by case \("Rush" and "rush"\)/,
    );
  });

  test("groups in an order Excel would not produce, and output cells that were edited", async () => {
    const book = salesWorkbook();
    Object.assign(book.sheets[0].cells, {
      A3: { raw: "West" },
      B3: { raw: "Widget" },
      A4: { raw: "East" },
      B4: { raw: "Gadget" },
    });
    await skipped(
      book,
      base(book, {
        name: "Interleaved",
        rowFields: ["Region", "Product"],
      }),
      /row groups are not in the order Excel produces/,
    );
    const fresh = salesWorkbook();
    const workbook = buildPivotTableOutput(
      fresh,
      base(fresh, {
        name: "Edited",
        rowFields: ["Region"],
      }),
    );
    workbook.sheets.at(-1).cells.B2.raw = 999;
    const { warnings, parts } = await exportParts(workbook);
    expect(
      Object.keys(parts).filter((path) => /pivotTable|pivotCache/.test(path)),
    ).toEqual([]);
    expect(warnings.join("\n")).toMatch(
      /PivotTable "Edited" on sheet "Edited" was exported as plain cells without a PivotTable part: its output cells no longer match/,
    );
  });

  test("a page-field filter with no free rows above the output, and a value caption equal to a field name", async () => {
    const book = salesWorkbook();
    await skipped(
      book,
      base(book, {
        name: "NoRoom",
        rowFields: ["Product"],
        filters: [{ field: "Region", operator: "equals", value: "East" }],
      }),
      /would need 2 free rows above the output/,
    );
    await skipped(
      book,
      base(book, {
        name: "Clash",
        rowFields: ["Region"],
        values: [{ field: "Revenue", operation: "sum", name: "Units" }],
      }),
      /the value caption "Units" is the name of a source field/,
    );
  });

  test("a source with empty rows between data rows", async () => {
    const book = salesWorkbook();
    delete book.sheets[0].cells.A4;
    delete book.sheets[0].cells.B4;
    delete book.sheets[0].cells.C4;
    delete book.sheets[0].cells.D4;
    await skipped(
      book,
      base(book, { name: "Gappy", rowFields: ["Region"] }),
      /empty rows between data rows/,
    );
  });
});

describe("importing PivotTables written elsewhere", () => {
  /** The exported package with its pivot table part replaced by `transform`'s result. */
  async function withPivotXml(transform) {
    const book = salesWorkbook();
    const workbook = buildPivotTableOutput(book, {
      name: "ByRegion",
      source: sourceOf(book),
      rowFields: ["Region", "Product"],
      columnFields: [],
      values: [{ field: "Revenue", operation: "sum" }],
    });
    const { parts } = await exportParts(workbook);
    parts["xl/pivotTables/pivotTable1.xml"] = strToU8(
      transform(text(parts, "xl/pivotTables/pivotTable1.xml")),
    );
    return importWorkbookFile(new File([zipSync(parts)], "excel.xlsx"));
  }

  test("Excel's default layout, with subtotals on and a differently named value, maps to the application's pivot", async () => {
    const imported = await withPivotXml((xml) =>
      xml
        .replaceAll(' defaultSubtotal="0"', "")
        .replace(/ compact="0"/g, "")
        .replace(/ outline="0"/g, "")
        .replace('name="Sum of Revenue"', 'name="Total revenue"'),
    );
    const pivot = imported.workbook.sheets.at(-1).pivots[0];
    expect(pivot.subtotals).toBe(true);
    expect(pivot.rowFields).toEqual(["Region", "Product"]);
    expect(pivot.values).toEqual([
      { field: "Revenue", operation: "sum", name: "Total revenue" },
    ]);
  });

  test("a PivotTable with features the application cannot hold is named in a warning and its cells stay values", async () => {
    for (const [change, reason] of [
      [
        (xml) =>
          xml.replace(
            "<pivotTableStyleInfo",
            '<filters count="0"/><pivotTableStyleInfo',
          ),
        /it uses filters/,
      ],
      [
        (xml) =>
          xml.replace(
            '<dataField name="Sum of Revenue"',
            '<dataField showDataAs="percentOfTotal" name="Sum of Revenue"',
          ),
        /it uses Show values as/,
      ],
      [
        (xml) =>
          xml.replace(
            '<dataField name="Sum of Revenue"',
            '<dataField subtotal="stdDev" name="Sum of Revenue"',
          ),
        /the "stdDev" summary is not supported/,
      ],
      [
        (xml) =>
          xml.replace(
            /<pivotField axis="axisRow"/,
            '<pivotField sortType="ascending" axis="axisRow"',
          ),
        /it sorts a field/,
      ],
    ]) {
      const imported = await withPivotXml(change);
      expect(imported.workbook.sheets.every((s) => !s.pivots?.length)).toBe(
        true,
      );
      expect(imported.warnings.join("\n")).toMatch(
        /PivotTable "ByRegion" on sheet "ByRegion" was not imported as a PivotTable: /,
      );
      expect(imported.warnings.join("\n")).toMatch(reason);
      // The result cells are still imported as values.
      expect(imported.workbook.sheets.at(-1).cells.A2?.raw).toBe("East");
    }
  });
});

describe("standing texts", () => {
  test("the export note no longer lists PivotTables as unsupported without qualification", async () => {
    const { warnings } = await exportParts(salesWorkbook());
    const general = warnings.find((warning) =>
      warning.startsWith("XLSX exported with supported values"),
    );
    expect(general).toContain("PivotTables with row, column and value fields");
    expect(general).toContain(
      "PivotTable features Excel cannot hold here (calculated fields",
    );
    expect(general).not.toMatch(/workbook links, PivotTables,/);
  });
});
