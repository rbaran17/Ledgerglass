import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { SaxesParser } from "saxes";
import { describe, expect, test } from "vitest";
import {
  createBlankWorkbook,
  getWorkbookCalculation,
} from "../../src/app/03-workbook-model.js";
import { buildPivotTableOutput } from "../../src/sdk/tables.js";
import { exportXltxTemplate } from "../../src/app/08-xlsx-import-export-and-preservation.js";
import {
  exportWorkbookToXlsx,
  importWorkbookFile,
} from "../../src/sdk/files.js";

/*
 * What these tests check: the parts a feature adds to an exported package (required attributes,
 * relationships, content-type overrides), that every part is well-formed XML and every
 * relationship and override points at a part that exists, and that importing the file gives the
 * feature back. They do not open the files in Excel.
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
  return { exported, imported, sheet: imported.workbook.sheets[0] };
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
  const overrides = parseXml(text(parts, "[Content_Types].xml")).filter(
    (element) => element.local === "Override",
  );
  const seen = new Set();
  for (const override of overrides) {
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
      if (relationship.attributes.TargetMode?.value === "External") continue;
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

const withoutIds = (items) => items.map(({ id, ...rest }) => rest);

describe("outline groups", () => {
  const outlinedWorkbook = () => {
    const workbook = createBlankWorkbook("Outline");
    const sheet = workbook.sheets[0];
    for (let row = 1; row <= 22; row++) sheet.cells[`A${row}`] = { raw: row };
    sheet.cells.C1 = { raw: "x" };
    sheet.outlineGroups = [
      { id: "g1", axis: "row", start: 1, end: 3, collapsed: false },
      { id: "g2", axis: "row", start: 5, end: 8, collapsed: true },
      { id: "g3", axis: "row", start: 11, end: 19, collapsed: false },
      { id: "g4", axis: "row", start: 13, end: 15, collapsed: true },
      { id: "g5", axis: "column", start: 2, end: 4, collapsed: true },
      { id: "g6", axis: "column", start: 7, end: 8, collapsed: false },
    ];
    return workbook;
  };

  test("levels, collapsed flags and hidden detail are written as Excel stores them", async () => {
    const { parts, warnings } = await exportParts(outlinedWorkbook());
    const sheetXml = text(parts, "xl/worksheets/sheet1.xml");
    expect(sheetXml).toMatch(
      /<sheetPr>.*<outlinePr summaryBelow="1" summaryRight="1"\/>/,
    );
    expect(sheetXml).toMatch(
      /<sheetFormatPr[^>]*outlineLevelRow="2"[^>]*outlineLevelCol="1"/,
    );
    const row = (number) =>
      new RegExp(`<row r="${number}"[^>]*>`).exec(sheetXml)?.[0] ?? "";
    // g1: rows 2-4, level 1, summary row 5 is not collapsed.
    for (const number of [2, 3, 4])
      expect(row(number)).toContain('outlineLevel="1"');
    expect(row(5)).not.toContain("collapsed");
    // g2: rows 6-9 collapsed: level 1, hidden, and the summary row 10 carries collapsed.
    for (const number of [6, 7, 8, 9]) {
      expect(row(number)).toContain('outlineLevel="1"');
      expect(row(number)).toContain('hidden="1"');
    }
    expect(row(10)).toContain('collapsed="1"');
    expect(row(10)).not.toContain("outlineLevel");
    // g3 (rows 12-20) contains g4 (rows 14-16, collapsed): level 2 and hidden for 14-16, whose
    // summary row 17 is a level-1 row of g3 that carries the collapsed flag.
    expect(row(12)).toContain('outlineLevel="1"');
    for (const number of [14, 15, 16]) {
      expect(row(number)).toContain('outlineLevel="2"');
      expect(row(number)).toContain('hidden="1"');
    }
    expect(row(17)).toContain('outlineLevel="1"');
    expect(row(17)).toContain('collapsed="1"');
    expect(row(17)).not.toContain("hidden");
    expect(row(18)).toContain('outlineLevel="1"');
    expect(row(18)).not.toContain("hidden");
    // Columns: C:E level 1, hidden; F carries collapsed; H:I level 1.
    expect(sheetXml).toMatch(/<col min="3" max="5"[^>]*outlineLevel="1"/);
    expect(/<col min="3" max="5"[^>]*>/.exec(sheetXml)[0]).toContain(
      'hidden="1"',
    );
    expect(sheetXml).toMatch(/<col min="6" max="6"[^>]*collapsed="1"/);
    expect(sheetXml).toMatch(/<col min="8" max="9"[^>]*outlineLevel="1"/);
    // Nothing in the warnings still claims outline groups are lost.
    expect(warnings.join("\n")).not.toMatch(/outline groups, workbook links/);
  });

  test("the package stays consistent", async () => {
    assertPackageIsConsistent((await exportParts(outlinedWorkbook())).parts);
  });

  test("groups, levels and collapsed state import back; hidden rows do not double up", async () => {
    const original = outlinedWorkbook();
    const { sheet } = await roundTrip(original);
    const key = (group) => `${group.axis}:${group.start}-${group.end}`;
    expect(
      withoutIds(sheet.outlineGroups).sort((left, right) =>
        key(left).localeCompare(key(right)),
      ),
    ).toEqual(
      withoutIds(original.sheets[0].outlineGroups)
        .map((group) => ({ ...group }))
        .sort((left, right) => key(left).localeCompare(key(right))),
    );
    // Collapsed groups hide their rows themselves; they are not also stored as hidden rows.
    expect(sheet.hiddenRows).toBeUndefined();
    expect(sheet.hiddenCols).toBeUndefined();
  });

  test("a second export of the imported workbook writes the same outline", async () => {
    const first = await roundTrip(outlinedWorkbook());
    const again = await exportParts(first.imported.workbook);
    const rowsOf = (parts) =>
      [...text(parts, "xl/worksheets/sheet1.xml").matchAll(/<row [^>]*>/g)]
        .map((match) => match[0])
        .filter((tag) => /outlineLevel|collapsed|hidden/.test(tag))
        .map((tag) => tag.replace(/ (?:spans|x14ac:dyDescent)="[^"]*"/g, ""));
    expect(rowsOf(again.parts)).toEqual(rowsOf(first.exported.parts));
  });

  test("groups that touch cannot be told apart in Excel and are reported", async () => {
    const workbook = createBlankWorkbook("Touching");
    workbook.sheets[0].cells.A1 = { raw: 1 };
    workbook.sheets[0].outlineGroups = [
      { id: "a", axis: "row", start: 1, end: 2, collapsed: false },
      { id: "b", axis: "row", start: 3, end: 4, collapsed: true },
    ];
    const { warnings } = await exportParts(workbook);
    expect(warnings.join("\n")).toMatch(
      /Sheet1: outline groups that touch on the same row axis cannot be told apart in Excel/,
    );
  });

  test("a workbook without groups writes no outline", async () => {
    const workbook = createBlankWorkbook("Plain");
    workbook.sheets[0].cells.A1 = { raw: 1 };
    const { parts } = await exportParts(workbook);
    const sheetXml = text(parts, "xl/worksheets/sheet1.xml");
    expect(sheetXml).not.toMatch(/outlinePr|outlineLevel="[1-9]|collapsed/);
  });

  test("an Excel file that hides detail rows without a collapsed flag imports as a collapsed group", async () => {
    const { parts } = await exportParts(outlinedWorkbook());
    parts["xl/worksheets/sheet1.xml"] = strToU8(
      text(parts, "xl/worksheets/sheet1.xml").replace(/ collapsed="1"/g, ""),
    );
    const { workbook } = await importWorkbookFile(
      new File([zipSync(parts)], "noflags.xlsx"),
    );
    expect(
      workbook.sheets[0].outlineGroups
        .filter((group) => group.collapsed)
        .map((group) => `${group.axis}:${group.start}-${group.end}`)
        .sort(),
    ).toEqual(["column:2-4", "row:13-15", "row:5-8"]);
  });
});

describe("dynamic arrays", () => {
  const arrayWorkbook = () => {
    const workbook = createBlankWorkbook("Arrays");
    const sheet = workbook.sheets[0];
    [30, 10, 20, 40, 50].forEach((value, index) => {
      sheet.cells[`A${index + 1}`] = { raw: value };
    });
    sheet.cells.C1 = { raw: "=SORT(A1:A5)" };
    sheet.cells.E1 = { raw: "=SEQUENCE(2,3)" };
    sheet.cells.J1 = { raw: "=SUM(A1:A5)" };
    return workbook;
  };
  const spillOf = (workbook, address) =>
    getWorkbookCalculation(workbook).calculator.getSpillRange(
      workbook.sheets[0].id,
      address,
    );
  const valueAt = (workbook, address) =>
    getWorkbookCalculation(workbook).calculator.getTypedValue(
      workbook.sheets[0].id,
      address,
    ).value;

  test("the model really spills these formulas", () => {
    const workbook = arrayWorkbook();
    expect(spillOf(workbook, "C1")).toBe("C1:C5");
    expect(spillOf(workbook, "E1")).toBe("E1:G2");
    expect(valueAt(workbook, "C1")).toBe(10);
  });

  test("anchors carry cm, an array formula with the spill range, and the metadata part exists", async () => {
    const { parts, warnings } = await exportParts(arrayWorkbook());
    const sheetXml = text(parts, "xl/worksheets/sheet1.xml");
    expect(sheetXml).toMatch(
      /<c r="C1" cm="1"[^>]*><f t="array" ref="C1:C5">_xlfn\._xlws\.SORT\(A1:A5\)<\/f><v>10<\/v><\/c>/,
    );
    expect(sheetXml).toMatch(
      /<c r="E1" cm="1"[^>]*><f t="array" ref="E1:G2">_xlfn\.SEQUENCE\(2,3\)<\/f><v>1<\/v><\/c>/,
    );
    // Spilled values sit in the cells the array fills; ordinary formulas are untouched.
    expect(sheetXml).toMatch(/<c r="C5"[^>]*><v>50<\/v><\/c>/);
    expect(sheetXml).toMatch(/<c r="G2"[^>]*><v>6<\/v><\/c>/);
    expect(sheetXml).toMatch(/<c r="J1"[^>]*><f>SUM\(A1:A5\)<\/f>/);
    expect(sheetXml).not.toMatch(/<c r="J1" cm=/);
    const metadata = text(parts, "xl/metadata.xml");
    expect(metadata).toContain('<metadataType name="XLDAPR"');
    expect(metadata).toContain(
      '<xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/>',
    );
    expect(metadata).toContain(
      '<cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata>',
    );
    expect(text(parts, "[Content_Types].xml")).toContain(
      '<Override PartName="/xl/metadata.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"/>',
    );
    expect(text(parts, "xl/_rels/workbook.xml.rels")).toContain(
      `Type="${officeRelationships}/sheetMetadata" Target="metadata.xml"`,
    );
    assertPackageIsConsistent(parts);
    expect(warnings.join("\n")).toMatch(
      /2 dynamic-array formula\(s\) were written with Excel dynamic-array metadata/,
    );
    expect(warnings.join("\n")).not.toMatch(
      /without Excel dynamic-array metadata\. Native JSON/,
    );
  });

  test("a workbook without spills writes no metadata part", async () => {
    const workbook = createBlankWorkbook("Plain");
    workbook.sheets[0].cells.A1 = { raw: "=SUM(1,2)" };
    const { parts } = await exportParts(workbook);
    expect(parts["xl/metadata.xml"]).toBeUndefined();
    expect(text(parts, "xl/worksheets/sheet1.xml")).not.toContain(" cm=");
  });

  test("they import back as dynamic arrays with the original formula and no stored spill cells", async () => {
    const { sheet, imported } = await roundTrip(arrayWorkbook());
    expect(sheet.cells.C1.raw).toBe("=SORT(A1:A5)");
    expect(sheet.cells.E1.raw).toBe("=SEQUENCE(2,3)");
    for (const address of ["C2", "C3", "C4", "C5", "F1", "G2"])
      expect(sheet.cells[address]).toBeUndefined();
    expect(spillOf(imported.workbook, "C1")).toBe("C1:C5");
    expect(spillOf(imported.workbook, "E1")).toBe("E1:G2");
    expect(
      [10, 20, 30, 40, 50].map((_, i) =>
        valueAt(imported.workbook, `C${i + 1}`),
      ),
    ).toEqual([10, 20, 30, 40, 50]);
    expect(valueAt(imported.workbook, "G2")).toBe(6);
    expect(imported.warnings.join("\n")).toMatch(
      /2 dynamic-array formula\(s\) were imported as spilling formulas/,
    );
  });

  test("a second export of an imported workbook is identical for the array parts", async () => {
    const first = await roundTrip(arrayWorkbook());
    const again = await exportParts(first.imported.workbook);
    const sheetOf = (parts) =>
      text(parts, "xl/worksheets/sheet1.xml").match(
        /<c r="[A-Z]+\d+" cm="1".*?<\/c>/g,
      );
    expect(sheetOf(again.parts)).toEqual(sheetOf(first.exported.parts));
    expect(text(again.parts, "xl/metadata.xml")).toBe(
      text(first.exported.parts, "xl/metadata.xml"),
    );
  });

  test("formulas that need LET or LAMBDA are written as ordinary formulas and reported", async () => {
    const workbook = createBlankWorkbook("Lambda");
    workbook.sheets[0].cells.A1 = { raw: "=LET(x,SEQUENCE(3),x*2)" };
    const { parts, warnings } = await exportParts(workbook);
    expect(parts["xl/metadata.xml"]).toBeUndefined();
    expect(text(parts, "xl/worksheets/sheet1.xml")).not.toContain(" cm=");
    expect(warnings.join("\n")).toMatch(/Sheet1!A1\) use LET\/LAMBDA/);
  });

  test("a legacy CSE array formula is still refused, with the old message", async () => {
    const { parts } = await exportParts(arrayWorkbook());
    parts["xl/worksheets/sheet1.xml"] = strToU8(
      text(parts, "xl/worksheets/sheet1.xml").replace(/ cm="1"/g, ""),
    );
    await expect(
      importWorkbookFile(new File([zipSync(parts)], "cse.xlsx")),
    ).rejects.toThrow(/^Legacy CSE array formula at /);
  });

  test("array metadata that is not a dynamic array is still refused", async () => {
    const { parts } = await exportParts(arrayWorkbook());
    parts["xl/metadata.xml"] = strToU8(
      text(parts, "xl/metadata.xml").replace('fDynamic="1"', 'fDynamic="0"'),
    );
    await expect(
      importWorkbookFile(new File([zipSync(parts)], "meta.xlsx")),
    ).rejects.toThrow(/Metadata-qualified Excel array formula/);
  });

  test("a file written by Excel (cm, _xlfn prefixes, a spill reference) imports", async () => {
    const { parts } = await exportParts(arrayWorkbook());
    let sheetXml = text(parts, "xl/worksheets/sheet1.xml");
    sheetXml = sheetXml.replace(
      /<c r="J1"[^>]*><f>SUM\(A1:A5\)<\/f>(<v>[^<]*<\/v>)?<\/c>/,
      '<c r="J1"><f>SUM(_xlfn.ANCHORARRAY(C1))</f><v>150</v></c>',
    );
    parts["xl/worksheets/sheet1.xml"] = strToU8(sheetXml);
    const { workbook } = await importWorkbookFile(
      new File([zipSync(parts)], "excel.xlsx"),
    );
    expect(workbook.sheets[0].cells.C1.raw).toBe("=SORT(A1:A5)");
    expect(workbook.sheets[0].cells.J1.raw).toBe("=SUM(C1#)");
  });
});

const tinyPng =
  "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==";

const drawingObject = (kind, extra) => ({
  id: `object-${kind}-${Math.random().toString(36).slice(2, 8)}`,
  kind,
  anchor: "F2",
  offsetX: 12,
  offsetY: 12,
  width: 480,
  height: 300,
  label: "",
  fill: "#E2EFDA",
  stroke: "#548235",
  ...extra,
});

function dataWorkbook(objects, numericX = false) {
  const workbook = createBlankWorkbook("Charts");
  const sheet = workbook.sheets[0];
  Object.assign(sheet.cells, {
    A1: { raw: numericX ? "X" : "Month" },
    B1: { raw: "Revenue" },
    C1: { raw: "Cost" },
  });
  ["Jan", "Feb", "Mar", "Apr"].forEach((month, index) => {
    sheet.cells[`A${index + 2}`] = { raw: numericX ? index + 1.5 : month };
    sheet.cells[`B${index + 2}`] = { raw: 100 + index * 10 };
    sheet.cells[`C${index + 2}`] = { raw: 60 + index * 5 };
  });
  sheet.objects = objects;
  return workbook;
}

const chartObject = (chart, extra = {}) =>
  drawingObject("chart", {
    chart,
    range: "A1:C5",
    headers: true,
    label: `${chart} chart`,
    ...extra,
  });

const chartOf = (sheet) =>
  sheet.objects.filter((item) => item.kind === "chart");
const withoutId = ({ id, ...rest }) => rest;

describe("charts", () => {
  const writtenKinds = [
    ["column", "barChart", { barDir: "col" }],
    ["bar", "barChart", { barDir: "bar" }],
    ["line", "lineChart", {}],
    ["area", "areaChart", {}],
    ["pie", "pieChart", {}],
    ["donut", "doughnutChart", {}],
    ["scatter", "scatterChart", {}],
    ["combo", "lineChart", {}],
  ];

  for (const [kind, groupElement] of writtenKinds) {
    describe(kind, () => {
      const single = ["pie", "donut"].includes(kind);
      const object = chartObject(kind, {
        range: single ? "A1:B5" : "A1:C5",
        chartOptions: {
          ...(kind === "pie" || kind === "donut"
            ? {}
            : { xTitle: "Period", yTitle: "Amount" }),
          ...(kind === "combo"
            ? {
                series: [
                  { column: 2, kind: "column" },
                  { column: 3, kind: "line" },
                ],
              }
            : {}),
          altText: `A ${kind} chart of revenue`,
        },
      });
      const build = () => dataWorkbook([object], kind === "scatter");

      test("writes a DrawingML chart part anchored where the app places it", async () => {
        const { parts, warnings } = await exportParts(build());
        const chartXml = text(parts, "xl/charts/chart1.xml");
        const root = parseXml(chartXml)[0];
        expect(root.local).toBe("chartSpace");
        expect(root.uri).toBe(
          "http://schemas.openxmlformats.org/drawingml/2006/chart",
        );
        expect(chartXml).toContain(`<c:${groupElement}>`);
        expect(chartXml).toContain("<c:plotArea>");
        const series = chartXml.match(/<c:ser>/g).length;
        expect(series).toBe(single ? 1 : 2);
        expect(chartXml).toContain("<c:f>'Sheet1'!$B$2:$B$5</c:f>");
        expect(chartXml).toContain("<c:f>'Sheet1'!$B$1</c:f>");
        expect(chartXml).toContain("<c:f>'Sheet1'!$A$2:$A$5</c:f>");
        expect(chartXml).toContain(`<a:t>${kind} chart</a:t>`);
        if (kind === "bar") expect(chartXml).toContain('<c:barDir val="bar"/>');
        if (kind === "combo") expect(chartXml).toContain("<c:barChart>");

        // Placement: F2 plus a 12px offset each way, 480 x 300 px.
        const drawing = text(parts, "xl/drawings/drawing1.xml");
        expect(drawing).toContain(
          "<xdr:from><xdr:col>5</xdr:col><xdr:colOff>114300</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>114300</xdr:rowOff></xdr:from>",
        );
        expect(drawing).toContain('<xdr:ext cx="4572000" cy="2857500"/>');
        expect(drawing).toContain(`descr="A ${kind} chart of revenue"`);
        const chartReference = /<c:chart [^>]*r:id="([^"]+)"/.exec(drawing)[1];
        expect(text(parts, "xl/drawings/_rels/drawing1.xml.rels")).toContain(
          `Id="${chartReference}" Type="${officeRelationships}/chart" Target="../charts/chart1.xml"`,
        );
        const sheetXml = text(parts, "xl/worksheets/sheet1.xml");
        const drawingId = /<drawing [^>]*r:id="([^"]+)"/.exec(sheetXml)[1];
        expect(text(parts, "xl/worksheets/_rels/sheet1.xml.rels")).toContain(
          `Id="${drawingId}" Type="${officeRelationships}/drawing" Target="../drawings/drawing1.xml"`,
        );
        const contentTypes = text(parts, "[Content_Types].xml");
        expect(contentTypes).toContain(
          '<Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>',
        );
        expect(contentTypes).toContain(
          'PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"',
        );
        assertPackageIsConsistent(parts);
        expect(warnings.join("\n")).not.toContain(
          "native chart/shape export is not supported",
        );
      });

      test("imports back as the same chart", async () => {
        const original = build();
        const { sheet, imported } = await roundTrip(original);
        expect(chartOf(sheet)).toHaveLength(1);
        expect(withoutId(chartOf(sheet)[0])).toEqual(
          withoutId(original.sheets[0].objects[0]),
        );
        expect(
          imported.warnings.filter((warning) => /not imported/.test(warning)),
        ).toEqual([]);
      });
    });
  }

  test("log scales, a hidden legend and a series subset survive", async () => {
    const original = dataWorkbook([
      chartObject("line", {
        range: "A1:C5",
        chartOptions: {
          yScale: "log",
          showLegend: false,
          series: [{ column: 3 }],
        },
      }),
    ]);
    const exported = await exportParts(original);
    const chartXml = text(exported.parts, "xl/charts/chart1.xml");
    expect(chartXml).toContain('<c:scaling><c:logBase val="10"/>');
    expect(chartXml).not.toContain("<c:legend>");
    expect(chartXml.match(/<c:ser>/g)).toHaveLength(1);
    expect(chartXml).toContain("<c:f>'Sheet1'!$C$1</c:f>");
    const { sheet } = await roundTrip(original);
    expect(withoutId(chartOf(sheet)[0])).toEqual(
      withoutId(original.sheets[0].objects[0]),
    );
  });

  test("a chart without header row keeps default series names", async () => {
    const original = dataWorkbook([
      chartObject("column", { range: "A2:C5", headers: false }),
    ]);
    const { sheet } = await roundTrip(original);
    expect(withoutId(chartOf(sheet)[0])).toEqual(
      withoutId(original.sheets[0].objects[0]),
    );
  });

  test("chart types that cannot be written stay in the warning by name", async () => {
    const original = dataWorkbook([
      chartObject("histogram", {
        range: "A1:B5",
        label: "Spread",
      }),
      chartObject("waterfall", { range: "A1:B5", label: "Bridge" }),
      chartObject("sparkline", { range: "A1:B5", label: "Trend" }),
      chartObject("column", {
        label: "Filtered",
        chartOptions: { includedRows: [2, 3] },
      }),
      chartObject("column", {
        label: "Unit chart",
        chartOptions: { units: "USD" },
      }),
    ]);
    const { parts, warnings } = await exportParts(original);
    expect(warnings).toEqual(
      expect.arrayContaining([
        expect.stringMatching(
          /^Spread: histogram charts are not written to XLSX/,
        ),
        expect.stringMatching(
          /^Bridge: waterfall charts are not written to XLSX/,
        ),
        expect.stringMatching(
          /^Trend: sparkline charts are not written to XLSX/,
        ),
        expect.stringMatching(
          /^Filtered: a chart with a row filter is not written/,
        ),
        expect.stringMatching(
          /^Unit chart: the chart units label is not written/,
        ),
      ]),
    );
    expect(warnings.join("\n")).toMatch(
      /every other chart type/,
    );
    // The two writable charts are written; the three unwritable ones are not.
    expect(
      Object.keys(parts).filter((path) =>
        /^xl\/charts\/chart\d+\.xml$/.test(path),
      ),
    ).toHaveLength(1);
    assertPackageIsConsistent(parts);
  });

  test("a chart on a sheet whose name needs quoting references it correctly", async () => {
    const original = dataWorkbook([chartObject("column")]);
    original.sheets[0].name = "Q1 it's";
    const { parts } = await exportParts(original);
    expect(text(parts, "xl/charts/chart1.xml")).toContain(
      "<c:f>'Q1 it''s'!$B$2:$B$5</c:f>",
    );
    const { sheet } = await roundTrip(original);
    expect(chartOf(sheet)).toHaveLength(1);
  });

  test("charts and shapes share the drawing part with pictures, on several sheets", async () => {
    const original = dataWorkbook([
      drawingObject("picture", {
        dataURL: tinyPng,
        label: "Logo",
        width: 60,
        height: 40,
        anchor: "A8",
      }),
      chartObject("column", { label: "Revenue" }),
      drawingObject("shape", {
        shape: "rectangle",
        label: "Note",
        anchor: "L2",
        width: 120,
        height: 60,
        fill: "#FFF2CC",
        stroke: "#BF9000",
      }),
      drawingObject("shape", {
        shape: "ellipse",
        label: "",
        anchor: "L6",
        fill: "#DDEBF7",
        stroke: "#2F75B5",
      }),
      drawingObject("shape", { shape: "arrow", label: "Go", anchor: "L10" }),
      drawingObject("shape", {
        shape: "text",
        label: "Just text",
        anchor: "L14",
      }),
    ]);
    original.sheets.push({
      ...structuredClone(original.sheets[0]),
      id: "second",
      name: "Second",
      objects: [chartObject("line", { label: "Second chart" })],
    });
    const exported = await exportParts(original);
    const { parts } = exported;
    expect(
      Object.keys(parts).filter((path) =>
        /^xl\/drawings\/drawing\d+\.xml$/.test(path),
      ),
    ).toHaveLength(2);
    const drawing = text(parts, "xl/drawings/drawing1.xml");
    // ExcelJS' picture anchor first, then the chart and four shapes with distinct ids.
    expect(drawing.match(/<xdr:(?:oneCell|twoCell)Anchor/g)).toHaveLength(6);
    const ids = [...drawing.matchAll(/<xdr:cNvPr id="(\d+)"/g)].map(
      (match) => match[1],
    );
    expect(new Set(ids).size).toBe(ids.length);
    expect(drawing).toContain('prst="rect"');
    expect(drawing).toContain('prst="ellipse"');
    expect(drawing).toContain('prst="rightArrow"');
    expect(drawing).toContain('txBox="1"');
    assertPackageIsConsistent(parts);

    const imported = await importWorkbookFile(
      new File([exported.blob], "mixed.xlsx"),
    );
    const first = imported.workbook.sheets[0];
    expect(first.objects.map((object) => object.kind).sort()).toEqual([
      "chart",
      "picture",
      "shape",
      "shape",
      "shape",
      "shape",
    ]);
    const picture = first.objects.find((object) => object.kind === "picture");
    expect(picture.dataURL).toBe(tinyPng);
    expect(picture).toMatchObject({ anchor: "A8", width: 60, height: 40 });
    const shapes = first.objects.filter((object) => object.kind === "shape");
    expect(
      shapes
        .map(withoutId)
        .sort((left, right) =>
          left.anchor.localeCompare(right.anchor, "en", { numeric: true }),
        ),
    ).toEqual(
      original.sheets[0].objects
        .filter((object) => object.kind === "shape")
        .map(withoutId)
        .sort((left, right) =>
          left.anchor.localeCompare(right.anchor, "en", { numeric: true }),
        ),
    );
    expect(imported.workbook.sheets[1].objects).toHaveLength(1);
    expect(imported.workbook.sheets[1].objects[0]).toMatchObject({
      chart: "line",
      label: "Second chart",
    });
  });

  test("an offset larger than its cell moves into the cell it lands in", async () => {
    const original = dataWorkbook([
      chartObject("column", { anchor: "A1", offsetX: 200, offsetY: 50 }),
    ]);
    const { parts } = await exportParts(original);
    const drawing = text(parts, "xl/drawings/drawing1.xml");
    // Default column width 84 px and row height 21 px: 200px is two columns and 32px.
    expect(drawing).toContain(
      "<xdr:from><xdr:col>2</xdr:col><xdr:colOff>304800</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>76200</xdr:rowOff></xdr:from>",
    );
    const { sheet } = await roundTrip(original);
    expect(chartOf(sheet)[0]).toMatchObject({
      anchor: "C3",
      offsetX: 32,
      offsetY: 8,
    });
  });
});

describe("stacked, radar and bubble charts", () => {
  const stackedKinds = [
    ["stackedColumn", "barChart", "stacked", "col"],
    ["stackedBar", "barChart", "stacked", "bar"],
    ["stackedArea", "areaChart", "stacked", undefined],
    ["percentColumn", "barChart", "percentStacked", "col"],
    ["percentBar", "barChart", "percentStacked", "bar"],
    ["percentArea", "areaChart", "percentStacked", undefined],
  ];
  const kindObject = (kind, extra = {}) =>
    chartObject(kind, {
      chartOptions: {
        xTitle: "Period",
        yTitle: "Amount",
        altText: `A ${kind} chart`,
        ...extra,
      },
    });

  for (const [kind, group, grouping, direction] of stackedKinds) {
    describe(kind, () => {
      test(`is written as ${group} with grouping ${grouping}`, async () => {
        const { parts, warnings } = await exportParts(
          dataWorkbook([kindObject(kind)]),
        );
        const chartXml = text(parts, "xl/charts/chart1.xml");
        expect(chartXml).toContain(`<c:${group}>`);
        expect(chartXml).toContain(`<c:grouping val="${grouping}"/>`);
        if (direction) {
          expect(chartXml).toContain(`<c:barDir val="${direction}"/>`);
          expect(chartXml).toContain('<c:overlap val="100"/>');
        } else expect(chartXml).not.toContain("<c:overlap");
        expect(chartXml.match(/<c:ser>/g)).toHaveLength(2);
        expect(chartXml).toContain("<c:f>'Sheet1'!$B$2:$B$5</c:f>");
        expect(chartXml).toContain("<c:f>'Sheet1'!$C$2:$C$5</c:f>");
        expect(chartXml).toContain("<a:t>Period</a:t>");
        expect(chartXml).toContain("<a:t>Amount</a:t>");
        expect(chartXml.includes('<c:numFmt formatCode="0%" sourceLinked="0"/>')).toBe(
          grouping === "percentStacked",
        );
        expect(text(parts, "xl/drawings/drawing1.xml")).toContain(
          `descr="A ${kind} chart"`,
        );
        expect(warnings.join("\n")).not.toContain("not written to XLSX");
        assertPackageIsConsistent(parts);
      });

      test("imports back as the same chart", async () => {
        const original = dataWorkbook([kindObject(kind)]);
        const { sheet, imported } = await roundTrip(original);
        expect(chartOf(sheet)).toHaveLength(1);
        expect(withoutId(chartOf(sheet)[0])).toEqual(
          withoutId(original.sheets[0].objects[0]),
        );
        expect(imported.warnings.join("\n")).not.toMatch(
          /not imported|side by side|unstacked/,
        );
      });
    });
  }

  describe("radar", () => {
    const build = () =>
      dataWorkbook([
        chartObject("radar", {
          chartOptions: { altText: "Radar of revenue and cost" },
        }),
      ]);
    test("is written as a radarChart with the marker style", async () => {
      const { parts, warnings } = await exportParts(build());
      const chartXml = text(parts, "xl/charts/chart1.xml");
      expect(chartXml).toContain('<c:radarChart><c:radarStyle val="marker"/>');
      expect(chartXml.match(/<c:ser>/g)).toHaveLength(2);
      expect(chartXml).toContain("<c:f>'Sheet1'!$A$2:$A$5</c:f>");
      expect(chartXml).toContain("<c:catAx>");
      expect(warnings.join("\n")).not.toContain("not written to XLSX");
      assertPackageIsConsistent(parts);
    });
    test("imports back as the same chart", async () => {
      const original = build();
      const { sheet } = await roundTrip(original);
      expect(withoutId(chartOf(sheet)[0])).toEqual(
        withoutId(original.sheets[0].objects[0]),
      );
    });
  });

  describe("bubble", () => {
    const build = (extra = {}) =>
      dataWorkbook(
        [
          chartObject("bubble", {
            chartOptions: { xTitle: "Distance", yTitle: "Revenue", ...extra },
          }),
        ],
        true,
      );
    test("writes X, Y and size from the X column and the two series", async () => {
      const { parts, warnings } = await exportParts(build());
      const chartXml = text(parts, "xl/charts/chart1.xml");
      expect(chartXml).toContain("<c:bubbleChart>");
      expect(chartXml.match(/<c:ser>/g)).toHaveLength(1);
      expect(chartXml).toContain(
        "<c:xVal><c:numRef><c:f>'Sheet1'!$A$2:$A$5</c:f>",
      );
      expect(chartXml).toContain(
        "<c:yVal><c:numRef><c:f>'Sheet1'!$B$2:$B$5</c:f>",
      );
      expect(chartXml).toContain(
        "<c:bubbleSize><c:numRef><c:f>'Sheet1'!$C$2:$C$5</c:f>",
      );
      expect(chartXml).toContain("<c:f>'Sheet1'!$B$1</c:f>");
      expect(chartXml.match(/<c:valAx>/g)).toHaveLength(2);
      expect(warnings.join("\n")).not.toContain("not written to XLSX");
      assertPackageIsConsistent(parts);
    });
    test("imports back as the same chart", async () => {
      const original = build();
      const { sheet, imported } = await roundTrip(original);
      expect(withoutId(chartOf(sheet)[0])).toEqual(
        withoutId(original.sheets[0].objects[0]),
      );
      expect(imported.warnings.join("\n")).not.toMatch(/not imported/);
    });
    test("a bubble chart that does not follow the X, Y, size layout is named and not written", async () => {
      const original = dataWorkbook(
        [
          chartObject("bubble", { range: "A1:B5", label: "Too few" }),
          chartObject("bubble", { label: "Text X" }),
        ],
        false,
      );
      const { parts, warnings } = await exportParts(original);
      expect(warnings).toEqual(
        expect.arrayContaining([
          "Too few: a bubble chart needs an X column followed by exactly two series (Y values, then sizes); it is not written to XLSX.",
          "Text X: bubble X values must all be numbers; it is not written to XLSX.",
        ]),
      );
      expect(Object.keys(parts).filter((path) => /charts\/chart/.test(path))).toEqual(
        [],
      );
    });
  });

  test("box and whisker, funnel, treemap and sunburst are named and not written", async () => {
    const original = dataWorkbook(
      ["boxWhisker", "funnel", "treemap", "sunburst"].map((kind) =>
        chartObject(kind, { range: "A1:B5", label: kind }),
      ),
    );
    const { parts, warnings } = await exportParts(original);
    for (const kind of ["boxWhisker", "funnel", "treemap", "sunburst"])
      expect(warnings).toContain(
        `${kind}: ${kind} charts use a chart format (Excel's newer chartex part) that this export does not write; retain the JSON workbook.`,
      );
    expect(Object.keys(parts).filter((path) => /charts\//.test(path))).toEqual(
      [],
    );
    const note = warnings.find((warning) => warning.startsWith("XLSX exported"));
    expect(note).toContain(
      "scatter, combo, stacked and 100% stacked column, bar and area, radar and bubble charts",
    );
    expect(note).toContain("box and whisker, funnel, treemap and sunburst");
    assertPackageIsConsistent(parts);
  });
});

describe("charts written by Excel", () => {
  const excelChartXml = (groups, extra = "") =>
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${officeRelationships}"><c:chart><c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>Sales</a:t></a:r></a:p></c:rich></c:tx></c:title><c:plotArea>${groups}</c:plotArea>${extra}<c:plotVisOnly val="1"/></c:chart></c:chartSpace>`;
  const series = (index, column, extra = "") =>
    `<c:ser><c:idx val="${index}"/><c:order val="${index}"/><c:tx><c:strRef><c:f>Sheet1!$${column}$1</c:f></c:strRef></c:tx><c:cat><c:strRef><c:f>Sheet1!$A$2:$A$5</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>Sheet1!$${column}$2:$${column}$5</c:f></c:numRef></c:val>${extra}</c:ser>`;

  async function withExcelChart(chartXml, anchor) {
    const { parts } = await exportParts(dataWorkbook([]));
    parts["xl/charts/chart1.xml"] = strToU8(chartXml);
    parts["xl/drawings/drawing1.xml"] = strToU8(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">${anchor}</xdr:wsDr>`,
    );
    parts["xl/drawings/_rels/drawing1.xml.rels"] = strToU8(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${officeRelationships}/chart" Target="../charts/chart1.xml"/></Relationships>`,
    );
    parts["xl/worksheets/_rels/sheet1.xml.rels"] = strToU8(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${officeRelationships}/drawing" Target="../drawings/drawing1.xml"/></Relationships>`,
    );
    parts["xl/worksheets/sheet1.xml"] = strToU8(
      text(parts, "xl/worksheets/sheet1.xml").replace(
        "</worksheet>",
        `<drawing xmlns:r="${officeRelationships}" r:id="rId1"/></worksheet>`,
      ),
    );
    parts["[Content_Types].xml"] = strToU8(
      text(parts, "[Content_Types].xml").replace(
        "</Types>",
        '<Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/><Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>',
      ),
    );
    return importWorkbookFile(new File([zipSync(parts)], "excel-chart.xlsx"));
  }
  const twoCell =
    '<xdr:twoCellAnchor><xdr:from><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>9</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>16</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>';

  test("a two-cell-anchored clustered column chart becomes an application chart", async () => {
    const { workbook, warnings } = await withExcelChart(
      excelChartXml(
        `<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>${series(0, "B")}${series(1, "C")}<c:axId val="1"/><c:axId val="2"/></c:barChart><c:catAx><c:axId val="1"/></c:catAx><c:valAx><c:axId val="2"/><c:title><c:tx><c:rich><a:p><a:r><a:t>USD</a:t></a:r></a:p></c:rich></c:tx></c:title></c:valAx>`,
        "<c:legend><c:legendPos val='b'/></c:legend>",
      ),
      twoCell,
    );
    const [chart] = workbook.sheets[0].objects;
    expect(chart).toMatchObject({
      kind: "chart",
      chart: "column",
      range: "A1:C5",
      headers: true,
      anchor: "E2",
      offsetX: 0,
      offsetY: 0,
      width: 420,
      height: 315,
      label: "Sales",
      chartOptions: { yTitle: "USD" },
    });
    expect(warnings.join("\n")).toMatch(
      /Chart 1: imported with its type, source range, titles, scales and legend/,
    );
  });

  test("stacked series are imported as a stacked chart, with no warning", async () => {
    const { workbook, warnings } = await withExcelChart(
      excelChartXml(
        `<c:barChart><c:barDir val="col"/><c:grouping val="stacked"/>${series(0, "B")}${series(1, "C")}<c:axId val="1"/><c:axId val="2"/></c:barChart><c:catAx><c:axId val="1"/></c:catAx><c:valAx><c:axId val="2"/></c:valAx>`,
      ),
      twoCell,
    );
    expect(workbook.sheets[0].objects[0].chart).toBe("stackedColumn");
    expect(warnings.join("\n")).not.toMatch(/side by side|imported unstacked/);
  });

  test("a chart that cannot be represented is reported and the rest of the file imports", async () => {
    const { workbook, warnings } = await withExcelChart(
      excelChartXml(
        `<c:surfaceChart><c:wireframe val="0"/>${series(0, "B")}<c:axId val="1"/><c:axId val="2"/></c:surfaceChart>`,
      ),
      twoCell,
    );
    expect(workbook.sheets[0].objects ?? []).toEqual([]);
    expect(workbook.sheets[0].cells.B2.raw).toBe(100);
    expect(warnings.join("\n")).toMatch(
      /Chart 1: surface charts are not imported/,
    );
    expect(warnings.join("\n")).toMatch(
      /1 of 1 chart\(s\) in the source were not imported/,
    );
  });

  test("a series on another sheet is reported, not guessed", async () => {
    const { workbook, warnings } = await withExcelChart(
      excelChartXml(
        `<c:lineChart><c:grouping val="standard"/><c:ser><c:idx val="0"/><c:order val="0"/><c:cat><c:strRef><c:f>Elsewhere!$A$2:$A$5</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>Elsewhere!$B$2:$B$5</c:f></c:numRef></c:val></c:ser><c:axId val="1"/><c:axId val="2"/></c:lineChart>`,
      ),
      twoCell,
    );
    expect(workbook.sheets[0].objects ?? []).toEqual([]);
    expect(warnings.join("\n")).toMatch(
      /reads from another worksheet \(Elsewhere\)/,
    );
  });

  describe("stacked, radar and bubble groupings", () => {
    const bubbleSer = (yColumn, sizeColumn, xColumn = "A") =>
      `<c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:strRef><c:f>Sheet1!$${yColumn}$1</c:f></c:strRef></c:tx><c:xVal><c:numRef><c:f>Sheet1!$${xColumn}$2:$${xColumn}$5</c:f></c:numRef></c:xVal><c:yVal><c:numRef><c:f>Sheet1!$${yColumn}$2:$${yColumn}$5</c:f></c:numRef></c:yVal><c:bubbleSize><c:numRef><c:f>Sheet1!$${sizeColumn}$2:$${sizeColumn}$5</c:f></c:numRef></c:bubbleSize></c:ser>`;
    const axisIds = '<c:axId val="1"/><c:axId val="2"/>';
    const catVal =
      '<c:catAx><c:axId val="1"/></c:catAx><c:valAx><c:axId val="2"/></c:valAx>';
    const valVal =
      '<c:valAx><c:axId val="1"/></c:valAx><c:valAx><c:axId val="2"/></c:valAx>';

    test("stacked and percent-stacked bar and column map to the stacked kinds", async () => {
      const cases = [
        ["bar", "stacked", "stackedBar"],
        ["bar", "percentStacked", "percentBar"],
        ["col", "stacked", "stackedColumn"],
        ["col", "percentStacked", "percentColumn"],
      ];
      for (const [direction, grouping, expected] of cases) {
        const { workbook, warnings } = await withExcelChart(
          excelChartXml(
            `<c:barChart><c:barDir val="${direction}"/><c:grouping val="${grouping}"/>${series(0, "B")}${series(1, "C")}${axisIds}<c:overlap val="100"/></c:barChart>${catVal}`,
          ),
          twoCell,
        );
        expect(workbook.sheets[0].objects[0].chart).toBe(expected);
        expect(warnings.join("\n")).not.toMatch(/side by side|unstacked/);
      }
    });

    test("stacked and percent-stacked area map to the stacked kinds", async () => {
      for (const [grouping, expected] of [
        ["stacked", "stackedArea"],
        ["percentStacked", "percentArea"],
        ["standard", "area"],
      ]) {
        const { workbook } = await withExcelChart(
          excelChartXml(
            `<c:areaChart><c:grouping val="${grouping}"/>${series(0, "B")}${series(1, "C")}${axisIds}</c:areaChart>${catVal}`,
          ),
          twoCell,
        );
        expect(workbook.sheets[0].objects[0].chart).toBe(expected);
      }
    });

    test("a stacked line, which the app has no kind for, is imported unstacked and reported", async () => {
      const { workbook, warnings } = await withExcelChart(
        excelChartXml(
          `<c:lineChart><c:grouping val="stacked"/>${series(0, "B")}${series(1, "C")}${axisIds}</c:lineChart>${catVal}`,
        ),
        twoCell,
      );
      expect(workbook.sheets[0].objects[0].chart).toBe("line");
      expect(warnings.join("\n")).toMatch(
        /stacked line series are imported unstacked/,
      );
    });

    test("a radar chart in any style imports as a radar chart", async () => {
      for (const style of ["marker", "filled", "standard"]) {
        const { workbook } = await withExcelChart(
          excelChartXml(
            `<c:radarChart><c:radarStyle val="${style}"/>${series(0, "B")}${series(1, "C")}${axisIds}</c:radarChart>${catVal}`,
          ),
          twoCell,
        );
        expect(workbook.sheets[0].objects[0]).toMatchObject({
          chart: "radar",
          range: "A1:C5",
          headers: true,
        });
      }
    });

    test("a bubble chart with one Y series and one size series imports", async () => {
      const { workbook } = await withExcelChart(
        excelChartXml(
          `<c:bubbleChart>${bubbleSer("B", "C")}${axisIds}</c:bubbleChart>${valVal}`,
        ),
        twoCell,
      );
      expect(workbook.sheets[0].objects[0]).toMatchObject({
        chart: "bubble",
        range: "A1:C5",
        headers: true,
      });
    });

    test("bubble charts that do not follow the X, Y, size layout are skipped by name", async () => {
      const two = await withExcelChart(
        excelChartXml(
          `<c:bubbleChart>${bubbleSer("B", "C")}${bubbleSer("C", "B")}${axisIds}</c:bubbleChart>${valVal}`,
        ),
        twoCell,
      );
      expect(two.workbook.sheets[0].objects ?? []).toEqual([]);
      expect(two.warnings.join("\n")).toMatch(
        /Chart 1: a bubble chart with 2 series is not imported/,
      );
      const reversed = await withExcelChart(
        excelChartXml(
          `<c:bubbleChart>${bubbleSer("C", "B")}${axisIds}</c:bubbleChart>${valVal}`,
        ),
        twoCell,
      );
      expect(reversed.workbook.sheets[0].objects ?? []).toEqual([]);
      expect(reversed.warnings.join("\n")).toMatch(
        /Chart 1: the bubble sizes sit left of the Y values/,
      );
    });
  });
});

describe("a workbook that came from an XLSX file", () => {
  test("charts are written once on re-export, the original parts stay retained, and the package is consistent", async () => {
    const original = dataWorkbook([
      chartObject("column", { label: "Revenue" }),
      drawingObject("shape", {
        shape: "rectangle",
        label: "Note",
        anchor: "L2",
      }),
    ]);
    const first = await roundTrip(original);
    expect(first.imported.workbook.xlsxSource).toBeDefined();
    const again = await exportParts(first.imported.workbook);
    expect(
      Object.keys(again.parts).filter((path) =>
        /^xl\/charts\/chart\d+\.xml$/.test(path),
      ),
    ).toHaveLength(1);
    assertPackageIsConsistent(again.parts);
    const second = await importWorkbookFile(
      new File([again.blob], "again.xlsx"),
    );
    expect(second.workbook.sheets[0].objects.map(withoutId)).toEqual(
      first.sheet.objects.map(withoutId),
    );
  });

  test("the retained-source part inventory no longer lists an imported chart as dropped", async () => {
    const { imported } = await roundTrip(
      dataWorkbook([chartObject("column", { label: "Revenue" })]),
    );
    const parts = imported.report.partInventory.parts;
    const chart = parts.find((part) => part.path === "xl/charts/chart1.xml");
    expect(chart.disposition).toBe("flattened");
    expect(chart.reason).toMatch(/Imported as a Ledgerglass chart/);
    expect(
      chart.features.filter((feature) => feature.disposition === "dropped"),
    ).toEqual([]);
    const drawing = parts.find(
      (part) => part.path === "xl/drawings/drawing1.xml",
    );
    expect(
      drawing.features
        .filter((feature) => feature.feature === "graphicFrame")
        .map((feature) => feature.disposition),
    ).toEqual(["flattened"]);
    expect(imported.report.partInventory.counts.dropped).toBe(
      parts.filter((part) => part.disposition === "dropped").length,
    );
  });

  test("an XLTX template derived from a workbook with charts and arrays still builds", async () => {
    const workbook = dataWorkbook([chartObject("column")]);
    workbook.sheets[0].cells.H1 = { raw: "=SORT(B2:B5)" };
    const result = await exportXltxTemplate(workbook);
    const parts = unzipSync(new Uint8Array(await result.blob.arrayBuffer()));
    expect(parts["xl/charts/chart1.xml"]).toBeDefined();
    expect(text(parts, "xl/worksheets/sheet1.xml")).toContain(' cm="1"');
  });
});

describe("export warnings", () => {
  test("the general note names what is now kept and what still is not", async () => {
    const { warnings } = await exportParts(dataWorkbook([]));
    const general = warnings.find((warning) =>
      warning.startsWith("XLSX exported with supported values"),
    );
    expect(general).toBe(
      "XLSX exported with supported values, formulas, styles, page layout, outline groups, dynamic-array formulas, pictures, shapes and column, bar, line, area, pie, donut, scatter, combo, stacked and 100% stacked column, bar and area, radar and bubble charts, and PivotTables with row, column and value fields (sum, count, average, min, max), grand totals and item filters. Keep native JSON for editable review history, workbook links, PivotTable features Excel cannot hold here (calculated fields, date grouping, field sorting, slicers, timelines, Show values as, distinct count), every other chart type (including box and whisker, funnel, treemap and sunburst, which use a chart format this export does not write), and application metadata. Number formats may differ in Excel. External-action formulas are saved as text.",
    );
  });

  test("a supported PivotTable is written as pivot parts; one that cannot be written stays plain cells and is named", async () => {
    const book = dataWorkbook([]);
    const workbook = buildPivotTableOutput(book, {
      name: "ByMonth",
      source: { sheetId: book.sheets[0].id, range: "A1:C5" },
      rowFields: ["Month"],
      columnFields: [],
      values: [{ field: "Revenue", operation: "sum" }],
    });
    expect(workbook.sheets[1].pivots).toHaveLength(1);
    const written = await exportParts(workbook);
    expect(
      Object.keys(written.parts).filter((path) =>
        /pivotTable|pivotCache/.test(path),
      ),
    ).toContain("xl/pivotTables/pivotTable1.xml");
    expect(written.warnings.join("\n")).toMatch(
      /1 PivotTable\(s\) \("ByMonth"\) were written as Excel PivotTables/,
    );

    const plainBook = dataWorkbook([]);
    const plain = buildPivotTableOutput(plainBook, {
      name: "Distinct",
      source: { sheetId: plainBook.sheets[0].id, range: "A1:C5" },
      rowFields: ["Month"],
      columnFields: [],
      values: [{ field: "Revenue", operation: "distinctCount" }],
    });
    const { parts, warnings } = await exportParts(plain);
    expect(warnings.join("\n")).toMatch(
      /PivotTable "Distinct" on sheet "Distinct" was exported as plain cells without a PivotTable part: distinct count/,
    );
    expect(
      Object.keys(parts).filter((path) => /pivotTable|pivotCache/.test(path)),
    ).toEqual([]);
  });

  test("outline groups on more than 100,000 rows are reported and not written as row levels", async () => {
    const workbook = createBlankWorkbook("Huge");
    workbook.sheets[0].cells.A1 = { raw: 1 };
    workbook.sheets[0].outlineGroups = [
      { id: "g", axis: "row", start: 1, end: 150000, collapsed: false },
      { id: "c", axis: "column", start: 2, end: 3, collapsed: false },
    ];
    const { parts, warnings } = await exportParts(workbook);
    const sheetXml = text(parts, "xl/worksheets/sheet1.xml");
    expect(sheetXml).not.toMatch(/<row [^>]*outlineLevel/);
    expect(sheetXml).toMatch(/<col min="3" max="4"[^>]*outlineLevel="1"/);
    expect(warnings.join("\n")).toMatch(
      /Row outline groups cover more than 100,000 rows/,
    );
  });
});
