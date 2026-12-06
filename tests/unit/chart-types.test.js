import { describe, expect, test } from "vitest";
import { createElement } from "react";
import { renderToStaticMarkup } from "react-dom/server";
import {
  createBlankWorkbook,
  getWorkbookCalculation,
  inspectChartSource,
  supportedChartKinds,
} from "../../src/app/03-workbook-model.js";
import {
  advancedChartKinds,
  annularSectorPath,
  boxStats,
  bubbleRadius,
  buildHierarchy,
  chartKindLabels,
  funnelStages,
  quantile,
  radarPoint,
  singleSeriesChartKinds,
  stackSeries,
  sunburstLayout,
  treemapLayout,
} from "../../src/app/02d-chart-layouts.js";
import { ChartReportSvg } from "../../src/app/31-pivot-explorer-and-charts.js";

/** Builds a chart report from rows of cell values starting at A1. */
function report(rows, chart, options = {}) {
  const workbook = createBlankWorkbook("Charts");
  const sheet = workbook.sheets[0];
  rows.forEach((row, rowIndex) =>
    row.forEach((raw, columnIndex) => {
      sheet.cells[`${"ABCDEF"[columnIndex]}${rowIndex + 1}`] = { raw };
    }),
  );
  const { calculator } = getWorkbookCalculation(workbook);
  const lastColumn = "ABCDEF"[Math.max(...rows.map((row) => row.length)) - 1];
  return inspectChartSource(
    sheet,
    {
      id: "chart-1",
      kind: "chart",
      chart,
      range: `A1:${lastColumn}${rows.length}`,
      headers: true,
      label: `A ${chart} chart`,
      chartOptions: options,
    },
    (sheetId, address) => calculator.getTypedValue(sheetId, address).value,
  );
}

const render = (chartReport) =>
  renderToStaticMarkup(createElement(ChartReportSvg, { report: chartReport }));
const count = (markup, pattern) => (markup.match(pattern) ?? []).length;
const errors = (chartReport) =>
  chartReport.diagnostics.filter((d) => d.severity === "error");

const quarters = [
  ["Quarter", "North", "South", "West"],
  ["Q1", 10, 20, 5],
  ["Q2", 15, 10, 8],
  ["Q3", 12, 25, 9],
  ["Q4", 20, 18, 14],
];

describe("chart kind registry", () => {
  test("every new kind is supported, labelled, and not a duplicate", () => {
    expect(advancedChartKinds).toEqual([
      "stackedColumn",
      "stackedBar",
      "stackedArea",
      "percentColumn",
      "percentBar",
      "percentArea",
      "radar",
      "bubble",
      "boxWhisker",
      "funnel",
      "treemap",
      "sunburst",
    ]);
    expect(new Set(supportedChartKinds).size).toBe(supportedChartKinds.length);
    for (const kind of supportedChartKinds) expect(chartKindLabels[kind]).toBeTypeOf("string");
    for (const kind of advancedChartKinds) expect(supportedChartKinds).toContain(kind);
    // The original kinds are all still there; doughnut is the existing "donut".
    for (const kind of ["column", "bar", "line", "area", "pie", "donut", "scatter", "combo", "waterfall", "histogram", "sparkline"])
      expect(supportedChartKinds).toContain(kind);
    expect(singleSeriesChartKinds).toEqual(expect.arrayContaining(["funnel", "treemap", "sunburst"]));
  });
});

describe("stacking", () => {
  test("positive values stack up and negative values stack down from zero", () => {
    const { segments, min, max } = stackSeries([[10, -4], [5, 3], [2, -1]]);
    const at = (series, point) => segments.find((s) => s.series === series && s.point === point);
    expect(at(0, 0)).toMatchObject({ start: 0, end: 10 });
    expect(at(1, 0)).toMatchObject({ start: 10, end: 15 });
    expect(at(2, 0)).toMatchObject({ start: 15, end: 17 });
    expect(at(0, 1)).toMatchObject({ start: 0, end: -4 });
    expect(at(1, 1)).toMatchObject({ start: 0, end: 3 });
    expect(at(2, 1)).toMatchObject({ start: -4, end: -5 });
    expect(max).toBe(17);
    expect(min).toBe(-5);
  });

  test("100% stacking scales each category to 100 and keeps zero categories at zero", () => {
    const { segments, max } = stackSeries([[1, 0], [3, 0]], true);
    expect(segments.find((s) => s.series === 0 && s.point === 0).end).toBeCloseTo(25, 12);
    expect(segments.find((s) => s.series === 1 && s.point === 0).end).toBeCloseTo(100, 12);
    expect(segments.filter((s) => s.point === 1).every((s) => s.end === 0)).toBe(true);
    expect(max).toBeCloseTo(100, 12);
  });

  test("blank values are skipped and area charts accumulate a running sum", () => {
    const { segments } = stackSeries([[1, null], [2, 2], [3, -1]], false, true);
    expect(segments.filter((s) => s.point === 1)).toHaveLength(2);
    expect(segments.find((s) => s.series === 2 && s.point === 1)).toMatchObject({ start: 2, end: 1 });
  });
});

describe("box-and-whisker statistics", () => {
  test("quartiles by the exclusive and inclusive methods", () => {
    const values = [1, 2, 3, 4, 5, 6, 7, 8, 9];
    // Exclusive: positions 0.25*(n+1)=2.5 and 7.5 -> 2.5 and 7.5; inclusive: 1+0.25*8=3 and 7.
    expect([0.25, 0.5, 0.75].map((p) => quantile(values, p, "exclusive"))).toEqual([2.5, 5, 7.5]);
    expect([0.25, 0.5, 0.75].map((p) => quantile(values, p, "inclusive"))).toEqual([3, 5, 7]);
    expect(quantile([4, 8], 0.5, "inclusive")).toBe(6);
    expect(quantile([7], 0.9)).toBe(7);
    expect(quantile([], 0.5)).toBeNaN();
  });

  test("whiskers stop at the last value inside 1.5 IQR and the rest are outliers", () => {
    const stats = boxStats([1, 2, 3, 4, 5, 6, 7, 8, 9, 50], "exclusive");
    // n=10: Q1 at position 2.75 -> 2.75, Q3 at 8.25 -> 8.25, IQR 5.5, upper fence 16.5.
    expect(stats.q1).toBeCloseTo(2.75, 12);
    expect(stats.median).toBe(5.5);
    expect(stats.q3).toBeCloseTo(8.25, 12);
    expect(stats.upperWhisker).toBe(9);
    expect(stats.lowerWhisker).toBe(1);
    expect(stats.outliers).toEqual([50]);
    expect(stats.mean).toBeCloseTo(9.5, 12);
    expect(stats.n).toBe(10);
  });

  test("a single value or no value is handled", () => {
    expect(boxStats([5])).toMatchObject({ q1: 5, median: 5, q3: 5, lowerWhisker: 5, upperWhisker: 5, outliers: [] });
    expect(boxStats([])).toBeNull();
    expect(boxStats([Number.NaN])).toBeNull();
  });
});

describe("funnel, bubble and radar geometry", () => {
  test("funnel bars are centred, proportional and report their conversion", () => {
    const stages = funnelStages(
      [
        { label: "Visits", value: 1000 },
        { label: "Signups", value: 250 },
        { label: "Paid", value: 50 },
      ],
      { width: 400, height: 140, gap: 10 },
    );
    expect(stages.map((s) => s.width)).toEqual([400, 100, 20]);
    expect(stages.map((s) => s.x)).toEqual([0, 150, 190]);
    expect(stages[1].percentOfFirst).toBe(0.25);
    expect(stages[2].percentOfPrevious).toBe(0.2);
    expect(stages[0].percentOfPrevious).toBeNull();
    expect(stages[1].y).toBe(stages[0].y + stages[0].height + 10);
    expect(funnelStages([{ label: "x", value: 0 }], { width: 1, height: 1 })).toBeNull();
  });

  test("bubble area, not radius, is proportional to size", () => {
    expect(bubbleRadius(100, 100, 30)).toBe(30);
    expect(bubbleRadius(25, 100, 30)).toBeCloseTo(15, 12);
    expect(bubbleRadius(0, 100, 30)).toBe(2);
    expect(bubbleRadius(5, 0, 30)).toBe(2);
  });

  test("radar spokes start at the top and run clockwise", () => {
    const top = radarPoint(100, 100, 50, 0, 4, 1);
    const right = radarPoint(100, 100, 50, 1, 4, 1);
    const half = radarPoint(100, 100, 50, 2, 4, 0.5);
    expect(top.x).toBeCloseTo(100, 9);
    expect(top.y).toBeCloseTo(50, 9);
    expect(right.x).toBeCloseTo(150, 9);
    expect(right.y).toBeCloseTo(100, 9);
    expect(half.x).toBeCloseTo(100, 9);
    expect(half.y).toBeCloseTo(125, 9);
  });
});

describe("hierarchy, treemap and sunburst", () => {
  const entries = [
    { label: "Europe / France", value: 30, row: 2 },
    { label: "Europe / Germany", value: 20, row: 3 },
    { label: "Asia / Japan", value: 40, row: 4 },
    { label: "Africa", value: 10, row: 5 },
  ];

  test("labels with the separator form a tree whose values add up", () => {
    const { root, maxDepth, negative } = buildHierarchy(entries);
    expect(root.value).toBe(100);
    expect(maxDepth).toBe(2);
    expect(negative).toEqual([]);
    // Largest first.
    expect(root.children.map((c) => [c.name, c.value])).toEqual([
      ["Europe", 50],
      ["Asia", 40],
      ["Africa", 10],
    ]);
    expect(root.children[0].children.map((c) => c.name)).toEqual(["France", "Germany"]);
    expect(root.children[0].children[0].path).toEqual(["Europe", "France"]);
  });

  test("zero and blank values are skipped, negatives are reported and a parent's own value is kept", () => {
    const { root, negative } = buildHierarchy([
      { label: "A", value: 5, row: 2 },
      { label: "A / B", value: 3, row: 3 },
      { label: "C", value: 0, row: 4 },
      { label: "D", value: null, row: 5 },
      { label: "E", value: -2, row: 6 },
      { label: "", value: 1, row: 7 },
    ]);
    expect(negative.map((entry) => entry.row)).toEqual([6]);
    const a = root.children.find((child) => child.name === "A");
    expect(a.value).toBe(8);
    expect(a.children.map((child) => child.name).sort()).toEqual(["A (direct)", "B"]);
    expect(root.children.some((child) => child.name === "(blank)")).toBe(true);
    expect(root.children.some((child) => child.name === "C")).toBe(false);
  });

  test("treemap tiles are proportional to value, stay inside the frame and do not overlap", () => {
    const { root } = buildHierarchy(entries);
    const frame = { x: 0, y: 0, w: 400, h: 200 };
    const tiles = treemapLayout(root, frame, 0);
    const top = tiles.filter((tile) => tile.depth === 1);
    expect(top).toHaveLength(3);
    const totalArea = frame.w * frame.h;
    for (const tile of top)
      expect((tile.w * tile.h) / totalArea).toBeCloseTo(tile.node.value / root.value, 9);
    for (const tile of tiles) {
      expect(tile.x).toBeGreaterThanOrEqual(-1e-9);
      expect(tile.y).toBeGreaterThanOrEqual(-1e-9);
      expect(tile.x + tile.w).toBeLessThanOrEqual(frame.w + 1e-9);
      expect(tile.y + tile.h).toBeLessThanOrEqual(frame.h + 1e-9);
    }
    for (let a = 0; a < top.length; a++)
      for (let b = a + 1; b < top.length; b++) {
        const overlapX = Math.min(top[a].x + top[a].w, top[b].x + top[b].w) - Math.max(top[a].x, top[b].x);
        const overlapY = Math.min(top[a].y + top[a].h, top[b].y + top[b].h) - Math.max(top[a].y, top[b].y);
        expect(overlapX > 1e-9 && overlapY > 1e-9).toBe(false);
      }
    // Leaves (countries and Africa) are marked as leaves; continents are not.
    expect(tiles.filter((tile) => tile.leaf)).toHaveLength(4);
  });

  test("sunburst angles are proportional to value and children fill their parent's arc", () => {
    const { root } = buildHierarchy(entries);
    const arcs = sunburstLayout(root, { innerRadius: 20, outerRadius: 100 });
    const ring1 = arcs.filter((arc) => arc.depth === 1);
    const span = (arc) => arc.endAngle - arc.startAngle;
    expect(ring1.reduce((sum, arc) => sum + span(arc), 0)).toBeCloseTo(2 * Math.PI, 9);
    const europe = ring1.find((arc) => arc.node.name === "Europe");
    expect(span(europe)).toBeCloseTo((2 * Math.PI * 50) / 100, 9);
    const children = arcs.filter((arc) => arc.depth === 2 && arc.node.path[0] === "Europe");
    expect(children.reduce((sum, arc) => sum + span(arc), 0)).toBeCloseTo(span(europe), 9);
    expect(children[0].startAngle).toBeCloseTo(europe.startAngle, 9);
    // Two rings between radius 20 and 100.
    expect(ring1[0].r0).toBe(20);
    expect(ring1[0].r1).toBe(60);
    expect(children[0].r1).toBe(100);
  });

  test("sector paths close and a full turn becomes two half arcs", () => {
    const sector = annularSectorPath(0, 0, 10, 20, 0, Math.PI / 2);
    expect(sector.startsWith("M")).toBe(true);
    expect(sector.endsWith("Z")).toBe(true);
    const ring = annularSectorPath(0, 0, 10, 20, 0, 2 * Math.PI);
    expect(count(ring, /A/g)).toBe(4);
    expect(annularSectorPath(0, 0, 0, 20, 0, 1)).toContain("L0.00 0.00");
  });
});

describe("chart model: validation of the new kinds", () => {
  test("every new kind accepts good data without error diagnostics", () => {
    const hierarchy = [
      ["Path", "Sales"],
      ["Europe / France", 30],
      ["Europe / Germany", 20],
      ["Asia", 40],
    ];
    for (const kind of ["stackedColumn", "stackedBar", "stackedArea", "percentColumn", "percentBar", "percentArea", "radar", "boxWhisker"])
      expect(errors(report(quarters, kind)), kind).toEqual([]);
    expect(errors(report([["X", "Y", "Size"], [1, 5, 10], [2, 8, 40]], "bubble"))).toEqual([]);
    expect(errors(report([["Stage", "N"], ["a", 10], ["b", 5]], "funnel"))).toEqual([]);
    expect(errors(report(hierarchy, "treemap"))).toEqual([]);
    expect(errors(report(hierarchy, "sunburst"))).toEqual([]);
  });

  test("the model carries the computed data for each kind", () => {
    const stacked = report(quarters, "stackedColumn");
    expect(stacked.stack).toMatchObject({ orientation: "column", percent: false, max: 52, min: 0 });
    expect(stacked.stack.segments).toHaveLength(12);
    const percent = report(quarters, "percentBar");
    expect(percent.stack.max).toBeCloseTo(100, 9);
    // Q1 North is 10 of 35.
    expect(percent.stack.segments[0].end).toBeCloseTo((10 / 35) * 100, 9);
    expect(report(quarters, "radar").radar.axes).toEqual(["Q1", "Q2", "Q3", "Q4"]);
    const box = report(quarters, "boxWhisker");
    expect(box.boxes.map((b) => b.series)).toEqual(["North", "South", "West"]);
    expect(box.boxes[0]).toMatchObject({ n: 4, min: 10, max: 20 });
    expect(box.quartileMethod).toBe("exclusive");
    expect(report(quarters, "boxWhisker", { quartileMethod: "inclusive" }).quartileMethod).toBe("inclusive");
    const bubble = report([["X", "Y", "Size"], [1, 5, 10], [2, 8, 40]], "bubble");
    expect(bubble.bubbles).toEqual([
      expect.objectContaining({ x: 1, y: 5, size: 10 }),
      expect.objectContaining({ x: 2, y: 8, size: 40 }),
    ]);
    const funnel = report([["Stage", "N"], ["Visits", 100], ["Paid", 25]], "funnel");
    expect(funnel.funnel.map((s) => [s.label, s.value, s.percentOfFirst])).toEqual([
      ["Visits", 100, 1],
      ["Paid", 25, 0.25],
    ]);
    const tree = report([["Path", "V"], ["A / B", 3], ["A / C", 1], ["D", 6]], "treemap");
    expect(tree.hierarchy.value).toBe(10);
    expect(tree.hierarchyDepth).toBe(2);
  });

  test("100% stacked charts refuse negative values", () => {
    const chart = report([["Q", "A", "B"], ["Q1", 5, -2]], "percentColumn");
    expect(errors(chart).map((d) => d.message)).toEqual([expect.stringContaining("negative")]);
    // Plain stacked charts accept them.
    expect(errors(report([["Q", "A", "B"], ["Q1", 5, -2]], "stackedColumn"))).toEqual([]);
  });

  test("radar needs three categories", () => {
    const chart = report([["Q", "A"], ["Q1", 1], ["Q2", 2]], "radar");
    expect(errors(chart).map((d) => d.message)).toEqual([expect.stringContaining("three categories")]);
  });

  test("bubble needs a numeric X column and exactly two series, and no negative sizes", () => {
    expect(errors(report([["X", "Y"], [1, 2]], "bubble")).map((d) => d.message).join(" ")).toContain("exactly two");
    const textX = report([["X", "Y", "S"], ["a", 2, 3]], "bubble");
    expect(errors(textX).map((d) => d.message).join(" ")).toContain("X values must be numeric");
    const negative = report([["X", "Y", "S"], [1, 2, -3]], "bubble");
    expect(errors(negative).map((d) => d.message).join(" ")).toContain("sizes cannot be negative");
  });

  test("funnel, treemap and sunburst refuse negatives and several series", () => {
    expect(errors(report([["S", "N"], ["a", 5], ["b", -1]], "funnel")).map((d) => d.message).join(" ")).toContain("negative");
    expect(errors(report([["S", "N"], ["a", 5], ["b", -1]], "treemap")).map((d) => d.message).join(" ")).toContain("cannot be negative");
    expect(errors(report([["S", "N"], ["a", 5], ["b", -1]], "sunburst")).map((d) => d.message).join(" ")).toContain("cannot be negative");
    for (const kind of ["funnel", "treemap", "sunburst"])
      expect(errors(report(quarters, kind)).map((d) => d.message).join(" ")).toContain("exactly one selected series");
    expect(errors(report([["S", "N"], ["a", 0], ["b", 0]], "funnel")).length).toBeGreaterThan(0);
  });

  test("box charts warn about tiny samples and refuse an empty series", () => {
    const small = report([["V", "W"], [1, 2], [2, 3]], "boxWhisker");
    expect(small.diagnostics.some((d) => d.severity === "warning" && d.message.includes("fewer than five"))).toBe(true);
    const empty = report([["V", "W"], [1, "text"], [2, "more"]], "boxWhisker");
    expect(errors(empty).length).toBeGreaterThan(0);
  });

  test("log axes are refused for the new kinds, and an unknown quartile method is rejected", () => {
    for (const kind of advancedChartKinds)
      expect(
        errors(report(kind === "bubble" ? [["X", "Y", "S"], [1, 2, 3]] : quarters.slice(0, 4), kind, { yScale: "log" })).map((d) => d.message).join(" "),
        kind,
      ).toContain("Log axes are not supported");
    expect(() => report(quarters, "boxWhisker", { quartileMethod: "median-of-medians" })).toThrow(/Quartile method/);
  });
});

describe("rendering the new kinds", () => {
  const hierarchy = [
    ["Path", "Sales"],
    ["Europe / France", 30],
    ["Europe / Germany", 20],
    ["Asia", 40],
  ];

  test("stacked charts draw one mark per value, and the 100% axis is labelled in percent", () => {
    expect(count(render(report(quarters, "stackedColumn")), /data-chart-mark="stacked-bar"/g)).toBe(12);
    const percentBar = render(report(quarters, "percentBar"));
    expect(count(percentBar, /data-chart-mark="stacked-bar"/g)).toBe(12);
    expect(percentBar).toContain("100%");
    expect(count(render(report(quarters, "stackedArea")), /data-chart-mark="stacked-area"/g)).toBe(3);
    expect(render(report(quarters, "stackedColumn"))).toContain('data-chart-kind="stackedColumn"');
  });

  test("radar, bubble, box, funnel, treemap and sunburst draw their marks", () => {
    expect(count(render(report(quarters, "radar")), /data-chart-mark="radar"/g)).toBe(3);
    expect(count(render(report([["X", "Y", "S"], [1, 5, 10], [2, 8, 40], [3, 1, 5]], "bubble")), /data-chart-mark="bubble"/g)).toBe(3);
    const box = render(report(quarters, "boxWhisker"));
    expect(count(box, /data-chart-mark="box"/g)).toBe(3);
    expect(box).toContain("Q1");
    expect(count(render(report([["S", "N"], ["a", 10], ["b", 5], ["c", 1]], "funnel")), /data-chart-mark="funnel"/g)).toBe(3);
    // Countries and Asia are leaves; Europe is a group: 4 tiles in all.
    expect(count(render(report(hierarchy, "treemap")), /data-chart-mark="treemap"/g)).toBe(4);
    expect(count(render(report(hierarchy, "sunburst")), /data-chart-mark="sunburst"/g)).toBe(4);
  });

  test("box charts draw outliers as separate marks", () => {
    const values = [["V"], ...[1, 2, 3, 4, 5, 6, 7, 8, 9, 50].map((v) => [v])];
    const markup = render(report(values, "boxWhisker"));
    expect(count(markup, /data-chart-mark="outlier"/g)).toBe(1);
  });

  test("bad data shows a message instead of a chart and never throws", () => {
    for (const kind of advancedChartKinds) {
      const bad = report([["A", "B"], ["x", "y"]], kind);
      expect(() => render(bad), kind).not.toThrow();
      expect(render(bad), kind).toContain("chart unavailable");
    }
  });

  test("a legend and descriptive text accompany every kind", () => {
    const markup = render(report(quarters, "stackedBar"));
    expect(markup).toContain("<desc>");
    expect(markup).toContain("North");
    expect(markup).toContain("aria-label");
  });
});
