import { describe, expect, test } from "vitest";
import {
  createWorkbookFeatureGate,
  resolveEnabledWorkbookFeatures,
  workbookFeatureNames,
  workbookFeatures,
} from "../../src/app/workbook-features.js";

describe("which features are on", () => {
  test("everything, when the host says nothing", () => {
    expect(resolveEnabledWorkbookFeatures()).toEqual([...workbookFeatureNames]);
    expect(resolveEnabledWorkbookFeatures(null)).toEqual([
      ...workbookFeatureNames,
    ]);
  });

  test("only the ones named, for an array", () => {
    expect(resolveEnabledWorkbookFeatures(["tables", "charts"])).toEqual([
      "charts",
      "tables",
    ]);
    expect(resolveEnabledWorkbookFeatures([])).toEqual([]);
  });

  test("all but the ones set to false, for an object", () => {
    const enabled = resolveEnabledWorkbookFeatures({
      assistant: false,
      audit: false,
    });
    expect(enabled).not.toContain("assistant");
    expect(enabled).not.toContain("audit");
    expect(enabled).toHaveLength(workbookFeatureNames.length - 2);
    // true and undefined both leave a feature on.
    expect(
      resolveEnabledWorkbookFeatures({ charts: true, tables: undefined }),
    ).toEqual([...workbookFeatureNames]);
  });

  test("a mistyped name is refused, naming it and the valid names", () => {
    expect(() => resolveEnabledWorkbookFeatures(["chart"])).toThrow(
      /Unknown workbook feature: chart\. Known features: .*charts/,
    );
    expect(() => resolveEnabledWorkbookFeatures({ pivots: false })).toThrow(
      TypeError,
    );
    expect(() => resolveEnabledWorkbookFeatures("charts")).toThrow(TypeError);
  });

  test("every feature has a title and a description for integrators", () => {
    for (const name of workbookFeatureNames) {
      expect(workbookFeatures[name].title).toMatch(/\S/);
      expect(workbookFeatures[name].description).toMatch(/\S/);
    }
  });
});

describe("what a switched-off feature removes", () => {
  const gate = createWorkbookFeatureGate({
    review: false,
    pageLayout: false,
    assistant: false,
  });

  test("its dialogs and panels cannot be opened", () => {
    expect(gate.allowsMode("comments")).toBe(false);
    expect(gate.allowsMode("margins")).toBe(false);
    expect(gate.allowsPanel("assistant")).toBe(false);
    expect(gate.allowsPanel("history")).toBe(false);
    // Other features and the core are untouched.
    expect(gate.allowsMode("chart")).toBe(true);
    expect(gate.allowsMode("search")).toBe(true);
    expect(gate.allowsMode("numberFormat")).toBe(true);
    expect(gate.allowsPanel("checks")).toBe(true);
  });

  test("its commands are hidden, including File menu entries read with their description", () => {
    expect(gate.hidesCommand("Review Comments", "Review")).toBe(true);
    expect(gate.hidesCommand("Comments")).toBe(true);
    expect(gate.hidesCommand("Margins", "Page Layout")).toBe(true);
    expect(gate.hidesCommand("Bold", "Home")).toBe(false);
    expect(gate.hidesCommand("Font size", "Home")).toBe(false);
    const versionsOff = createWorkbookFeatureGate({ versions: false });
    expect(versionsOff.hidesCommand("Version history Restore points")).toBe(
      true,
    );
    expect(versionsOff.hidesCommand("Save workbook data Native JSON")).toBe(
      false,
    );
  });

  test("a command tied to one tab is only hidden there", () => {
    expect(gate.hidesCommand("Gridlines", "Page Layout")).toBe(true);
    expect(gate.hidesCommand("Gridlines", "View")).toBe(false);
  });

  test("translated ribbon labels are matched through the ribbon's own translation", () => {
    const toFrench = (label) => ({ Margins: "Marges" })[label] ?? label;
    expect(gate.hidesCommand("Marges", "Page Layout", toFrench)).toBe(true);
    expect(gate.hidesCommand("Marges", "Page Layout")).toBe(false);
  });

  test("with everything on, nothing is hidden or blocked", () => {
    const open = createWorkbookFeatureGate();
    expect(open.hidesCommand("Review Comments", "Review")).toBe(false);
    expect(open.allowsMode("comments")).toBe(true);
    expect(open.allowsPanel("assistant")).toBe(true);
  });

  test("no dialog or panel belongs to two features", () => {
    const owners = new Map();
    for (const name of workbookFeatureNames) {
      const only = createWorkbookFeatureGate(
        Object.fromEntries([[name, false]]),
      );
      for (const mode of [
        "comments",
        "hyperlink",
        "chart",
        "picture",
        "shape",
        "pivot",
        "table",
        "query",
        "conditional",
        "validation",
        "sort",
        "populationFilter",
        "themes",
        "margins",
        "dataModel",
        "solver",
        "goalSeek",
        "tracePrecedents",
        "formulaWatches",
        "extensions",
        "automation",
        "protection",
        "versions",
        "xlsxSource",
        "importSources",
        "patterns",
      ])
        if (!only.allowsMode(mode)) {
          expect(owners.get(mode) ?? name).toBe(name);
          owners.set(mode, name);
        }
    }
    expect(owners.size).toBe(26);
  });
});
