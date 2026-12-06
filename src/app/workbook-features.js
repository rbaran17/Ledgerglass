/**
 * Optional parts of the editor that a host application can switch off.
 *
 * Everything is on unless the host says otherwise. The core of the editor (the grid, editing,
 * formulas, formatting, number formats, rows, columns and sheets, find and replace, names, freeze
 * panes, zoom, undo and opening or saving the workbook's own data) is not a feature and cannot be
 * switched off.
 *
 * A feature that is off is absent, not disabled: its commands are left out of the ribbon, the File
 * menu and the cell menu, its keyboard shortcuts do nothing, and its dialogs and panels cannot be
 * opened by any route. Workbook content that depends on it (a chart, a validation rule) is kept
 * and still shown; only the tools to create or change it are removed.
 *
 * This module imports nothing, so it loads in Node as well as the browser.
 */

/**
 * For each feature: what a host sees (`title`, `description`) and what it controls.
 * - `commands`: ribbon, File menu and cell menu entries, by their English label. `"Tab:Label"`
 *   limits an entry to one ribbon tab.
 * - `modes`: the dialogs and docked tools it owns (the editor's dialog modes).
 * - `panels`: the side panels it owns.
 */
const featureDefinitions = {
  assistant: {
    title: "AI assistant",
    description:
      "The assistant side panel and its buttons. Without it no assistant adapter is called.",
    commands: ["AI Assistant", "AI assistant", "Ask AI Assistant"],
    panels: ["assistant"],
  },
  audit: {
    title: "Audit tools",
    description:
      "Audit checks, pattern checks, the aging schedule, risk screening, mark reviewed and the audit example workbook.",
    commands: [
      "Audit Checks",
      "Audit checks",
      "Pattern Checks",
      "Aging Schedule",
      "Risk Screening",
      "Mark Reviewed",
      "Mark reviewed",
      "Open audit example",
    ],
    modes: ["patterns", "aging", "materiality"],
    panels: ["checks"],
  },
  charts: {
    title: "Charts",
    description: "Inserting and editing charts.",
    commands: ["Recommended Charts"],
    modes: ["chart"],
  },
  pictures: {
    title: "Pictures and shapes",
    description: "Inserting and editing pictures and shapes.",
    commands: ["Pictures", "Shapes"],
    modes: ["picture", "shape"],
  },
  pivotTables: {
    title: "PivotTables",
    description: "Creating PivotTables and exploring their cells.",
    commands: ["PivotTable"],
    modes: ["pivot", "pivotExplore"],
  },
  tables: {
    title: "Tables",
    description: "Structured tables, Format as Table and table queries.",
    commands: ["Table", "Format as Table", "From Table / Range"],
    modes: ["table", "query"],
  },
  conditionalFormatting: {
    title: "Conditional formatting",
    description: "The conditional formatting rules manager.",
    commands: ["Conditional Formatting"],
    modes: ["conditional"],
  },
  dataValidation: {
    title: "Data validation",
    description:
      "Creating and editing validation rules. Existing rules are still enforced.",
    commands: ["Data Validation"],
    modes: ["validation"],
  },
  sortAndFilter: {
    title: "Sort and filter",
    description: "Custom sort, quick sorts, column filters and the filter bar.",
    commands: [
      "Sort & Filter",
      "Column Filters",
      "Custom Sort",
      "Sort A to Z",
      "Sort Z to A",
      "Sort ascending view",
      "Sort descending view",
      "Clear Sort",
      "Filter",
    ],
    modes: ["sort", "populationFilter"],
  },
  dataPreparation: {
    title: "Data preparation",
    description:
      "Append and join, transformation recipes, remove duplicates, text to columns, text clean-up, and clean and reshape.",
    commands: [
      "Append / Join",
      "Transformation Recipes",
      "Remove Duplicates",
      "Text to Columns",
      "Clean up text",
      "Clean & Reshape",
    ],
    modes: [
      "combinePopulations",
      "transformationRecipes",
      "duplicates",
      "textToColumns",
      "textCleanup",
      "fieldTransform",
    ],
  },
  connections: {
    title: "External data and links",
    description:
      "Get Data, connections and refresh, import sources and links to other workbooks.",
    commands: [
      "Get Data",
      "Connections & Refresh",
      "Workbook Links",
      "Import sources",
    ],
    modes: ["importSources", "externalSources", "workbookLinks"],
  },
  dataModel: {
    title: "Data model",
    description: "The relational data model and its DAX measures.",
    commands: ["Data Model"],
    modes: ["dataModel"],
  },
  analysis: {
    title: "Analysis tools",
    description:
      "Scenarios, data tables, Goal Seek, Solver, data analysis, and consolidation and subtotals.",
    commands: [
      "Scenario Manager",
      "Data Table",
      "Goal Seek",
      "Solver",
      "Data Analysis",
      "Consolidate / Subtotals",
    ],
    modes: [
      "scenarios",
      "dataTable",
      "goalSeek",
      "solver",
      "statistics",
      "consolidation",
    ],
  },
  formulaAuditing: {
    title: "Formula auditing",
    description:
      "Trace precedents and dependents, the watch window, evaluate formula, the compatibility report and calculation options.",
    commands: [
      "Trace Precedents",
      "Trace Dependents",
      "Watch Window",
      "Evaluate Formula",
      "Compatibility",
      "Calculation Options",
    ],
    modes: [
      "tracePrecedents",
      "traceDependents",
      "formulaWatches",
      "evaluateFormula",
      "functionCompatibility",
      "calculation",
    ],
  },
  extensions: {
    title: "Add-ins and automation",
    description:
      "Add-ins and custom functions, and the automation and scripts review.",
    commands: ["Add-ins & Functions", "Automation & Scripts"],
    modes: ["extensions", "automation"],
  },
  review: {
    title: "Review tools",
    description:
      "Comments, hyperlinks, spelling, workbook comparison and the change history panel.",
    commands: [
      "Spelling",
      "Review Comments",
      "Comments",
      "Hyperlink",
      "Link",
      "Compare Workbooks",
      "Show Changes",
      "Change history",
    ],
    modes: ["spelling", "comments", "hyperlink", "workbookComparison"],
    panels: ["history"],
  },
  protection: {
    title: "Sheet protection",
    description:
      "Protecting and unprotecting a sheet. An existing protection still applies.",
    commands: ["Protect Sheet"],
    modes: ["protection"],
  },
  pageLayout: {
    title: "Page layout and printing",
    description:
      "Themes, margins, orientation, paper size, print area and titles, page breaks, fit to page, print preview and PDF.",
    commands: [
      "Themes",
      "Margins",
      "Orientation",
      "Size",
      "Print Area",
      "Print Titles",
      "Page Breaks",
      "Fit to Page",
      "Page Layout",
      "Page Layout:Gridlines",
      "Page Layout:Headings",
    ],
    modes: [
      "themes",
      "margins",
      "orientation",
      "size",
      "printArea",
      "printTitles",
      "pageBreaks",
      "fit",
      "pageLayout",
    ],
  },
  fileExchange: {
    title: "Excel and CSV exchange",
    description:
      "Opening another workbook file, Save as Excel, CSV export, report outputs and format conversion. Saving the workbook's own data is always available.",
    commands: [
      "Open Workbook",
      "Save as Excel",
      "Save as CSV",
      "Export CSV",
      "Report Outputs",
      "Original XLSX and compatibility",
      "Workbook formats",
    ],
    modes: ["xlsxSource", "workbookFormats", "reportOutputs"],
  },
  versions: {
    title: "Versions and properties",
    description: "Version history, templates and workbook properties.",
    commands: [
      "Version history",
      "New from current template",
      "Workbook properties",
    ],
    modes: ["versions", "template", "workbookProperties"],
  },
};

/** The features a host can switch off: name, title and description. */
const workbookFeatures = Object.freeze(
  Object.fromEntries(
    Object.entries(featureDefinitions).map(([name, { title, description }]) => [
      name,
      Object.freeze({ title, description }),
    ]),
  ),
);
const featureNames = Object.freeze(Object.keys(featureDefinitions));

/**
 * Works out which features are on.
 *
 * @param features  Nothing: every feature is on. An array of names: only those are on. An object
 *   of `name: boolean`: features set to `false` are off and the rest are on.
 * @returns the names that are on, in the order of `workbookFeatureNames`.
 * @throws TypeError for a name that is not a feature, so a typing mistake is not silently ignored.
 */
function resolveEnabledWorkbookFeatures(features) {
  if (features === undefined || features === null) return [...featureNames];
  const isList = Array.isArray(features);
  if (!isList && typeof features !== "object")
    throw new TypeError(
      "features must be an array of feature names or an object of name: boolean.",
    );
  const named = isList ? features : Object.keys(features);
  const unknown = named.filter((name) => !featureNames.includes(name));
  if (unknown.length)
    throw new TypeError(
      `Unknown workbook feature${unknown.length === 1 ? "" : "s"}: ${unknown.join(", ")}. Known features: ${featureNames.join(", ")}.`,
    );
  return isList
    ? featureNames.filter((name) => features.includes(name))
    : featureNames.filter((name) => features[name] !== false);
}

const everythingEnabledGate = Object.freeze({
  enabledFeatures: featureNames,
  isEnabled: () => true,
  allowsMode: () => true,
  allowsPanel: () => true,
  hidesCommand: () => false,
});

/**
 * Builds the checks the editor uses for one `features` value.
 *
 * `hidesCommand(label, tabName, translate)` takes the label as the ribbon shows it. Ribbon labels
 * are translated before they reach this check, so pass the same `translate` function the ribbon
 * uses; File menu and cell menu labels are in English and need none.
 */
function createWorkbookFeatureGate(features) {
  const enabledFeatures = resolveEnabledWorkbookFeatures(features);
  if (enabledFeatures.length === featureNames.length)
    return everythingEnabledGate;
  const enabled = new Set(enabledFeatures),
    blockedModes = new Set(),
    blockedPanels = new Set(),
    hiddenCommands = [];
  for (const name of featureNames) {
    if (enabled.has(name)) continue;
    const definition = featureDefinitions[name];
    for (const mode of definition.modes ?? []) blockedModes.add(mode);
    for (const panel of definition.panels ?? []) blockedPanels.add(panel);
    for (const command of definition.commands ?? []) {
      const separator = command.indexOf(":");
      hiddenCommands.push(
        separator > 0
          ? {
              tab: command.slice(0, separator),
              label: command.slice(separator + 1),
            }
          : { tab: undefined, label: command },
      );
    }
  }
  const translatedLabels = new WeakMap();
  const labelsFor = (translate) => {
    if (!translate) return hiddenCommands;
    let labels = translatedLabels.get(translate);
    if (!labels) {
      labels = hiddenCommands.map(({ tab, label }) => ({
        tab,
        label: translate(label),
      }));
      translatedLabels.set(translate, labels);
    }
    return labels;
  };
  const matches = (candidates, shownLabel, tabName) =>
    candidates.some(
      ({ tab, label }) =>
        (tab === undefined || tab === tabName) &&
        // A File menu entry is read as its title followed by its description.
        (shownLabel === label || shownLabel.startsWith(`${label} `)),
    );
  return Object.freeze({
    enabledFeatures: Object.freeze(enabledFeatures),
    isEnabled: (name) => enabled.has(name),
    allowsMode: (mode) => !blockedModes.has(mode),
    allowsPanel: (panel) => !blockedPanels.has(panel),
    hidesCommand: (shownLabel, tabName, translate) =>
      typeof shownLabel === "string" &&
      (matches(hiddenCommands, shownLabel, tabName) ||
        (!!translate && matches(labelsFor(translate), shownLabel, tabName))),
  });
}

export {
  createWorkbookFeatureGate,
  featureNames as workbookFeatureNames,
  resolveEnabledWorkbookFeatures,
  workbookFeatures,
};
