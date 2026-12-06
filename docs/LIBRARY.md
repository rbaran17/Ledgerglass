# Using Ledgerglass as a library

`npm run build:lib` builds an ES module library into `lib/` that a React application can import: the editor component, the workbook model and the assistant protocol.

> The library was rebuilt after the original SDK source was lost. The export names below were chosen for the rebuild, and the original package's exact API was not recovered. TypeScript declarations for everything listed here are in `types/` (hand-written, and checked by `npm run test:types`); the application's internals are untyped JavaScript. The package is not published to a registry (`"private": true`).

> **More of the model is public now.** About 125 further functions (files, worksheets, cells, tables and pivots, rules, calculation) are documented in the [API reference](api/README.md), and the same functions run in Node through [`@ledgerglass/workbook/node`](api/node.md).

## Build

```sh
npm ci
npm run build:lib   # writes lib/ledgerglass.js, lib/ledgerglass.css, code-split chunks and lib/node.js
npm run test:lib    # mounts the built library in a host page and drives it in a browser
```

`lib/` is generated and not committed. The library keeps its dependencies external (React, React DOM, zod, ExcelJS and the others in `package.json`), so the host application installs them and its bundler resolves them. The two workers are bundled into the library as text and started as Blob workers, so the host needs no worker configuration, but its content security policy must allow `worker-src blob:`.

## Mount the editor

```jsx
import {
  AuditWorkbook,
  createBlankWorkbook,
  localDemoAdapter,
} from "@ledgerglass/workbook";
import "@ledgerglass/workbook/style.css";

const workbook = createBlankWorkbook("Budget");

export function Workbook() {
  return (
    <div style={{ height: "80vh" }}>
      <AuditWorkbook
        initialWorkbook={workbook}
        adapter={localDemoAdapter}
        onChange={(next) => console.log("revision", next.revision)}
      />
    </div>
  );
}
```

Give the container a definite height: the editor fills it. With a height of `auto` all the way up (for example an unsized `#root`), the editor sizes itself from its full row count, which can exhaust the browser tab's memory.

| Prop                           | Meaning                                                                                     |
| ------------------------------ | ------------------------------------------------------------------------------------------- |
| `initialWorkbook`              | The workbook to open. Change its `id` to switch documents. Omit for a blank workbook.       |
| `onChange(workbook)`           | Called after each in-memory change. It is not a durable-save acknowledgement.               |
| `onWorkbookLoaded(workbook)`   | Called when a saved or imported workbook has been loaded.                                   |
| `onSelectionChange(selection)` | Called when the selected sheet or range changes.                                            |
| `adapter`                      | The assistant adapter. Defaults to the local demonstration, which calls no model.           |
| `actor`                        | Name recorded against edits. Defaults to `"Preparer"`.                                      |
| `readOnly`                     | Disables editing when `true`.                                                               |
| `persistenceKey`               | Browser storage key for saving the workbook locally. Without it nothing is stored.          |
| `workbookStore`                | Your own store, used in place of browser storage.                                           |
| `features`                     | Which optional parts of the editor are on. See [Choose the features](#choose-the-features). |

`externalSourceAdapter` connects the Data > Connections & Refresh dialog to sources your server offers; see [External data sources](SOURCES.md). The component accepts further props for linked workbooks, consolidation and extensions. They are listed in the parameter list of `MainWorksheetEditor` in `src/app/56-main-worksheet-editor.js`; they work, but they are not documented here because their contracts were not recovered in full.

## Choose the features

A host does not have to offer everything. The `features` prop turns optional parts of the editor on or off. Leave it out and every feature is on.

```jsx
// Only these optional features, on top of the core editor:
<AuditWorkbook features={["tables", "sortAndFilter", "charts"]} />

// Everything except these:
<AuditWorkbook features={{ assistant: false, audit: false, extensions: false }} />

// The core editor alone:
<AuditWorkbook features={[]} />
```

The **core** is always on and is not a feature: the grid, editing, formulas and the function list, formatting and number formats, rows, columns and sheets, find and replace, names, freeze and split panes, zoom, undo, notes, and opening and saving the workbook's own data.

| Name                    | Feature                  | What it covers                                                                                                                                      |
| ----------------------- | ------------------------ | --------------------------------------------------------------------------------------------------------------------------------------------------- |
| `assistant`             | AI assistant             | The assistant side panel and its buttons. Without it no assistant adapter is called.                                                                |
| `audit`                 | Audit tools              | Audit checks, pattern checks, the aging schedule, risk screening, mark reviewed and the audit example workbook.                                     |
| `charts`                | Charts                   | Inserting and editing charts.                                                                                                                       |
| `pictures`              | Pictures and shapes      | Inserting and editing pictures and shapes.                                                                                                          |
| `pivotTables`           | PivotTables              | Creating PivotTables and exploring their cells.                                                                                                     |
| `tables`                | Tables                   | Structured tables, Format as Table and table queries.                                                                                               |
| `conditionalFormatting` | Conditional formatting   | The conditional formatting rules manager.                                                                                                           |
| `dataValidation`        | Data validation          | Creating and editing validation rules. Existing rules are still enforced.                                                                           |
| `sortAndFilter`         | Sort and filter          | Custom sort, quick sorts, column filters and the filter bar.                                                                                        |
| `dataPreparation`       | Data preparation         | Append and join, transformation recipes, remove duplicates, text to columns, text clean-up, and clean and reshape.                                  |
| `connections`           | External data and links  | Get Data, connections and refresh, import sources and links to other workbooks.                                                                     |
| `dataModel`             | Data model               | The relational data model and its DAX measures.                                                                                                     |
| `analysis`              | Analysis tools           | Scenarios, data tables, Goal Seek, Solver, data analysis, and consolidation and subtotals.                                                          |
| `formulaAuditing`       | Formula auditing         | Trace precedents and dependents, the watch window, evaluate formula, the compatibility report and calculation options.                              |
| `extensions`            | Add-ins and automation   | Add-ins and custom functions, and the automation and scripts review.                                                                                |
| `review`                | Review tools             | Comments, hyperlinks, spelling, workbook comparison and the change history panel.                                                                   |
| `protection`            | Sheet protection         | Protecting and unprotecting a sheet. An existing protection still applies.                                                                          |
| `pageLayout`            | Page layout and printing | Themes, margins, orientation, paper size, print area and titles, page breaks, fit to page, print preview and PDF.                                   |
| `fileExchange`          | Excel and CSV exchange   | Opening another workbook file, Save as Excel, CSV export, report outputs and format conversion. Saving the workbook's own data is always available. |
| `versions`              | Versions and properties  | Version history, templates and workbook properties.                                                                                                 |

A feature that is off is **absent, not greyed out**:

- Its commands are left out of the ribbon, the File menu and the cell menu. A ribbon group or tab with nothing left in it is not drawn.
- Its dialogs and panels cannot be opened by any route, including keyboard shortcuts.
- Workbook content that depends on it is kept and still shown. With `charts` off, a workbook's charts still display; with `dataValidation` off, existing rules are still enforced. Only the tools to create or change them are removed.

Two things it does **not** do:

- It does not make the download smaller. The code for a feature that is off is still in the bundle.
- It is not access control. It decides what the interface offers; a workbook opened in the editor is still fully in the browser. Enforce who may see or change data on your server.

A name that is not a feature throws a `TypeError` that lists the valid names, so a typing mistake is not silently ignored. `workbookFeatures` gives each feature's title and description, for building your own settings screen; `resolveEnabledWorkbookFeatures(features)` returns the names a value turns on.

To try a combination without writing a host, open the standalone application with `?features=tables,charts` (only those) or `?without=assistant,audit` (all but those).

## Connect a model

An assistant adapter is an object with a `propose` function:

```js
const adapter = {
  name: "My assistant",
  async propose(prompt, context, signal, request) {
    // context: { workbookId, revision, sheetId, sheetName, range, cells: [{ address, raw, value }] }
    return proposal; // { id, workbookId, revision, explanation, citations, patches }
  },
};
```

`createAgUiAdapter({ url })` is a ready-made adapter for an AG-UI 1.0 agent: it runs the agent for each request and turns the agent's `propose_workbook_changes` tool call into the proposal. See [the agent guide](AGENT-UI.md), section 6.

The editor validates whatever comes back against the approved selection and current revision before showing it for review. `createHttpAdapter` covers the common case of asking your own server:

```js
import { createHttpAdapter } from "@ledgerglass/workbook";

const adapter = createHttpAdapter({ endpoint: "/api/workbook-assistant" });
```

It POSTs `{ prompt, context, request }` as JSON and expects a proposal as the JSON reply. Authenticate the user and authorize the workbook on that server, and keep provider keys there.

## Use the model without the interface

```js
import {
  createBlankWorkbook,
  getWorkbookCalculation,
  applyCellPatchTransaction,
} from "@ledgerglass/workbook";

const workbook = createBlankWorkbook("Model only");
const sheet = workbook.sheets[0];
const edited = applyCellPatchTransaction(
  workbook,
  [{ sheetId: sheet.id, address: "A1", cell: { raw: "=6*7" } }],
  "Script",
  "Set a formula",
);
getWorkbookCalculation(edited).calculator.getTypedValue(sheet.id, "A1"); // { type: "number", value: 42 }
```

The library entry also loads the editor and its stylesheet, so it is for browser bundles. In Node, import the same functions from [`@ledgerglass/workbook/node`](api/node.md), which leaves the interface out and adds file helpers that take a path.

## Exports

| Export                                                                                                                                                                               | Kind               |
| ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ | ------------------ |
| `AuditWorkbook`                                                                                                                                                                      | React component    |
| `localDemoAdapter`, `createHttpAdapter`                                                                                                                                              | Assistant adapters |
| `createBlankWorkbook`, `normalizeWorkbookInput`, `getWorkbookCalculation`, `applyCellPatchTransaction`, `buildCanonicalWorkbookSnapshot`, `shiftFormulaReferences`, `workbookLimits` | Workbook model     |
| `buildAssistantSelectionContext`, `resolveAssistantSelection`, `validateAssistantFormula`, `validateAssistantProposal`                                                               | Assistant protocol |
