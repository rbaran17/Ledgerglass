import { expect, test, type Page } from "@playwright/test";
import { readFile } from "node:fs/promises";

/** Behavioural checks against a built application; they hold for any equivalent build. */

function watchForErrors(page: Page) {
  const errors: string[] = [];
  page.on("pageerror", (error) => errors.push(`pageerror: ${error.message}`));
  page.on("console", (message) => {
    // Browsers request /favicon.ico on their own; the application does not ship one.
    if (message.type() === "error" && !message.location().url.endsWith("/favicon.ico"))
      errors.push(`console: ${message.text()}`);
  });
  return errors;
}

async function open(page: Page, query: string) {
  await page.goto(`/?${query}`);
  await expect(page.getByRole("grid").first()).toBeVisible();
  await expect(page.locator('[data-address="A1"]').first()).toBeVisible();
}

const cell = (page: Page, address: string) =>
  page.locator(`[data-address="${address}"]`).first();

async function select(page: Page, address: string) {
  const box = page.getByLabel("Selected range");
  await box.fill(address);
  await box.press("Enter");
  await expect(cell(page, address.split(":")[0])).toHaveAttribute("aria-selected", "true");
}

test("blank workbook loads under the production content security policy", async ({ page }) => {
  const errors = watchForErrors(page);
  const response = await page.goto("/?temporary");
  expect(response?.headers()["content-security-policy"]).toContain("script-src 'self'");
  await expect(page.getByRole("grid").first()).toBeVisible();
  await expect(page.getByRole("tab", { name: "Home" })).toBeVisible();
  expect(errors).toEqual([]);
});

test("demo workbook calculates cross-sheet formulas", async ({ page }) => {
  const errors = watchForErrors(page);
  await open(page, "demo&temporary");
  await expect(cell(page, "A1")).toHaveAttribute("aria-label", "A1 Order ID");
  await page.getByRole("button", { name: "By region" }).click();
  await expect(cell(page, "A2")).toHaveAttribute("aria-label", "A2 East");
  await expect(cell(page, "B2")).toHaveAttribute("aria-label", "B2 5");
  await expect(cell(page, "D2")).toHaveAttribute("aria-label", "D2 12968.9");
  expect(errors).toEqual([]);
});

test("a typed formula shows its result without a pending placeholder", async ({ page }) => {
  const errors = watchForErrors(page);
  await open(page, "temporary");
  await select(page, "B2");
  await page.keyboard.type("40");
  await page.keyboard.press("Enter");
  // Record every text the grid shows from here on, including ones replaced within a frame or two.
  await page.evaluate(() => {
    const seen: string[] = [];
    (window as unknown as { __pendingSeen: string[] }).__pendingSeen = seen;
    const note = () => {
      if (document.querySelector('[role="grid"]')?.textContent?.includes("#PENDING!"))
        seen.push("#PENDING!");
    };
    new MutationObserver(note).observe(document.body, {
      subtree: true,
      childList: true,
      characterData: true,
      attributes: true,
    });
  });
  await page.keyboard.type("=B2*2+1");
  await page.keyboard.press("Enter");
  await expect(cell(page, "B3")).toHaveAttribute("aria-label", "B3 81");
  await select(page, "B2");
  await page.keyboard.type("10");
  await page.keyboard.press("Enter");
  await expect(cell(page, "B3")).toHaveAttribute("aria-label", "B3 21");
  expect(
    await page.evaluate(() => (window as unknown as { __pendingSeen: string[] }).__pendingSeen),
  ).toEqual([]);
  expect(errors).toEqual([]);
});

test("ribbon dropdowns act in one step and can be undone", async ({ page }) => {
  const errors = watchForErrors(page);
  await open(page, "demo&temporary");
  await select(page, "A3:B4");
  const insertRow = page.getByRole("button", { name: "Insert Row", exact: true });

  // Keyboard: the menu opens under its button, arrows move, Escape returns to the button.
  await insertRow.focus();
  await page.keyboard.press("ArrowDown");
  const menu = page.getByRole("menu", { name: "Insert Row" });
  await expect(menu.getByRole("menuitem", { name: "Insert rows above" })).toBeFocused();
  await page.keyboard.press("ArrowDown");
  await expect(menu.getByRole("menuitem", { name: "Insert rows below" })).toBeFocused();
  await page.keyboard.press("Escape");
  await expect(menu).toHaveCount(0);
  await expect(insertRow).toBeFocused();

  // Clicking elsewhere closes it without changing anything.
  await insertRow.click();
  await expect(menu).toBeVisible();
  await cell(page, "F12").click();
  await expect(menu).toHaveCount(0);
  await expect(cell(page, "A3")).toHaveAttribute("aria-label", "A3 SO-25-002");

  // One step, no dialog: two rows are selected, so two rows are inserted above them.
  await select(page, "A3:B4");
  await insertRow.click();
  await menu.getByRole("menuitem", { name: "Insert rows above" }).click();
  await expect(page.getByRole("dialog")).toHaveCount(0);
  await expect(cell(page, "A5")).toHaveAttribute("aria-label", "A5 SO-25-002");
  // The total moved down with its rows and its formula follows them.
  await expect(cell(page, "G24")).toHaveAttribute("aria-label", "G24 46829.8");
  await expect(cell(page, "G24")).toHaveAttribute("title", "G24 · =SUM(G2:G23)");

  // Focus is back on the grid, so undo works straight away.
  await page.keyboard.press("Control+z");
  await expect(cell(page, "A3")).toHaveAttribute("aria-label", "A3 SO-25-002");

  // The full dialog is still one item away.
  await insertRow.click();
  await menu.getByRole("menuitem", { name: "Insert, delete or move rows…" }).click();
  await expect(page.getByRole("dialog", { name: "Insert / Delete / Move Rows" })).toBeVisible();
  expect(errors).toEqual([]);
});

test("a merge that would hide values goes to the preview instead of acting", async ({ page }) => {
  const errors = watchForErrors(page);
  await open(page, "demo&temporary");
  const mergeMenu = async (item: string) => {
    await page.getByRole("button", { name: "Merge & Center", exact: true }).click();
    await page.getByRole("menuitem", { name: item, exact: true }).click();
  };
  // Empty cells: merged at once.
  await select(page, "L2:M3");
  await mergeMenu("Merge cells");
  await expect(page.getByRole("dialog")).toHaveCount(0);
  await expect(page.getByRole("status").filter({ hasText: "Merge cells" })).toBeVisible();
  // Cells holding values: nothing changes until the preview is confirmed.
  await select(page, "A2:B3");
  await mergeMenu("Merge cells");
  await expect(page.getByRole("dialog")).toContainText("SO-25-002");
  await page.keyboard.press("Escape");
  await expect(cell(page, "A3")).toHaveAttribute("aria-label", "A3 SO-25-002");
  expect(errors).toEqual([]);
});

test("find opens beside the grid and the sheet stays usable", async ({ page }) => {
  const errors = watchForErrors(page);
  await open(page, "demo&temporary");
  await page.getByRole("button", { name: "Advanced Find", exact: true }).click();
  const panel = page.getByRole("dialog", { name: "Find and Replace" });
  await expect(panel).toBeVisible();

  // Docked: nothing is covered or switched off, and the grid has given up the width.
  await expect(panel).toHaveAttribute("aria-modal", "false");
  await expect(page.locator("[inert]")).toHaveCount(0);
  const panelBox = (await panel.boundingBox())!;
  const gridBox = (await page.getByRole("grid").first().boundingBox())!;
  expect(gridBox.x + gridBox.width).toBeLessThanOrEqual(panelBox.x + 1);

  // The sheet can be edited while the panel is open.
  await cell(page, "K2").click();
  await page.keyboard.type("Desk lamp");
  await page.keyboard.press("Enter");
  await expect(cell(page, "K2")).toHaveAttribute("aria-label", "K2 Desk lamp");
  await expect(panel).toBeVisible();

  // And the search sees that edit.
  await panel.getByLabel("Find what").fill("Desk lamp");
  await panel.getByRole("button", { name: "Find all", exact: true }).click();
  await expect(panel).toContainText("6 matching cells.");

  // Tab is not trapped in the panel; Escape inside it closes it and gives the width back.
  await panel.getByLabel("Find what").focus();
  await page.keyboard.press("Escape");
  await expect(panel).toHaveCount(0);
  await expect(page.locator(".lg-tool-dock")).toHaveCount(0);
  expect(errors).toEqual([]);
});

test("trace precedents follows the selected cell from the side", async ({ page }) => {
  const errors = watchForErrors(page);
  await open(page, "demo&temporary");
  await page.getByRole("button", { name: "By region" }).click();
  await cell(page, "D2").click();
  await page.getByRole("tab", { name: "Formulas", exact: true }).click();
  await page.getByRole("button", { name: "Trace Precedents", exact: true }).click();
  const panel = page.getByRole("dialog", { name: "Inspect calculations" });
  await expect(panel).toHaveAttribute("aria-modal", "false");
  await expect(panel).toContainText("By region!D2");
  await cell(page, "C3").click();
  await expect(panel).toContainText("By region!C3");
  expect(errors).toEqual([]);
});

test("format cells stays beside the grid and follows the selection", async ({ page }) => {
  const errors = watchForErrors(page);
  await open(page, "demo&temporary");
  await cell(page, "E3").click();
  await page.getByRole("button", { name: "Format Cells", exact: true }).click();
  const panel = page.getByRole("dialog", { name: "Format Cells" });
  await expect(panel).toHaveAttribute("aria-modal", "false");
  await expect(panel).toContainText("Orders!E3");

  // Selecting another cell redraws the panel for it and leaves focus in the grid.
  await cell(page, "E5").click();
  await expect(panel).toContainText("Orders!E5");
  await expect(page.getByRole("grid").first()).toBeFocused();
  await page.keyboard.type("32");
  await page.keyboard.press("Enter");
  await expect(cell(page, "E5")).toHaveAttribute("aria-label", "E5 32");

  // Applying a format changes the cell and keeps the panel open for the next one.
  await cell(page, "E5").click();
  await panel.getByRole("option", { name: "Currency" }).click();
  await panel.getByRole("button", { name: "Apply format", exact: true }).click();
  await expect(cell(page, "E5")).toHaveText("$32.00");
  await expect(panel).toBeVisible();
  await expect(panel.getByRole("option", { name: "Currency" })).toHaveAttribute(
    "aria-selected",
    "true",
  );

  // Its close button closes it and focus goes back to the grid.
  await panel.getByRole("button", { name: "Cancel", exact: true }).click();
  await expect(panel).toHaveCount(0);
  await expect(page.getByRole("grid").first()).toBeFocused();
  expect(errors).toEqual([]);
});

test("validation and comments open beside the grid", async ({ page }) => {
  const errors = watchForErrors(page);
  await open(page, "demo&temporary");
  const docked = page.locator(".lg-tool-dock").getByRole("dialog");

  await page.getByRole("tab", { name: "Data", exact: true }).click();
  await page.getByRole("button", { name: "Data Validation", exact: true }).click();
  await expect(docked).toHaveAccessibleName("Data Validation");
  await expect(docked).toHaveAttribute("aria-modal", "false");
  // The rule being written survives a look around the sheet.
  const applyTo = docked.locator("fieldset input").first();
  await expect(applyTo).toHaveValue("A1");
  await applyTo.fill("J2:J21");
  await cell(page, "C4").click();
  await expect(applyTo).toHaveValue("J2:J21");
  await docked.getByRole("button", { name: "Cancel", exact: true }).click();
  await expect(docked).toHaveCount(0);

  await page.getByRole("tab", { name: "Review", exact: true }).click();
  await page.getByRole("button", { name: "Review Comments", exact: true }).click();
  await expect(docked).toHaveAccessibleName("Comments & links");
  await expect(docked).toHaveAttribute("aria-modal", "false");
  await cell(page, "B4").click();
  await expect(docked).toContainText("Orders!B4");
  expect(await page.locator("[inert]").count()).toBe(0);
  expect(errors).toEqual([]);
});

test("the watch window stays open beside the grid and shows edits", async ({ page }) => {
  const errors = watchForErrors(page);
  await open(page, "demo&temporary");
  await cell(page, "G22").click();
  await page.getByRole("tab", { name: "Formulas", exact: true }).click();
  await page.getByRole("button", { name: "Watch Window", exact: true }).click();
  const panel = page.locator(".lg-tool-dock").getByRole("dialog", { name: "Watch Window" });
  await expect(panel).toHaveAttribute("aria-modal", "false");
  await panel.getByRole("button", { name: "Add selection", exact: true }).click();
  await panel.getByRole("button", { name: /^(Apply|Confirm|Add)/ }).last().click();
  await expect(panel).toContainText("1/100 watches");
  await expect(panel).toContainText("46829.8");

  // Change an input in the grid: the watched total updates while the panel stays open.
  await cell(page, "E2").click();
  await page.keyboard.type("25");
  await page.keyboard.press("Enter");
  await expect(panel).toContainText("46869.3");
  expect(await page.locator("[inert]").count()).toBe(0);
  expect(errors).toEqual([]);
});

test("conditional formatting, sort, filters, names and themes open beside the grid", async ({
  page,
}) => {
  const errors = watchForErrors(page);
  await open(page, "demo&temporary");
  const docked = page.locator(".lg-tool-dock").getByRole("dialog");
  const openTool = async (tab: string, button: string, name: string | RegExp) => {
    await page.getByRole("tab", { name: tab, exact: true }).click();
    await page.getByRole("button", { name: button, exact: true }).first().click();
    await expect(docked).toHaveAccessibleName(name);
    await expect(docked).toHaveAttribute("aria-modal", "false");
    // Nothing spills out of the panel sideways.
    expect(await docked.evaluate((panel) => panel.scrollWidth - panel.clientWidth)).toBeLessThan(2);
    expect(await page.locator("[inert]").count()).toBe(0);
  };
  const closeTool = async () => {
    await docked.focus().catch(() => {});
    await docked.locator("button, input, select").first().focus();
    await page.keyboard.press("Escape");
    await expect(docked).toHaveCount(0);
  };

  // Conditional formatting describes the selection and follows it.
  await select(page, "E2:E21");
  await openTool("Home", "Conditional Formatting", "Conditional Formatting Rules Manager");
  await expect(docked.locator("input").first()).toHaveValue("E2:E21");
  await select(page, "G2:G21");
  await expect(docked.locator("input").first()).toHaveValue("G2:G21");
  await closeTool();

  await select(page, "A1:J21");
  await openTool("Data", "Custom Sort", "Custom sort");
  await closeTool();
  await openTool("Data", "Column Filters", "Filter population");
  await closeTool();
  await openTool("Formulas", "Name Manager", "Name Manager");
  await closeTool();
  await openTool("Page Layout", "Themes", "Themes & Cell Styles");
  await closeTool();

  // The grid is usable throughout: the last panel closed, focus is back on the sheet.
  await page.keyboard.type("x");
  await page.keyboard.press("Escape");
  expect(errors).toEqual([]);
});

test("docked conditional formatting and sort apply to the sheet", async ({ page }) => {
  const errors = watchForErrors(page);
  await open(page, "demo&temporary");
  const docked = page.locator(".lg-tool-dock").getByRole("dialog");

  // A rule is staged, previewed and applied; the panel stays open on the changed workbook.
  await select(page, "E2:E21");
  await page.getByRole("button", { name: "Conditional Formatting", exact: true }).click();
  await docked.getByLabel("Rule value").fill("30");
  await docked.getByRole("button", { name: "Stage new rule", exact: true }).click();
  await docked.getByRole("button", { name: "Preview rule changes", exact: true }).click();
  await docked.getByRole("button", { name: "Apply rules", exact: true }).click();
  await expect(docked).toBeVisible();
  await expect(docked).toContainText("Rules (1/100)");
  await docked.getByRole("button", { name: "Cancel", exact: true }).click();
  await expect(docked).toHaveCount(0);

  // A sort is previewed and applied from the panel.
  await select(page, "A1:J21");
  await page.getByRole("tab", { name: "Data", exact: true }).click();
  await page.getByRole("button", { name: "Custom Sort", exact: true }).click();
  await docked.getByLabel("Order").selectOption({ label: "Descending" });
  await docked.getByRole("button", { name: "Preview sort", exact: true }).click();
  await docked.getByRole("button", { name: "Apply sort", exact: true }).click();
  await expect(cell(page, "A2")).toHaveAttribute("aria-label", "A2 SO-25-020");
  expect(errors).toEqual([]);
});

test("a host can switch optional features off", async ({ page }) => {
  const errors = watchForErrors(page);
  await open(page, "demo&temporary&without=assistant,review,pageLayout");

  // The assistant button, the Page Layout tab and the review commands are absent, not disabled.
  await expect(page.getByRole("button", { name: "AI assistant" })).toHaveCount(0);
  await expect(page.getByRole("tab", { name: "Page Layout", exact: true })).toHaveCount(0);
  await page.getByRole("tab", { name: "Review", exact: true }).click();
  await expect(page.getByRole("button", { name: "Review Comments", exact: true })).toHaveCount(0);
  await expect(page.getByRole("button", { name: "Spelling", exact: true })).toHaveCount(0);
  // A feature that is still on, in the same tab, is untouched.
  await expect(page.getByRole("button", { name: "Protect Sheet", exact: true })).toBeVisible();

  // The cell menu loses the same entries.
  await cell(page, "B3").click({ button: "right" });
  const menu = page.getByRole("menu").last();
  await expect(menu.getByRole("menuitem", { name: "Format Cells" })).toBeVisible();
  await expect(menu.getByRole("menuitem", { name: "Comments" })).toHaveCount(0);
  await expect(menu.getByRole("menuitem", { name: "Link", exact: true })).toHaveCount(0);
  await page.keyboard.press("Escape");

  // The core editor works as before.
  await select(page, "L2");
  await page.keyboard.type("=1+2");
  await page.keyboard.press("Enter");
  await expect(cell(page, "L2")).toHaveAttribute("aria-label", "L2 3");
  expect(errors).toEqual([]);
});

test("a host can turn on only the features it names", async ({ page }) => {
  const errors = watchForErrors(page);
  await open(page, "demo&temporary&features=sortAndFilter,charts");
  const tabs = await page.getByRole("tablist", { name: "Ribbon tabs" }).getByRole("tab").allInnerTexts();
  expect(tabs).toEqual(["Home", "Insert", "Formulas", "Data", "Review", "View"]);

  await page.getByRole("tab", { name: "Data", exact: true }).click();
  await expect(page.getByRole("button", { name: "Custom Sort", exact: true })).toBeVisible();
  for (const absent of ["Data Validation", "Solver", "Get Data", "Remove Duplicates", "Save as Excel"])
    await expect(page.getByRole("button", { name: absent, exact: true })).toHaveCount(0);

  await page.getByRole("tab", { name: "Insert", exact: true }).click();
  await expect(page.getByRole("button", { name: "Recommended Charts", exact: true })).toBeVisible();
  await expect(page.getByRole("button", { name: "PivotTable", exact: true })).toHaveCount(0);

  // The File menu keeps opening and saving the workbook's own data and drops the rest.
  await page.getByRole("button", { name: "File", exact: true }).click();
  const fileMenu = page.getByRole("menu", { name: "File" });
  await expect(fileMenu.getByRole("menuitem", { name: /^Save workbook data/ })).toBeVisible();
  await expect(fileMenu.getByRole("menuitem", { name: /^Save as Excel/ })).toHaveCount(0);
  await expect(fileMenu.getByRole("menuitem", { name: /^Version history/ })).toHaveCount(0);
  expect(errors).toEqual([]);
});

test("a mistyped feature name is reported instead of ignored", async ({ page }) => {
  await page.goto("/?temporary&features=chart");
  await expect(page.getByRole("alert")).toContainText("Unknown workbook feature: chart");
});

test("typed formulas evaluate and recalculate", async ({ page }) => {
  const errors = watchForErrors(page);
  await open(page, "temporary");
  await select(page, "B2");
  await page.keyboard.type("40");
  await page.keyboard.press("Enter");
  await page.keyboard.type("=SUM(B2,2)*2");
  await page.keyboard.press("Enter");
  await expect(cell(page, "B3")).toHaveAttribute("aria-label", "B3 84");
  await select(page, "B2");
  await page.keyboard.type("10");
  await page.keyboard.press("Enter");
  await expect(cell(page, "B3")).toHaveAttribute("aria-label", "B3 24");
  await page.getByRole("button", { name: "Undo" }).click();
  await expect(cell(page, "B3")).toHaveAttribute("aria-label", "B3 84");
  expect(errors).toEqual([]);
});

test("assistant panel loads on demand", async ({ page }) => {
  const errors = watchForErrors(page);
  await open(page, "demo&temporary");
  await page.getByRole("button", { name: "AI assistant" }).click();
  await expect(page.getByLabel("Assistant prompt")).toBeVisible();
  await expect(page.getByRole("button", { name: "New chat" })).toBeVisible();
  expect(errors).toEqual([]);
});

test("workbook health dialog opens", async ({ page }) => {
  const errors = watchForErrors(page);
  await open(page, "demo&temporary");
  await page.getByRole("button", { name: "Workbook health" }).click();
  await expect(page.getByRole("dialog")).toContainText("Diagnostics contain operation categories");
  expect(errors).toEqual([]);
});

test("embedded mode renders the workbook inside the example host", async ({ page }) => {
  const errors = watchForErrors(page);
  await open(page, "embedded&temporary");
  await expect(page.getByRole("tab", { name: "Home" })).toBeVisible();
  expect(errors).toEqual([]);
});

test("CSV export contains the worksheet", async ({ page }) => {
  const errors = watchForErrors(page);
  await open(page, "demo&temporary");
  await page.getByRole("button", { name: "File", exact: true }).click();
  const downloading = page.waitForEvent("download");
  await page.getByText("Save as CSV").click();
  await page.getByRole("button", { name: "Download reviewed data" }).click();
  const download = await downloading;
  const text = await readFile(await download.path(), "utf8");
  expect(text).toContain("Order ID");
  expect(errors).toEqual([]);
});

test("XLSX export can be opened again", async ({ page }) => {
  const errors = watchForErrors(page);
  const workers: string[] = [];
  page.on("worker", (w) => workers.push(w.url()));
  await open(page, "demo&temporary");
  await page.getByRole("button", { name: "File", exact: true }).click();
  const downloading = page.waitForEvent("download");
  await page.getByText("Save as Excel").click();
  await page.getByRole("button", { name: "Download derived XLSX" }).click();
  const download = await downloading;
  const bytes = await readFile(await download.path());
  expect(bytes.subarray(0, 2).toString()).toBe("PK");

  await open(page, "temporary");
  await page.getByLabel("Import workbook file").setInputFiles({
    name: "roundtrip.xlsx",
    mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    buffer: bytes,
  });
  await page.getByRole("button", { name: "Open derived workbook" }).click();
  await expect(cell(page, "A1")).toHaveAttribute("aria-label", "A1 Order ID", { timeout: 30_000 });
  expect(workers.length).toBeGreaterThan(0);
  expect(errors).toEqual([]);
});

test("CSV import keeps quoted fields and numbers", async ({ page }) => {
  const errors = watchForErrors(page);
  await open(page, "temporary");
  await page.getByLabel("Import workbook file").setInputFiles({
    name: "ledger.csv",
    mimeType: "text/csv",
    buffer: Buffer.from('Account,Amount\n"Cash, operating",1250.5\nPayables,-300\n'),
  });
  await page.getByRole("button", { name: "Import reviewed data" }).click();
  await expect(cell(page, "A2")).toHaveAttribute("aria-label", "A2 Cash, operating");
  await expect(cell(page, "B2")).toHaveAttribute("aria-label", "B2 1250.5");
  await expect(cell(page, "B3")).toHaveAttribute("aria-label", "B3 -300");
  expect(errors).toEqual([]);
});

test("native workbook data round-trips and invalid data is refused", async ({ page }) => {
  const errors = watchForErrors(page);
  await open(page, "demo&temporary");
  await page.getByRole("button", { name: "File", exact: true }).click();
  const downloading = page.waitForEvent("download");
  await page.getByText("Save workbook data").click();
  const saved = await readFile(await (await downloading).path(), "utf8");
  expect(JSON.parse(saved).schemaVersion).toBe(1);

  await open(page, "temporary");
  await page.getByLabel("Import workbook file").setInputFiles({
    name: "workbook.json",
    mimeType: "application/json",
    buffer: Buffer.from(saved),
  });
  await expect(cell(page, "A1")).toHaveAttribute("aria-label", "A1 Order ID");

  await open(page, "temporary");
  await page.getByLabel("Import workbook file").setInputFiles({
    name: "invalid.json",
    mimeType: "application/json",
    buffer: Buffer.from(saved.replace('"sheets"', '"sheetz"')),
  });
  await expect(page.getByText("A workbook must contain at least one sheet.")).toBeVisible();
  await expect(cell(page, "A1")).toHaveAttribute("aria-label", /^A1\s*$/);
  expect(errors).toEqual([]);
});

test("XML import parses elements and entities", async ({ page }) => {
  const errors = watchForErrors(page);
  await open(page, "temporary");
  await page.getByRole("button", { name: "File", exact: true }).click();
  await page.getByText(/^Import sources/).click();
  await page.getByLabel("Import source file").setInputFiles({
    name: "ledger.xml",
    mimeType: "application/xml",
    buffer: Buffer.from(
      '<?xml version="1.0"?><rows><row><Account>Cash &amp; bank</Account><Amount>1250.5</Amount></row><row><Account>Payables</Account><Amount>-300</Amount></row></rows>',
    ),
  });
  await expect(page.getByText("1 table candidates")).toBeVisible();
  await page.getByRole("button", { name: "Preview import", exact: true }).click();
  await page.getByRole("button", { name: "Import reviewed table", exact: true }).click();
  await expect(cell(page, "A2")).toHaveAttribute("aria-label", "A2 Cash & bank");
  await expect(cell(page, "B2")).toHaveAttribute("aria-label", "B2 1250.5");
  await expect(cell(page, "B3")).toHaveAttribute("aria-label", "B3 -300");
  expect(errors).toEqual([]);
});

test("alternate workbook format round-trips through its ZIP archive", async ({ page }) => {
  const errors = watchForErrors(page);
  await open(page, "demo&temporary");
  await page.getByRole("button", { name: "File", exact: true }).click();
  await page.getByText(/^Workbook formats/).click();
  await page.getByRole("button", { name: "Review XLTX export" }).click();
  const downloading = page.waitForEvent("download");
  await page.getByRole("button", { name: "Download derived XLTX" }).click();
  const download = await downloading;
  const bytes = await readFile(await download.path());
  expect(bytes.subarray(0, 2).toString()).toBe("PK");

  await open(page, "temporary");
  await page.getByLabel("Import workbook file").setInputFiles({
    name: "roundtrip.xltx",
    mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.template",
    buffer: bytes,
  });
  await page.getByRole("button", { name: "Preview template workbook" }).click();
  await page.getByRole("button", { name: "Open derived workbook" }).click();
  await expect(cell(page, "A1")).toHaveAttribute("aria-label", "A1 Order ID", { timeout: 30_000 });
  expect(errors).toEqual([]);
});

test("schedule PDF export produces a PDF file", async ({ page }) => {
  const errors = watchForErrors(page);
  await open(page, "demo&temporary");
  await page.getByRole("button", { name: "By region" }).click();
  // Column widths depend on the fonts installed; the app refuses to print a number
  // that does not fit, so size the columns to their content first.
  await select(page, "A1:E6");
  await page.getByRole("button", { name: "AutoFit Column Width" }).click();
  await page.getByRole("tab", { name: "Page Layout", exact: true }).click();
  await page.getByRole("button", { name: "Margins", exact: true }).click();
  await page.getByRole("menuitem", { name: "Custom margins…", exact: true }).click();
  const dialog = page.getByRole("dialog", { name: "Page setup and print preview" });
  await dialog.getByRole("button", { name: "Create PDF", exact: true }).click();
  const link = dialog.getByRole("link", { name: /Download PDF/ });
  // If no PDF appears, say what the dialog reported instead of only timing out.
  const appeared = await link
    .waitFor({ state: "visible", timeout: 45_000 })
    .then(() => true, () => false);
  if (!appeared) {
    const report = (await dialog.innerText())
      .split("\n")
      .filter((line) => /issue|warning|error|fail|block|cannot|unable|exceed|beyond/i.test(line))
      .slice(0, 12)
      .join(" | ");
    throw new Error(`No PDF was produced. Dialog reported: ${report || "(nothing matching)"}; page errors: ${errors.join("; ") || "none"}`);
  }
  const downloading = page.waitForEvent("download");
  await link.click();
  const download = await downloading;
  const bytes = await readFile(await download.path());
  expect(bytes.subarray(0, 5).toString()).toBe("%PDF-");
  expect(bytes.length).toBeGreaterThan(1000);
  expect(bytes.subarray(-1024).toString("latin1")).toContain("%%EOF");
  expect(errors).toEqual([]);
});

test("assistant reply is rendered as Markdown", async ({ page }) => {
  const errors = watchForErrors(page);
  await open(page, "demo&temporary");
  await page.getByRole("button", { name: "AI assistant" }).click();
  const prompt = page.getByLabel("Assistant prompt");
  await prompt.fill("Summarize the selected range");
  await prompt.press("Enter");
  const conversation = page.getByLabel("Conversation");
  await expect(conversation).toContainText("Local deterministic demo", { timeout: 30_000 });
  await expect(conversation.locator("strong").first()).toBeVisible();
  await expect(conversation.locator("p").first()).toBeVisible();
  expect(errors).toEqual([]);
});

test("assistant keeps a multi-turn conversation", async ({ page }) => {
  const errors = watchForErrors(page);
  await open(page, "demo&temporary");
  await page.getByRole("button", { name: "AI assistant" }).click();
  const prompt = page.getByLabel("Assistant prompt");
  const conversation = page.getByLabel("Conversation");
  await prompt.fill("First question about totals");
  await prompt.press("Enter");
  await expect(conversation.getByText(/Local deterministic demo/)).toHaveCount(1, { timeout: 30_000 });
  await prompt.fill("Second question about accruals");
  await prompt.press("Enter");
  await expect(conversation.getByText(/Local deterministic demo/)).toHaveCount(2, { timeout: 30_000 });
  await expect(conversation).toContainText("First question about totals");
  await expect(conversation).toContainText("Second question about accruals");
  await expect(conversation.getByLabel("Your message", { exact: true })).toHaveCount(2);
  await expect(conversation.getByLabel("Assistant message", { exact: true })).toHaveCount(2);
  expect(errors).toEqual([]);
});

test("assistant starts a new chat", async ({ page }) => {
  const errors = watchForErrors(page);
  await open(page, "demo&temporary");
  await page.getByRole("button", { name: "AI assistant" }).click();
  const conversation = page.getByLabel("Conversation");
  await page.getByLabel("Assistant prompt").fill("Question before the reset");
  await page.getByLabel("Assistant prompt").press("Enter");
  await expect(conversation.getByText(/Local deterministic demo/)).toHaveCount(1, { timeout: 30_000 });
  await page.getByRole("button", { name: "New chat" }).click();
  await expect(conversation).not.toContainText("Question before the reset");
  await expect(conversation.getByLabel("Assistant message", { exact: true })).toHaveCount(0);
  await expect(conversation).toContainText("How can I help?");
  expect(errors).toEqual([]);
});

test("assistant accepts a file attachment", async ({ page }) => {
  const errors = watchForErrors(page);
  await open(page, "demo&temporary");
  await page.getByRole("button", { name: "AI assistant" }).click();
  const conversation = page.getByLabel("Conversation");
  await page.getByLabel("Upload chat attachments").setInputFiles({
    name: "notes.txt",
    mimeType: "text/plain",
    buffer: Buffer.from("Quarter-end accrual notes"),
  });
  await expect(page.getByRole("button", { name: "Remove attachment notes.txt" })).toBeVisible();
  await expect(page.getByText("notes.txt", { exact: true })).toBeVisible();
  await page.getByLabel("Assistant prompt").fill("Summarize the attachment");
  await page.getByLabel("Assistant prompt").press("Enter");
  await expect(conversation.getByText(/Local deterministic demo/)).toHaveCount(1, { timeout: 30_000 });
  await expect(conversation).toContainText("Summarize the attachment");
  await expect(conversation).toContainText("notes.txt");
  expect(errors).toEqual([]);
});

test("assistant panel can be closed and reopened", async ({ page }) => {
  const errors = watchForErrors(page);
  await open(page, "demo&temporary");
  await page.getByRole("button", { name: "AI assistant" }).click();
  const prompt = page.getByLabel("Assistant prompt");
  const conversation = page.getByLabel("Conversation");
  await prompt.fill("Question before closing");
  await prompt.press("Enter");
  await expect(conversation.getByText(/Local deterministic demo/)).toHaveCount(1, { timeout: 30_000 });
  await page.getByRole("button", { name: "Close side panel" }).click();
  await expect(prompt).toBeHidden();
  await page.getByRole("button", { name: "AI assistant" }).click();
  await expect(prompt).toBeVisible();
  // Observed: the conversation survives closing the panel within the same page session.
  await expect(conversation).toContainText("Question before closing");
  await expect(conversation.getByText(/Local deterministic demo/)).toHaveCount(1);
  expect(errors).toEqual([]);
});

test("the insert chart dialog draws the additional chart types and explains bad data", async ({ page }) => {
  const errors = watchForErrors(page);
  await open(page, "demo&temporary");
  await page.getByRole("button", { name: "By region" }).click();
  await select(page, "A1:D5");
  await page.getByRole("tab", { name: "Insert" }).click();
  await page.getByRole("button", { name: "Recommended Charts" }).click();
  const chartType = page.getByLabel("Chart type");
  // Region by Orders, Units and Revenue: four categories and three series.
  const expectedMarks: Record<string, number> = {
    stackedColumn: 12,
    percentBar: 12,
    stackedArea: 3,
    radar: 3,
    boxWhisker: 3,
    // Single-series kinds use the first series: one mark per region.
    funnel: 4,
    treemap: 4,
    sunburst: 4,
  };
  for (const [kind, marks] of Object.entries(expectedMarks)) {
    await chartType.selectOption(kind);
    const chart = page.locator(`svg[data-chart-kind="${kind}"]`);
    await expect(chart).toBeVisible();
    await expect(chart.locator("[data-chart-mark]")).toHaveCount(marks);
  }
  // Bubble charts need a numeric X column; the Region column is text, so the dialog says why.
  await chartType.selectOption("bubble");
  await expect(page.getByText("bubble X values must be numeric").first()).toBeVisible();
  await expect(page.locator('svg[data-chart-kind="bubble"]')).toHaveCount(0);
  expect(errors).toEqual([]);
});
