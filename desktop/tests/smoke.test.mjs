// Starts the desktop shell and checks what a user and a security reviewer would check:
// the editor appears, a file from the system reaches it, and the page is confined.
import assert from "node:assert/strict";
import { mkdtemp, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { dirname, join, resolve } from "node:path";
import { after, before, test } from "node:test";
import { fileURLToPath } from "node:url";
import { _electron } from "playwright-core";

const desktopRoot = resolve(dirname(fileURLToPath(import.meta.url)), "..");
// Set LEDGERGLASS_DESKTOP_EXECUTABLE to test a packaged application instead of the source.
const packagedExecutable = process.env.LEDGERGLASS_DESKTOP_EXECUTABLE;
let workDir, electronApp, page;
const pageErrors = [];

before(async () => {
  workDir = await mkdtemp(join(tmpdir(), "ledgerglass-desktop-"));
  const csvPath = join(workDir, "open-me.csv");
  await writeFile(csvPath, "Item,Qty,Price\nWidget,4,2.5\nGadget,7,10\n");
  electronApp = await _electron.launch({
    cwd: desktopRoot,
    timeout: 90_000,
    // Puts the main process's own messages in the failure report if it does not start.
    env: { ...process.env, ELECTRON_ENABLE_LOGGING: "1" },
    ...(packagedExecutable ? { executablePath: packagedExecutable } : {}),
    args: [
      // Chromium refuses its sandbox for the root user that CI containers run as.
      ...(process.platform === "linux" ? ["--no-sandbox"] : []),
      `--user-data-dir=${join(workDir, "profile")}`,
      ...(packagedExecutable ? [] : ["."]),
      csvPath,
    ],
  });
  // Links to the web open in the system browser; keep the test from starting one.
  await electronApp.evaluate(({ shell }) => {
    shell.openExternal = async () => {};
  });
  page = await electronApp.firstWindow();
  page.on("pageerror", (error) => pageErrors.push(String(error)));
  await page.waitForLoadState("load");
});

after(async () => {
  await electronApp?.close();
  await rm(workDir, { recursive: true, force: true, maxRetries: 5 });
});

test("the editor opens from the private application address", async () => {
  assert.equal(page.url(), "app://ledgerglass/index.html");
  await page.getByRole("button", { name: "Wrap Text" }).first().waitFor();
  assert.deepEqual(pageErrors, []);
});

test("a file passed by the system reaches the editor's import review", async () => {
  const dialog = page.getByRole("dialog").filter({ hasText: "Delimiter" });
  await dialog.waitFor({ timeout: 20000 });
  await page.getByText("Widget").first().waitFor();
});

test("the page has no Node or Electron access", async () => {
  assert.deepEqual(
    await page.evaluate(() => [
      typeof globalThis.require,
      typeof globalThis.process,
      typeof globalThis.module,
    ]),
    ["undefined", "undefined", "undefined"],
  );
});

test("responses carry the content security policy and refuse paths outside the application", async () => {
  const result = await page.evaluate(async () => {
    const status = (path) =>
      fetch(`app://ledgerglass/${path}`).then((response) => response.status);
    const index = await fetch("app://ledgerglass/index.html");
    return {
      policy: index.headers.get("content-security-policy"),
      encodedTraversal: await status("..%2F..%2Fpackage.json"),
      dotTraversal: await status("%2e%2e/main.cjs"),
      hiddenFile: await status(".env"),
      unknownOpenToken: await status("__open/not-a-token"),
      outside: await fetch("https://example.com/").then(
        () => "reached",
        () => "blocked",
      ),
    };
  });
  assert.match(result.policy, /default-src 'self'/);
  assert.match(result.policy, /connect-src 'self'/);
  assert.equal(result.encodedTraversal, 400);
  assert.equal(result.dotTraversal, 404);
  assert.equal(result.hiddenFile, 400);
  assert.equal(result.unknownOpenToken, 404);
  assert.equal(result.outside, "blocked");
});

test("the window cannot be navigated away, and only the print preview window may open", async () => {
  await page.evaluate(() => {
    location.href = "https://example.invalid/";
  });
  await page.waitForTimeout(500);
  assert.equal(page.url(), "app://ledgerglass/index.html");
  const before = electronApp.windows().length;
  const opened = await page.evaluate(() => {
    const preview = window.open("", "_blank");
    const outside = window.open("https://example.invalid/");
    preview?.close();
    return [preview !== null, outside !== null];
  });
  assert.deepEqual(opened, [true, false]);
  assert.ok(electronApp.windows().length <= before + 1);
});

test("the page can store workbooks in the application's own profile", async () => {
  assert.equal(
    await page.evaluate(() => {
      localStorage.setItem("desktop-smoke", "kept");
      return localStorage.getItem("desktop-smoke");
    }),
    "kept",
  );
});
