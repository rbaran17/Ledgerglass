// Starts the desktop shell and checks what a user and a security reviewer would check:
// the editor appears, a file from the system reaches it, and the page is confined.
import assert from "node:assert/strict";
import { spawn } from "node:child_process";
import { mkdtemp, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { dirname, join, resolve } from "node:path";
import { after, before, test } from "node:test";
import { fileURLToPath } from "node:url";
import { _electron, chromium } from "playwright-core";

const desktopRoot = resolve(dirname(fileURLToPath(import.meta.url)), "..");
// Set LEDGERGLASS_DESKTOP_EXECUTABLE to test a packaged application instead of the source.
const packagedExecutable = process.env.LEDGERGLASS_DESKTOP_EXECUTABLE;
let workDir, page, countWindows, closeApplication;
const pageErrors = [];

/** From source: the test driver starts Electron itself and can reach the main process. */
async function startFromSource(applicationArguments) {
  const electronApp = await _electron.launch({
    cwd: desktopRoot,
    timeout: 90_000,
    args: [
      ...applicationArguments.slice(0, -1),
      ".",
      applicationArguments.at(-1),
    ],
  });
  // Links to the web open in the system browser; keep the test from starting one.
  await electronApp.evaluate(({ shell }) => {
    shell.openExternal = async () => {};
  });
  countWindows = () => electronApp.windows().length;
  closeApplication = () => electronApp.close();
  return electronApp.firstWindow();
}

/**
 * Packaged: started the way a user starts it, then observed through the browser debugging port.
 * The main process is out of reach here, so the checks that would open the system browser are
 * left to the run from source.
 */
async function startPackaged(applicationArguments) {
  const child = spawn(
    packagedExecutable,
    ["--remote-debugging-port=0", ...applicationArguments],
    { stdio: ["ignore", "pipe", "pipe"] },
  );
  let output = "";
  const endpoint = await new Promise((found, failed) => {
    const timer = setTimeout(
      () => failed(Error(`The application did not start.\n${output}`)),
      60_000,
    );
    const read = (chunk) => {
      output += chunk;
      const match = /DevTools listening on (ws:\/\/\S+)/.exec(output);
      if (match) (clearTimeout(timer), found(match[1]));
    };
    child.stdout.on("data", read);
    child.stderr.on("data", read);
    child.once("exit", (code) => {
      clearTimeout(timer);
      failed(Error(`The application exited with ${code}.\n${output}`));
    });
  });
  closeApplication = async () => {
    child.kill();
    await new Promise((done) =>
      child.exitCode === null ? child.once("exit", done) : done(),
    );
  };
  // Shown in the log, so a start that stalls can be told from one with no window.
  const targets = await fetch(
    `http://${new URL(endpoint).host}/json/list`,
  ).then((response) => response.json());
  console.log(
    "Debugging targets:",
    JSON.stringify(targets.map(({ type, url }) => ({ type, url }))),
  );
  const browser = await chromium.connectOverCDP(endpoint, { timeout: 60_000 });
  const context = browser.contexts()[0];
  countWindows = () => context.pages().length;
  const isApplicationPage = (candidate) =>
    candidate.url().startsWith("app://ledgerglass/");
  return (
    context.pages().find(isApplicationPage) ??
    context.waitForEvent("page", { predicate: isApplicationPage })
  );
}

before(async () => {
  workDir = await mkdtemp(join(tmpdir(), "ledgerglass-desktop-"));
  const csvPath = join(workDir, "open-me.csv");
  await writeFile(csvPath, "Item,Qty,Price\nWidget,4,2.5\nGadget,7,10\n");
  const applicationArguments = [
    // Chromium refuses its sandbox for the root user that CI containers run as.
    ...(process.platform === "linux" ? ["--no-sandbox"] : []),
    `--user-data-dir=${join(workDir, "profile")}`,
    csvPath,
  ];
  page = await (packagedExecutable
    ? startPackaged(applicationArguments)
    : startFromSource(applicationArguments));
  page.on("pageerror", (error) => pageErrors.push(String(error)));
  await page.waitForLoadState("load");
});

after(async () => {
  await closeApplication?.();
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

test(
  "the window cannot be navigated away, and only the print preview window may open",
  {
    skip: packagedExecutable
      ? "would open the system browser; checked in the run from source"
      : false,
  },
  async () => {
    await page.evaluate(() => {
      location.href = "https://example.invalid/";
    });
    await page.waitForTimeout(500);
    assert.equal(page.url(), "app://ledgerglass/index.html");
    const before = countWindows();
    const opened = await page.evaluate(() => {
      const preview = window.open("", "_blank");
      const outside = window.open("https://example.invalid/");
      preview?.close();
      return [preview !== null, outside !== null];
    });
    assert.deepEqual(opened, [true, false]);
    assert.ok(countWindows() <= before + 1);
  },
);

test("the page can store workbooks in the application's own profile", async () => {
  assert.equal(
    await page.evaluate(() => {
      localStorage.setItem("desktop-smoke", "kept");
      return localStorage.getItem("desktop-smoke");
    }),
    "kept",
  );
});
