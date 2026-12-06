// Starts the desktop shell and checks what a user and a security reviewer would check:
// the editor appears, a file from the system reaches it, and the page is confined.
import assert from "node:assert/strict";
import { spawn } from "node:child_process";
import { mkdtemp, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { dirname, join, resolve } from "node:path";
import { after, before, test } from "node:test";
import { fileURLToPath } from "node:url";
import { _electron } from "playwright-core";

const desktopRoot = resolve(dirname(fileURLToPath(import.meta.url)), "..");
// Set LEDGERGLASS_DESKTOP_EXECUTABLE to test a packaged application instead of the source.
const packagedExecutable = process.env.LEDGERGLASS_DESKTOP_EXECUTABLE;
let workDir, page, evaluateInPage, countWindows, closeApplication;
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
  page = await electronApp.firstWindow();
  page.on("pageerror", (error) => pageErrors.push(String(error)));
  await page.waitForLoadState("load");
  evaluateInPage = (pageFunction) => page.evaluate(pageFunction);
}

/**
 * Packaged: started the way a user starts it, then questioned over the page's own debugging
 * socket. No browser driver attaches to the application: on Windows a driver's attach to the
 * packaged executable sometimes never completed, although the page was up. The main process is
 * out of reach here, so the checks that would open the system browser are left to the run from
 * source.
 */
async function startPackaged(applicationArguments) {
  const child = spawn(
    packagedExecutable,
    [
      "--remote-debugging-port=0",
      // A window on a build machine with nobody at it counts as covered; keep its page running.
      "--disable-backgrounding-occluded-windows",
      "--disable-renderer-backgrounding",
      "--disable-background-timer-throttling",
      "--disable-features=CalculateNativeWinOcclusion",
      ...applicationArguments,
    ],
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
  let socket;
  closeApplication = async () => {
    socket?.close();
    child.kill();
    await new Promise((done) =>
      child.exitCode === null ? child.once("exit", done) : done(),
    );
  };

  // Wait for the application's page to be listed, then open its own socket.
  const listAddress = `http://${new URL(endpoint).host}/json/list`;
  let target;
  for (let attempt = 0; !target && attempt < 120; attempt++) {
    const targets = await fetch(listAddress).then((response) =>
      response.json(),
    );
    target = targets.find(
      ({ type, url }) =>
        type === "page" && url.startsWith("app://ledgerglass/"),
    );
    target || (await new Promise((done) => setTimeout(done, 250)));
  }
  assert.ok(
    target,
    `No application page among the debugging targets.\n${output}`,
  );
  console.log("Debugging target:", target.url);
  socket = new WebSocket(target.webSocketDebuggerUrl);
  await new Promise((opened, failed) => {
    socket.addEventListener("open", opened, { once: true });
    socket.addEventListener(
      "error",
      () => failed(Error("Debugging socket failed.")),
      {
        once: true,
      },
    );
  });
  const pending = new Map();
  let lastId = 0;
  socket.addEventListener("message", ({ data }) => {
    const message = JSON.parse(data);
    if (message.method === "Runtime.exceptionThrown")
      pageErrors.push(
        message.params.exceptionDetails.exception?.description ??
          message.params.exceptionDetails.text,
      );
    const waiting = pending.get(message.id);
    if (!waiting) return;
    pending.delete(message.id);
    message.error
      ? waiting.failed(Error(message.error.message))
      : waiting.done(message.result);
  });
  const send = (method, params = {}) =>
    new Promise((done, failed) => {
      const id = ++lastId;
      const timer = setTimeout(() => {
        pending.delete(id);
        failed(Error(`The page did not answer ${method} within 30 seconds.`));
      }, 30_000);
      pending.set(id, {
        done: (result) => (clearTimeout(timer), done(result)),
        failed: (error) => (clearTimeout(timer), failed(error)),
      });
      socket.send(JSON.stringify({ id, method, params }));
    });
  await send("Runtime.enable");
  evaluateInPage = async (pageFunction) => {
    const { result, exceptionDetails } = await send("Runtime.evaluate", {
      expression: `(${pageFunction})()`,
      awaitPromise: true,
      returnByValue: true,
    });
    if (exceptionDetails)
      throw Error(
        exceptionDetails.exception?.description ?? exceptionDetails.text,
      );
    return result.value;
  };
  countWindows = () => 1;
}

/** Repeats a check in the page until it holds. */
async function waitInPage(pageFunction, description, timeoutMs = 30_000) {
  const deadline = Date.now() + timeoutMs;
  for (;;) {
    if (await evaluateInPage(pageFunction)) return;
    if (Date.now() > deadline)
      assert.fail(`Timed out waiting for ${description}.`);
    await new Promise((done) => setTimeout(done, 200));
  }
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
  await (packagedExecutable
    ? startPackaged(applicationArguments)
    : startFromSource(applicationArguments));
});

after(async () => {
  await closeApplication?.();
  await rm(workDir, { recursive: true, force: true, maxRetries: 5 });
});

test("the editor opens from the private application address", async () => {
  assert.equal(
    await evaluateInPage(() => location.href),
    "app://ledgerglass/index.html",
  );
  await waitInPage(
    () => !!document.querySelector('button[aria-label="Wrap Text"]'),
    "the editor's ribbon",
  );
  assert.deepEqual(pageErrors, []);
});

test("a file passed by the system reaches the editor's import review", async () => {
  await waitInPage(
    () =>
      [...document.querySelectorAll('[role="dialog"]')].some(
        (dialog) =>
          dialog.textContent.includes("Delimiter") &&
          dialog.textContent.includes("Widget"),
      ),
    "the import review showing the file's rows",
  );
});

test("the page has no Node or Electron access", async () => {
  assert.deepEqual(
    await evaluateInPage(() => [
      typeof globalThis.require,
      typeof globalThis.process,
      typeof globalThis.module,
    ]),
    ["undefined", "undefined", "undefined"],
  );
});

test("responses carry the content security policy and refuse paths outside the application", async () => {
  const result = await evaluateInPage(async () => {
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
    await evaluateInPage(() => {
      localStorage.setItem("desktop-smoke", "kept");
      return localStorage.getItem("desktop-smoke");
    }),
    "kept",
  );
});
