/**
 * Ledgerglass desktop shell.
 *
 * Shows the same built web application as the hosted and single-file versions, in its own window.
 * The page gets no Node or Electron access: it is served from a private `app://` address with the
 * content security policy the container server uses, in a sandboxed renderer with no preload script.
 *
 * CommonJS on purpose: the scheme below must be registered before the application is ready, and a
 * CommonJS entry point is guaranteed to have run by then.
 */
const {
  app,
  BrowserWindow,
  dialog,
  Menu,
  protocol,
  session,
  shell,
} = require("electron");
const { randomUUID } = require("node:crypto");
const { readFile, stat } = require("node:fs/promises");
const { basename, extname, join, resolve, sep } = require("node:path");

const APP_SCHEME = "app";
const APP_HOST = "ledgerglass";
const APP_ORIGIN = `${APP_SCHEME}://${APP_HOST}`;
const PROJECT_URL = "https://github.com/rbaran17/Ledgerglass";
const webRoot = join(__dirname, "web");

/** File types the editor's own "Open" command accepts and the desktop shell hands over. */
const OPENABLE_EXTENSIONS = [".xlsx", ".xlsm", ".csv", ".tsv", ".json"];
/** Largest file handed to the editor from the system; the editor applies its own limits after. */
const MAX_OPEN_BYTES = 256 * 1024 * 1024;

const CONTENT_TYPES = {
  ".html": "text/html; charset=utf-8",
  ".js": "text/javascript; charset=utf-8",
  ".mjs": "text/javascript; charset=utf-8",
  ".css": "text/css; charset=utf-8",
  ".json": "application/json; charset=utf-8",
  ".svg": "image/svg+xml",
  ".png": "image/png",
  ".jpg": "image/jpeg",
  ".gif": "image/gif",
  ".ico": "image/x-icon",
  ".woff": "font/woff",
  ".woff2": "font/woff2",
  ".wasm": "application/wasm",
  ".txt": "text/plain; charset=utf-8",
  ".map": "application/json; charset=utf-8",
};

/** The policy of deploy/server.mjs with no extra connection origins and no framing. */
const CONTENT_SECURITY_POLICY = [
  "default-src 'self'",
  "script-src 'self'",
  "style-src 'self' 'unsafe-inline'",
  "img-src 'self' data: blob:",
  "font-src 'self' data:",
  "worker-src 'self' blob:",
  "frame-src 'self' blob:",
  "connect-src 'self'",
  "object-src 'none'",
  "base-uri 'none'",
  "form-action 'self'",
  "frame-ancestors 'none'",
].join("; ");

const SECURITY_HEADERS = {
  "Content-Security-Policy": CONTENT_SECURITY_POLICY,
  "X-Content-Type-Options": "nosniff",
  "Referrer-Policy": "no-referrer",
  "Permissions-Policy": "camera=(), microphone=(), geolocation=()",
  "Cross-Origin-Opener-Policy": "same-origin",
  "Cache-Control": "no-store",
};

/** What the page may ask the system for. Everything else is refused. */
const ALLOWED_PERMISSIONS = new Set([
  "clipboard-read",
  "clipboard-sanitized-write",
  "fullscreen",
]);

// Must run before the application is ready: makes app:// behave like https:// for the page.
protocol.registerSchemesAsPrivileged([
  {
    scheme: APP_SCHEME,
    privileges: {
      standard: true,
      secure: true,
      supportFetchAPI: true,
      codeCache: true,
    },
  },
]);

/** Files the system asked to open, waiting for the page to fetch them once. token -> path */
const pendingOpenFiles = new Map();
/** Paths received before the application was ready (macOS sends them early). */
const earlyOpenPaths = [];

function textResponse(status, text) {
  return new Response(text, {
    status,
    headers: {
      ...SECURITY_HEADERS,
      "Content-Type": "text/plain; charset=utf-8",
    },
  });
}

async function serveOpenFile(token) {
  const filePath = pendingOpenFiles.get(token);
  // One use only: the address stops working as soon as the page has asked for it.
  pendingOpenFiles.delete(token);
  if (!filePath) return textResponse(404, "Not found.");
  try {
    return new Response(await readFile(filePath), {
      status: 200,
      headers: {
        ...SECURITY_HEADERS,
        "Content-Type": "application/octet-stream",
      },
    });
  } catch {
    return textResponse(404, "Not found.");
  }
}

async function serveApplication(request) {
  if (request.method !== "GET" && request.method !== "HEAD")
    return textResponse(405, "Method not allowed.");
  let url;
  try {
    url = new URL(request.url);
  } catch {
    return textResponse(400, "Invalid address.");
  }
  if (url.protocol !== `${APP_SCHEME}:` || url.host !== APP_HOST)
    return textResponse(404, "Not found.");
  let path;
  try {
    path = decodeURIComponent(url.pathname);
  } catch {
    return textResponse(400, "Invalid path.");
  }
  if (path.startsWith("/__open/")) return serveOpenFile(path.slice(8));
  if (
    /[\\\x00-\x1f\x7f]/.test(path) ||
    path.split("/").some((part) => part.startsWith("."))
  )
    return textResponse(400, "Invalid path.");
  if (path === "/" || path === "") path = "/index.html";
  const filePath = resolve(webRoot, `.${path}`);
  if (filePath !== webRoot && !filePath.startsWith(webRoot + sep))
    return textResponse(400, "Invalid path.");
  try {
    const body = await readFile(filePath);
    return new Response(request.method === "HEAD" ? null : body, {
      status: 200,
      headers: {
        ...SECURITY_HEADERS,
        "Content-Type":
          CONTENT_TYPES[extname(filePath).toLowerCase()] ??
          "application/octet-stream",
      },
    });
  } catch {
    return textResponse(404, "Not found.");
  }
}

function isApplicationUrl(address) {
  try {
    const url = new URL(address);
    return url.protocol === `${APP_SCHEME}:` && url.host === APP_HOST;
  } catch {
    return false;
  }
}

function openInBrowser(address) {
  try {
    const url = new URL(address);
    if (url.protocol === "https:" || url.protocol === "http:")
      void shell.openExternal(url.toString());
  } catch {
    /* Not an address; ignore. */
  }
}

const pageWebPreferences = {
  sandbox: true,
  contextIsolation: true,
  nodeIntegration: false,
  webviewTag: false,
  spellcheck: false,
};

/** Applied to every page, including the print preview window the editor opens. */
function restrictWebContents(contents) {
  contents.on("will-navigate", (event, address) => {
    if (isApplicationUrl(address)) return;
    event.preventDefault();
    openInBrowser(address);
  });
  contents.on("will-attach-webview", (event) => event.preventDefault());
  contents.setWindowOpenHandler(({ url }) => {
    // The editor opens an empty window and writes the print preview into it.
    if (url === "" || url === "about:blank" || isApplicationUrl(url))
      return {
        action: "allow",
        overrideBrowserWindowOptions: {
          width: 1000,
          height: 800,
          autoHideMenuBar: true,
          webPreferences: pageWebPreferences,
        },
      };
    openInBrowser(url);
    return { action: "deny" };
  });
}

function createWindow(search = "") {
  const window = new BrowserWindow({
    width: 1440,
    height: 900,
    minWidth: 900,
    minHeight: 600,
    show: false,
    backgroundColor: "#ffffff",
    title: "Ledgerglass",
    webPreferences: pageWebPreferences,
  });
  window.once("ready-to-show", () => window.show());
  void window.loadURL(`${APP_ORIGIN}/index.html${search}`);
  return window;
}

function focusedOrFirstWindow() {
  return (
    BrowserWindow.getFocusedWindow() ??
    BrowserWindow.getAllWindows().find((window) => !window.getParentWindow())
  );
}

function isOpenablePath(filePath) {
  return (
    typeof filePath === "string" &&
    OPENABLE_EXTENSIONS.includes(extname(filePath).toLowerCase())
  );
}

/**
 * Hands a file from the system to the editor, as if the user had chosen it with the editor's own
 * Open command: the page fetches the bytes once from a single-use address and passes them to its
 * file input. The editor then shows its usual import review and warnings.
 */
async function openFileInEditor(filePath) {
  if (!isOpenablePath(filePath)) return;
  let size;
  try {
    const info = await stat(filePath);
    if (!info.isFile()) return;
    size = info.size;
  } catch {
    return;
  }
  const window = focusedOrFirstWindow() ?? createWindow();
  if (size > MAX_OPEN_BYTES) {
    void dialog.showMessageBox(window, {
      type: "warning",
      message: `Could not open ${basename(filePath)}`,
      detail: "The file is larger than Ledgerglass can open.",
    });
    return;
  }
  if (window.isMinimized()) window.restore();
  window.focus();
  if (window.webContents.isLoading())
    await new Promise((done) =>
      window.webContents.once("did-finish-load", done),
    );
  const token = randomUUID();
  pendingOpenFiles.set(token, filePath);
  const problem = await window.webContents
    .executeJavaScript(
      `(${handFileToEditor.toString()})(${JSON.stringify(`${APP_ORIGIN}/__open/${token}`)}, ${JSON.stringify(basename(filePath))})`,
    )
    .catch(() => "The window was closed or reloaded.");
  pendingOpenFiles.delete(token);
  if (problem && !window.isDestroyed())
    // Not awaited and attached to the window: the application keeps responding.
    void dialog.showMessageBox(window, {
      type: "warning",
      message: `Could not open ${basename(filePath)}`,
      detail: `${problem} Try File > Open File… again.`,
    });
}

/**
 * Runs in the page. Kept free of outside references: it is sent to the page as text.
 *
 * Waits until the editor is on screen and idle. An import started while the editor is still
 * restoring its saved workbook would be cancelled by that restore.
 */
async function handFileToEditor(address, fileName) {
  const findIdleInput = () =>
    document.querySelector(
      '[data-workbook-command][title*="Wait for the current workbook operation"]',
    )
      ? null
      : document.querySelector(
          'input[type="file"][data-ui-label="Import workbook file"]',
        );
  const pause = (milliseconds) =>
    new Promise((done) => setTimeout(done, milliseconds));
  let input = null;
  for (let attempt = 0, idleChecks = 0; attempt < 150; attempt++) {
    const candidate = findIdleInput();
    idleChecks = candidate && candidate === input ? idleChecks + 1 : 0;
    input = candidate;
    // The same input, idle on three checks in a row: the editor has settled.
    if (input && idleChecks >= 2) break;
    await pause(100);
  }
  if (!input?.isConnected) return "The editor did not become ready.";
  const response = await fetch(address);
  if (!response.ok) return "The file could not be read.";
  const transfer = new DataTransfer();
  transfer.items.add(new File([await response.blob()], fileName));
  input.files = transfer.files;
  input.dispatchEvent(new Event("change", { bubbles: true }));
  return "";
}

async function chooseAndOpenFile() {
  const window = focusedOrFirstWindow();
  const options = {
    title: "Open workbook",
    properties: ["openFile"],
    filters: [
      {
        name: "Workbooks",
        extensions: OPENABLE_EXTENSIONS.map((extension) => extension.slice(1)),
      },
    ],
  };
  const result = window
    ? await dialog.showOpenDialog(window, options)
    : await dialog.showOpenDialog(options);
  if (!result.canceled && result.filePaths[0])
    await openFileInEditor(result.filePaths[0]);
}

function buildMenu() {
  const isMac = process.platform === "darwin";
  return Menu.buildFromTemplate([
    ...(isMac ? [{ role: "appMenu" }] : []),
    {
      label: "File",
      submenu: [
        {
          label: "New Window",
          accelerator: "CmdOrCtrl+Shift+N",
          click: () => createWindow(),
        },
        {
          label: "Open File…",
          accelerator: "CmdOrCtrl+O",
          click: () => void chooseAndOpenFile(),
        },
        {
          label: "Open Sample Workbook",
          click: () => createWindow("?demo"),
        },
        { type: "separator" },
        isMac ? { role: "close" } : { role: "quit" },
      ],
    },
    { role: "editMenu" },
    {
      label: "View",
      submenu: [
        { role: "resetZoom" },
        { role: "zoomIn" },
        { role: "zoomOut" },
        { type: "separator" },
        { role: "togglefullscreen" },
      ],
    },
    { role: "windowMenu" },
    {
      role: "help",
      submenu: [
        {
          label: "Ledgerglass on GitHub",
          click: () => openInBrowser(PROJECT_URL),
        },
        {
          label: "Report a Problem",
          click: () => openInBrowser(`${PROJECT_URL}/issues`),
        },
      ],
    },
  ]);
}

function openablePathsFromArguments(argv) {
  return argv
    .slice(1)
    .filter(
      (argument) => !argument.startsWith("-") && isOpenablePath(argument),
    );
}

// macOS: a file opened from Finder or dropped on the Dock icon.
app.on("open-file", (event, filePath) => {
  event.preventDefault();
  if (app.isReady()) void openFileInEditor(filePath);
  else earlyOpenPaths.push(filePath);
});

if (!app.requestSingleInstanceLock()) {
  app.quit();
} else {
  // Windows: a second launch (for example "Open with") is passed to the running application.
  app.on("second-instance", (_event, argv) => {
    const paths = openablePathsFromArguments(argv);
    if (paths.length)
      for (const filePath of paths) void openFileInEditor(filePath);
    else {
      const window = focusedOrFirstWindow() ?? createWindow();
      if (window.isMinimized()) window.restore();
      window.focus();
    }
  });

  app.on("web-contents-created", (_event, contents) =>
    restrictWebContents(contents),
  );

  app.on("window-all-closed", () => {
    if (process.platform !== "darwin") app.quit();
  });

  void app.whenReady().then(() => {
    protocol.handle(APP_SCHEME, serveApplication);
    session.defaultSession.setPermissionRequestHandler(
      (_contents, permission, respond) =>
        respond(ALLOWED_PERMISSIONS.has(permission)),
    );
    session.defaultSession.setPermissionCheckHandler((_contents, permission) =>
      ALLOWED_PERMISSIONS.has(permission),
    );
    Menu.setApplicationMenu(buildMenu());
    createWindow();
    for (const filePath of [
      ...earlyOpenPaths,
      ...openablePathsFromArguments(process.argv),
    ])
      void openFileInEditor(filePath);
    app.on("activate", () => {
      if (BrowserWindow.getAllWindows().length === 0) createWindow();
    });
  });
}
