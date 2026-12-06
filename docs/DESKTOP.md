# Desktop application (Windows and macOS)

Ledgerglass can be installed as a desktop application. It is the same workbook as the web version, in its own window, with no server and no browser needed. The code is in [`desktop/`](../desktop).

## What it adds to the web version

- A window and an application menu of its own: **File > Open File…**, **New Window** and **Open Sample Workbook**.
- **Open with Ledgerglass** for `.xlsx`, `.csv` and `.tsv` files from Explorer or Finder. The file goes through the editor's usual import review.
- Saving a file opens the system's Save dialog.
- Workbooks are kept in the application's own profile on the computer, separate from any browser.

Everything else is the web application, unchanged.

## How it is confined

The page inside the window is treated as untrusted, the same way a browser treats a web page:

- It is served from a private address (`app://ledgerglass/`) with the same content security policy as the container server. It cannot reach the network: `connect-src` is `'self'`.
- It runs in a sandboxed renderer with no Node or Electron access and no preload script.
- It cannot navigate the window elsewhere. Web links open in the system browser. The only new window it may open is the print preview.
- Permission requests are refused, except the clipboard and full screen.
- A file opened from the system is passed through a single-use address that stops working once read.

`desktop/tests/smoke.test.mjs` checks each of these.

Because of the network rule, the desktop application does not connect to an AI provider or to an external data-source gateway. Those need a host application or a server; see [LIBRARY.md](LIBRARY.md) and [SOURCES.md](SOURCES.md).

## Run it from a checkout

```sh
cd desktop
npm ci
npm start
```

`npm start` copies the committed `dist/` into `desktop/web` and opens the window. After changing the application source, run `npm run build` in the repository root first.

```sh
npm test          # starts the shell and runs the checks (on Linux: xvfb-run -a npm test)
npm run dist:mac  # on a Mac: .dmg and .zip for Apple silicon and Intel, in desktop/release
npm run dist:win  # on Windows: an installer (.exe) for x64, in desktop/release
```

## Installers from GitHub

The **Desktop app** workflow (`.github/workflows/desktop.yml`) builds and tests both applications on GitHub's macOS and Windows machines:

| When                                  | What happens                                                            |
| ------------------------------------- | ----------------------------------------------------------------------- |
| A pull request changes `desktop/`     | Tests and unsigned installers, kept as workflow artifacts for 14 days   |
| **Run workflow** from the Actions tab | The same, signed if the secrets below are set                           |
| A tag such as `v0.1.0` is pushed      | The same, and the installers are attached to a **draft** GitHub release |

A draft release is not public until you publish it.

## Signing

Without signing, both systems warn the person installing:

- **macOS** refuses to open the application until the person allows it in **System Settings > Privacy & Security > Open Anyway**.
- **Windows** shows a SmartScreen warning; **More info > Run anyway** continues.

### macOS: sign and notarize

This needs a paid Apple Developer account. Add five repository secrets (**Settings > Secrets and variables > Actions**):

| Secret                        | Value                                                                   |
| ----------------------------- | ----------------------------------------------------------------------- |
| `MAC_CERTIFICATE_P12_BASE64`  | Your **Developer ID Application** certificate and key, as base64 `.p12` |
| `MAC_CERTIFICATE_PASSWORD`    | The password you set when exporting the `.p12`                          |
| `APPLE_ID`                    | The Apple ID email of the developer account                             |
| `APPLE_APP_SPECIFIC_PASSWORD` | An app-specific password for that Apple ID                              |
| `APPLE_TEAM_ID`               | The 10-character Team ID                                                |

How to get them:

1. **Certificate.** On a Mac, open Xcode > Settings > Accounts, select your team, **Manage Certificates**, **+**, **Developer ID Application**. (Only the account holder can create this type.) Without Xcode: create a certificate signing request in Keychain Access (**Certificate Assistant > Request a Certificate From a Certificate Authority**, saved to disk), upload it at developer.apple.com under **Certificates, IDs & Profiles > Certificates > + > Developer ID Application**, download the result and double-click it.
2. **Export.** In Keychain Access, **My Certificates**, find **Developer ID Application: Your Name (TEAMID)**, expand it so the private key is included, right-click, **Export**, choose `.p12` and set a password.
3. **Encode.** `base64 -i certificate.p12 | pbcopy` puts the value for `MAC_CERTIFICATE_P12_BASE64` on the clipboard. Delete the `.p12` file afterwards.
4. **App-specific password.** At account.apple.com, **Sign-In and Security > App-Specific Passwords**, create one named for this purpose.
5. **Team ID.** At developer.apple.com, **Account > Membership details**.

With the first two secrets the application is signed; with all five it is also notarized, which is what removes the warning. Signing is skipped on pull requests, so the secrets are used only on manual runs and tags.

### Windows

The installer is not signed. Signing needs a code-signing certificate from a certificate authority, or Azure Trusted Signing; neither is set up here.

## Not included

- Automatic updates. A new version is a new download.
- A Linux package. The shell runs on Linux (the tests use it), but no installer is built.
- A Mac App Store or Microsoft Store build.
