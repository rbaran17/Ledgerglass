// Copies the built web application (../dist) into desktop/web, the folder the desktop shell serves.
// Run `npm run build` in the repository root first, or use the committed dist/.
import { cp, rm, stat } from "node:fs/promises";
import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";

const desktopRoot = resolve(dirname(fileURLToPath(import.meta.url)), "..");
const source = resolve(desktopRoot, "..", "dist");
const target = resolve(desktopRoot, "web");

try {
  if (!(await stat(resolve(source, "index.html"))).isFile()) throw Error();
} catch {
  console.error(
    `No built application at ${source}. Run "npm run build" in the repository root.`,
  );
  process.exit(1);
}
await rm(target, { recursive: true, force: true });
await cp(source, target, { recursive: true });
console.log(`Copied ${source} to ${target}.`);
