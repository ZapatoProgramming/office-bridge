// Copies the built Word add-in and its manifest template into dist/, so the daemon serves them
// without importing the add-in package (the two packages only share @office-bridge/core).
import { chmodSync, cpSync, existsSync, rmSync } from "node:fs";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";

const here = dirname(fileURLToPath(import.meta.url));
const bridge = join(here, "..");
const addin = join(bridge, "..", "word-addin");

const built = join(addin, "dist");
if (!existsSync(join(built, "taskpane.html"))) {
  console.error("word-addin is not built; run `npm run build` from the repository root.");
  process.exit(1);
}
rmSync(join(bridge, "dist", "addin"), { recursive: true, force: true });
cpSync(built, join(bridge, "dist", "addin"), { recursive: true });
cpSync(join(addin, "manifest.template.xml"), join(bridge, "dist", "manifest.template.xml"));
chmodSync(join(bridge, "dist", "cli", "index.js"), 0o755);
console.log("copied add-in into bridge/dist/addin");
