import { readFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";

/** dist/ of the bridge package (this file is dist/cli/paths.js once built). */
export const DIST_ROOT = dirname(dirname(fileURLToPath(import.meta.url)));

export const CLI_ENTRY = join(DIST_ROOT, "cli", "index.js");
export const ADDIN_STATIC_DIR = join(DIST_ROOT, "addin");
export const MANIFEST_TEMPLATE = join(DIST_ROOT, "manifest.template.xml");

export const VERSION: string = (
  JSON.parse(readFileSync(join(DIST_ROOT, "..", "package.json"), "utf8")) as { version: string }
).version;
