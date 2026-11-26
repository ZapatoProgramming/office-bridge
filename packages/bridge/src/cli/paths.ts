import { existsSync, readFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";

export interface Layout {
  /** Folder with addin/ and manifest.template.xml. */
  root: string;
  /** The script that runs the CLI (the daemon is started with it). */
  cliEntry: string;
  packageJson: string;
}

/**
 * Where the CLI's files are. From the package, this module is dist/cli/paths.js and the files are
 * in dist/. Bundled into the Claude Code plugin, they sit next to the single bundle file.
 */
export function layoutFor(moduleFile: string, exists: (path: string) => boolean): Layout {
  const here = dirname(moduleFile);
  if (exists(join(here, "manifest.template.xml"))) {
    return { root: here, cliEntry: moduleFile, packageJson: join(here, "package.json") };
  }
  const root = dirname(here);
  return { root, cliEntry: join(root, "cli", "index.js"), packageJson: join(root, "..", "package.json") };
}

const layout = layoutFor(fileURLToPath(import.meta.url), existsSync);

export const DIST_ROOT = layout.root;
export const CLI_ENTRY = layout.cliEntry;
export const ADDIN_STATIC_DIR = join(DIST_ROOT, "addin");
export const MANIFEST_TEMPLATE = join(DIST_ROOT, "manifest.template.xml");
export const VERSION: string = (JSON.parse(readFileSync(layout.packageJson, "utf8")) as { version: string }).version;
