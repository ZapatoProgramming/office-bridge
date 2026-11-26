import { describe, expect, it } from "vitest";
import { layoutFor } from "../src/cli/paths.js";

describe("layoutFor", () => {
  it("finds the files next to the bundle inside the Claude Code plugin", () => {
    const exists = (p: string) => p === "/plug/server/manifest.template.xml";
    expect(layoutFor("/plug/server/office-bridge.mjs", exists)).toEqual({
      root: "/plug/server",
      cliEntry: "/plug/server/office-bridge.mjs",
      packageJson: "/plug/server/package.json",
    });
  });

  it("finds them in dist/ when running from the package", () => {
    const exists = (p: string) => p === "/repo/packages/bridge/dist/manifest.template.xml";
    expect(layoutFor("/repo/packages/bridge/dist/cli/paths.js", exists)).toEqual({
      root: "/repo/packages/bridge/dist",
      cliEntry: "/repo/packages/bridge/dist/cli/index.js",
      packageJson: "/repo/packages/bridge/package.json",
    });
  });
});
