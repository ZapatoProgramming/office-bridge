import { readFileSync } from "node:fs";
import { fileURLToPath } from "node:url";
import { describe, expect, it } from "vitest";
import { officeVersion, renderManifest } from "../src/cli/manifest.js";

const TEMPLATE = readFileSync(
  fileURLToPath(new URL("../../word-addin/manifest.template.xml", import.meta.url)),
  "utf8",
);

describe("renderManifest", () => {
  const xml = renderManifest(TEMPLATE, {
    port: 47823,
    addinId: "0b9c6f4e-2a43-4c3e-9d27-6b1f8e2f9a10",
    version: "0.1.0",
  });

  it("points the task pane at the local daemon over HTTPS", () => {
    expect(xml).toContain("https://localhost:47823/taskpane.html");
    expect(xml).not.toContain("http://localhost");
  });

  it("uses the add-in id and a four-part version", () => {
    expect(xml).toContain("<Id>0b9c6f4e-2a43-4c3e-9d27-6b1f8e2f9a10</Id>");
    expect(xml).toContain("<Version>0.1.0.0</Version>");
  });

  it("the button's task pane auto-opens with marked documents", () => {
    expect(xml).toContain("<TaskpaneId>Office.AutoShowTaskpaneWithDocument</TaskpaneId>");
    expect(xml).not.toContain("OfficeBridge.Taskpane");
  });

  it("leaves no placeholder unreplaced", () => {
    expect(xml).not.toMatch(/\{\{\w+\}\}/);
  });

  it("officeVersion pads or trims a version to four parts", () => {
    expect(officeVersion("0.1.0")).toBe("0.1.0.0");
    expect(officeVersion("1.2.3.4.5")).toBe("1.2.3.4");
  });

  it("rejects an add-in id that isn't a GUID", () => {
    expect(() => renderManifest(TEMPLATE, { port: 1, addinId: "nope", version: "0.1.0" })).toThrow();
  });
});

describe("manifestVersion", () => {
  it("reads the installed manifest's version in Office's four-part form", async () => {
    const { manifestVersion } = await import("../src/cli/manifest.js");
    expect(manifestVersion("<OfficeApp><Id>x</Id><Version>0.1.0.0</Version></OfficeApp>")).toBe("0.1.0.0");
    expect(manifestVersion("<Version> 1.2 </Version>")).toBe("1.2.0.0");
    expect(manifestVersion("<OfficeApp/>")).toBeUndefined();
  });
});
