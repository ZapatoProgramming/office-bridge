import { describe, expect, it } from "vitest";
import { detectCapabilities } from "../src/capabilities.js";

const supports = (sets: Record<string, string>) => (name: string, version: string) =>
  sets[name] !== undefined && Number.parseFloat(sets[name]!) >= Number.parseFloat(version);

describe("detectCapabilities", () => {
  it("Word without the desktop page API reports pages: false but api16: true", () => {
    const caps = detectCapabilities(supports({ WordApi: "1.9", PdfFile: "1.1" }));
    expect(caps).toMatchObject({ api16: true, pages: false, pdf: true, insertFile: true, hiddenDocument: false });
  });

  it("an older Word reports api16: false", () => {
    expect(detectCapabilities(supports({ WordApi: "1.5" })).api16).toBe(false);
  });

  it("desktop Word with every set reports everything", () => {
    const caps = detectCapabilities(
      supports({ WordApi: "1.9", WordApiDesktop: "1.2", PdfFile: "1.1", WordApiHiddenDocument: "1.5" }),
    );
    expect(caps).toEqual({ api16: true, pages: true, pdf: true, hiddenDocument: true, insertFile: true });
  });
});
