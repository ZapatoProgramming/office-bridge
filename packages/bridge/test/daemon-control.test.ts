import { describe, expect, it } from "vitest";
import { compareVersions } from "../src/cli/daemon-control.js";

describe("compareVersions", () => {
  it("orders x.y.z versions numerically", () => {
    expect(compareVersions("0.4.0", "0.3.0")).toBeGreaterThan(0);
    expect(compareVersions("0.3.0", "0.10.0")).toBeLessThan(0);
    expect(compareVersions("1.0.0", "1.0.0")).toBe(0);
    expect(compareVersions("1.0", "1.0.0")).toBe(0);
    expect(compareVersions("0.4.0-dev", "0.4.0")).toBe(0);
  });
});
