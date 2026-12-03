import { describe, expect, it, vi } from "vitest";
import { APPROVAL_KEY, PLUGIN_ID, codexApproval, configureApproval, describeApproval, modeLabel, parseApprovalMode, type ConfigRpc, type ConfigSnapshot } from "../src/cli/codex-approval.js";
import { CodexConfigClient } from "../src/cli/codex-client.js";
import { parseSetupOptions } from "../src/cli/setup.js";

const config = (mode?: string, tools?: unknown) => ({ plugins: { [PLUGIN_ID]: { mcp_servers: { office: {
  ...(mode ? { default_tools_approval_mode: mode } : {}), ...(tools ? { tools } : {}),
} } } } });
const user = { type: "user", file: "/codex/config.toml", profile: null };
function snapshot(saved?: string, effective = saved): ConfigSnapshot {
  return { config: config(effective), layers: [{ name: user, config: config(saved), version: "sha256:before" }], origins: { [APPROVAL_KEY]: { name: user, version: "sha256:before" } } };
}
function fakeRpc(before: ConfigSnapshot, after = before, requirements: unknown = null) {
  let reads = 0;
  const request = vi.fn(async (method: string) => {
    if (method === "config/read") return reads++ === 0 ? before : after;
    if (method === "configRequirements/read") return { requirements };
    return { status: "ok", filePath: user.file };
  });
  return { request, rpc: { request } as ConfigRpc };
}

describe("Codex approval settings", () => {
  it("emits each output line once without array callback arguments", async () => {
    const { request } = fakeRpc(snapshot("approve"));
    const close = vi.fn();
    const open = vi.spyOn(CodexConfigClient, "open").mockResolvedValue({ request, close } as unknown as CodexConfigClient);
    const say = vi.fn();
    try {
      await codexApproval(undefined, say);
      expect(say.mock.calls.length).toBeGreaterThan(0);
      expect(say.mock.calls.every((args) => args.length === 1 && typeof args[0] === "string")).toBe(true);
      expect(close).toHaveBeenCalledOnce();
    } finally { open.mockRestore(); }
  });

  it("status only reads; omission never opts in", async () => {
    const { request, rpc } = fakeRpc(snapshot());
    const result = await configureApproval(rpc, undefined, "/project");
    expect(request.mock.calls.map(([method]) => method)).toEqual(["config/read", "configRequirements/read"]);
    expect(result.saved).toBeUndefined();
    expect(result.lines.join("\n")).toContain("no es autorización automática");
  });

  it.each(["approve", "prompt"] as const)("writes only the server key for %s, with optimistic concurrency", async (mode) => {
    const { request, rpc } = fakeRpc(snapshot(), snapshot(mode));
    const result = await configureApproval(rpc, mode, "/project");
    expect(request).toHaveBeenCalledWith("config/value/write", {
      keyPath: APPROVAL_KEY, value: mode, mergeStrategy: "replace", filePath: "/codex/config.toml", expectedVersion: "sha256:before",
    });
    expect(request.mock.calls.filter(([method]) => method.includes("write"))).toHaveLength(1);
    expect(result.saved).toBe(mode);
    expect(result.lines.join("\n")).toContain("Inicia una nueva sesión");
  });

  it("is idempotent even when a managed layer overrides the saved value", async () => {
    const s = snapshot("approve", "prompt");
    s.origins[APPROVAL_KEY] = { name: { type: "mdm" }, version: "policy" };
    const { request, rpc } = fakeRpc(s);
    const result = await configureApproval(rpc, "approve");
    expect(request.mock.calls.some(([method]) => method.includes("write"))).toBe(false);
    expect(result.lines.join("\n")).toContain("Una política administrada impone preguntar");
  });

  it("does not target an active profile instead of the base user file", async () => {
    const s = snapshot();
    s.layers!.unshift({ name: { type: "user", profile: "work", file: "/codex/profiles/work.toml" }, config: config("prompt"), version: "profile" });
    const { request, rpc } = fakeRpc(s, snapshot("approve"));
    await configureApproval(rpc, "approve");
    expect(request).toHaveBeenCalledWith("config/value/write", expect.objectContaining({ filePath: user.file, expectedVersion: "sha256:before" }));
  });

  it("refuses writing when the editable user version is unavailable", async () => {
    const { request, rpc } = fakeRpc({ config: {}, origins: {} });
    await expect(configureApproval(rpc, "approve")).rejects.toThrow("No se modificó");
    expect(request).toHaveBeenCalledTimes(1);
  });

  it("propagates version conflicts without retrying or overwriting concurrent edits", async () => {
    const { request, rpc } = fakeRpc(snapshot());
    request.mockImplementation(async (method) => {
      if (method === "config/read") return snapshot() as never;
      throw new Error("config version conflict");
    });
    await expect(configureApproval(rpc, "approve")).rejects.toThrow("version conflict");
    expect(request).toHaveBeenCalledTimes(2);
  });

  it("does not report success if the saved value cannot be verified", async () => {
    const { rpc } = fakeRpc(snapshot());
    await expect(configureApproval(rpc, "approve")).rejects.toThrow("verificación");
  });

  it("reports an overridden write even if config/read lacks its origin", async () => {
    const { request, rpc } = fakeRpc(snapshot(), snapshot("approve", "prompt"));
    const original = request.getMockImplementation()!;
    request.mockImplementation(async (method) => method === "config/value/write"
      ? { status: "okOverridden", filePath: user.file, overriddenMetadata: { effectiveValue: "prompt", overridingLayer: { name: { type: "mdm" } } } } as never
      : original(method));
    expect((await configureApproval(rpc, "approve")).lines.join("\n")).toContain("otra capa prevalece: mdm");
  });

  it("does not claim absence of policies when requirements cannot be inspected", async () => {
    const { request, rpc } = fakeRpc(snapshot("approve"));
    request.mockImplementation(async (method) => {
      if (method === "config/read") return snapshot("approve") as never;
      throw new Error("method not found");
    });
    const lines = (await configureApproval(rpc)).lines.join("\n");
    expect(lines).toContain("No se pudieron consultar");
    expect(lines).not.toContain("no informa requisitos");
  });

  it("distinguishes Codex auto/writes from unconditional approval", () => {
    expect(modeLabel("approve")).toBe("automático (approve)");
    expect(modeLabel("auto")).toContain("no es autorización automática");
    expect(modeLabel("writes")).toContain("preguntar al escribir");
  });
});

describe("policy diagnostics", () => {
  it("explains project overrides without calling them managed policies", () => {
    const s = snapshot("approve", "prompt");
    s.origins[APPROVAL_KEY] = { name: { type: "project", dotCodexFolder: "/work/.codex" }, version: "project" };
    const text = describeApproval(s, null, true).join("\n");
    expect(text).toContain("Otra capa de configuración impone preguntar");
    expect(text).toContain("/work/.codex");
    expect(text).not.toContain("Una política administrada impone");
  });

  it("detects managed confirmation requirements with no saved preference", () => {
    const s = snapshot(undefined, "prompt");
    s.origins[APPROVAL_KEY] = { name: { type: "enterpriseManaged", name: "Company policy" }, version: "managed" };
    expect(describeApproval(s, {}, true).join("\n")).toContain("Una política administrada impone confirmaciones");
  });

  it("identifies per-tool exceptions in both directions and preserves their settings", () => {
    for (const [server, tool] of [["approve", "prompt"], ["prompt", "approve"]]) {
      const s = snapshot(server);
      s.config = config(server, { apply_edits: { approval_mode: tool, enabled: false } });
      const before = structuredClone(s);
      const text = describeApproval(s, null, true).join("\n");
      expect(text).toContain(`apply_edits usa ${modeLabel(tool)}`);
      expect(text).toContain("Prevalece sobre el modo del servidor y se conserva");
      expect(s).toEqual(before);
    }
  });

  it("explains general policy constraints without claiming they override every MCP call", () => {
    const text = describeApproval(snapshot("approve"), { allowedApprovalPolicies: ["on-request"], allowedApprovalsReviewers: ["user"] }, true).join("\n");
    expect(text).toContain("comandos o accesos fuera del sandbox");
    expect(text).toContain("No equivale por sí sola");
    expect(text).toContain("no inspecciona los ajustes exclusivos");
  });
});

describe("setup arguments", () => {
  it("defaults to preserving permissions and supports an explicit choice", () => {
    expect(parseSetupOptions([])).toEqual({});
    expect(parseSetupOptions(["--port", "3020", "--codex-approval", "approve"])).toEqual({ port: 3020, approval: "approve" });
    expect(parseSetupOptions(["--codex-approval", "prompt"])).toEqual({ approval: "prompt" });
  });
  it.each([["--codex-approval"], ["--codex-approval", "auto"], ["--codex-approval", "approve", "--codex-approval", "prompt"], ["--port", "3000oops"], ["--other"]])("rejects malformed options before side effects: %j", (...args) => {
    expect(() => parseSetupOptions(args)).toThrow();
  });
  it("rejects unknown modes", () => expect(() => parseApprovalMode("never")).toThrow());
});
