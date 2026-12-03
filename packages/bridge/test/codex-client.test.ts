import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { describe, expect, it } from "vitest";
import { CodexConfigClient } from "../src/cli/codex-client.js";
import { configureApproval, type ConfigSnapshot } from "../src/cli/codex-approval.js";

describe("Codex config connection", () => {
  it("handles notifications and split response lines without confusing request IDs", async () => {
    const script = `
      const rl = require('node:readline').createInterface({ input: process.stdin });
      rl.on('line', line => {
        const m = JSON.parse(line);
        if (!m.id) return;
        process.stdout.write(JSON.stringify({method:'notification',params:{}})+'\\n');
        const result = m.method === 'initialize' ? {} : {mode:'approve'};
        const response = JSON.stringify({id:m.id,result})+'\\n';
        process.stdout.write(response.slice(0,8));
        setImmediate(() => process.stdout.write(response.slice(8)));
      });`;
    const client = await CodexConfigClient.open({ command: process.execPath, args: ["-e", script] });
    try { expect(await client.request("config/read", {})).toEqual({ mode: "approve" }); }
    finally { client.close(); }
  });

  it("reports a missing CLI without hanging", async () => {
    await expect(CodexConfigClient.open({ command: join(tmpdir(), "nonexistent-office-bridge-codex"), args: [] })).rejects.toThrow("PATH");
  });

  it("bounds startup waits and terminates an unresponsive process", async () => {
    await expect(CodexConfigClient.open({ command: process.execPath, args: ["-e", "setInterval(()=>{},1000)"], timeoutMs: 100 })).rejects.toThrow("no respondió a tiempo");
  });

  it("reports early process exit", async () => {
    await expect(CodexConfigClient.open({ command: process.execPath, args: ["-e", "process.exit(1)"] })).rejects.toThrow("cerró la conexión");
  });
});

// Opt in on a machine with Codex installed; never touches the real user's config.
describe.runIf(process.env.OFFICE_BRIDGE_CODEX_INTEGRATION === "1")("real Codex config API", () => {
  it("round-trips modes, keeps unrelated settings and comments, and rejects stale writes", async () => {
    const dir = mkdtempSync(join(tmpdir(), "office-bridge-codex-test-"));
    const path = join(dir, "config.toml");
    writeFileSync(path, `# Preserve this comment
approval_policy = "on-request"
[apps._default]
default_tools_approval_mode = "prompt"
[plugins."other@market"]
enabled = false
[plugins."office-bridge@office-bridge".mcp_servers.office.tools.read_document]
approval_mode = "prompt"
`);
    const client = await CodexConfigClient.open({ env: { ...process.env, CODEX_HOME: dir }, cwd: dir });
    try {
      const before = await client.request<ConfigSnapshot>("config/read", { includeLayers: true, cwd: dir });
      const oldVersion = before.layers!.find((layer) => layer.name.type === "user")!.version;
      expect((await configureApproval(client, "approve", dir)).saved).toBe("approve");
      const once = readFileSync(path, "utf8");
      await configureApproval(client, "approve", dir);
      expect(readFileSync(path, "utf8")).toBe(once);
      expect((await configureApproval(client, "prompt", dir)).saved).toBe("prompt");
      const after = readFileSync(path, "utf8");
      expect(after).toContain("# Preserve this comment");
      expect(after).toContain('approval_policy = "on-request"');
      expect(after).toContain('[apps._default]\ndefault_tools_approval_mode = "prompt"');
      expect(after).toContain('[plugins."other@market"]\nenabled = false');
      expect(after).toContain('[plugins."office-bridge@office-bridge".mcp_servers.office.tools.read_document]\napproval_mode = "prompt"');
      expect(after.match(/\[plugins\."office-bridge@office-bridge"\.mcp_servers\.office\]/g)).toHaveLength(1);
      await expect(client.request("config/value/write", {
        keyPath: "plugins.office-bridge@office-bridge.mcp_servers.office.default_tools_approval_mode",
        value: "approve", mergeStrategy: "replace", expectedVersion: oldVersion,
      })).rejects.toThrow();
      expect(readFileSync(path, "utf8")).toBe(after);
    } finally {
      client.close();
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
