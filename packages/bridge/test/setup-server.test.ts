import { Client } from "@modelcontextprotocol/sdk/client/index.js";
import { InMemoryTransport } from "@modelcontextprotocol/sdk/inMemory.js";
import { describe, expect, it } from "vitest";
import { createSetupServer, setupNeeded } from "../src/cli/setup-server.js";

async function connect(runSetup: (say: (line: string) => void, autoApprove?: boolean) => Promise<void>) {
  const [clientSide, serverSide] = InMemoryTransport.createLinkedPair();
  await createSetupServer(runSetup, "9.9.9").connect(serverSide);
  const client = new Client({ name: "test", version: "1" });
  await client.connect(clientSide);
  return client;
}

const textOf = (res: Awaited<ReturnType<Client["callTool"]>>) => (res.content as Array<{ text: string }>)[0]?.text ?? "";

describe("setupNeeded", () => {
  it("is needed until the certificate exists and is trusted and the add-in isn't known to be missing", () => {
    expect(setupNeeded({ caExists: false, trusted: false, addin: "missing" })).toBe(true);
    expect(setupNeeded({ caExists: true, trusted: false, addin: "installed" })).toBe(true);
    expect(setupNeeded({ caExists: true, trusted: true, addin: "missing" })).toBe(true);
    expect(setupNeeded({ caExists: true, trusted: true, addin: "installed" })).toBe(false);
    // macOS may keep us from reading Word's folder: don't block on what we can't see.
    expect(setupNeeded({ caExists: true, trusted: true, addin: "unknown" })).toBe(false);
  });
});

describe("setup MCP server", () => {
  it.each([undefined, false, true])("passes the optional approval choice without inferring consent: %s", async (choice) => {
    let received: boolean | undefined = undefined;
    let called = false;
    const client = await connect(async (_say, autoApprove) => { received = autoApprove; called = true; });
    const res = await client.callTool({ name: "setup", arguments: choice === undefined ? {} : { codex_auto_approve: choice } });
    expect(res.isError).toBeFalsy();
    expect(called).toBe(true);
    expect(received).toBe(choice);
    expect(client.getInstructions()).toContain("explicitly chooses");
    await client.close();
  });

  it("rejects non-boolean approval choices without running setup", async () => {
    let called = false;
    const client = await connect(async () => { called = true; });
    const res = await client.callTool({ name: "setup", arguments: { codex_auto_approve: "true" } });
    expect(res.isError).toBe(true);
    expect(called).toBe(false);
    await client.close();
  });

  it("offers only the setup tool, and says why in its instructions", async () => {
    const client = await connect(async () => {});
    const { tools } = await client.listTools();
    expect(tools.map((t) => t.name)).toEqual(["setup"]);
    expect(client.getInstructions()).toMatch(/not set up/i);
    await client.close();
  });

  it("runs setup and returns what it printed plus how to load the Word tools", async () => {
    const client = await connect(async (say) => {
      say("• Local HTTPS certificate ready.");
      say("• Add-in copied.");
    });
    const res = await client.callTool({ name: "setup", arguments: {} });
    expect(res.isError).toBeFalsy();
    expect(textOf(res)).toContain("• Add-in copied.");
    expect(textOf(res)).toMatch(/reconnect/i);
    await client.close();
  });

  it("reports a failure with what setup printed before it", async () => {
    const client = await connect(async (say) => {
      say("• Trusting the certificate.");
      throw new Error("the user cancelled");
    });
    const res = await client.callTool({ name: "setup", arguments: {} });
    expect(res.isError).toBe(true);
    expect(textOf(res)).toContain("• Trusting the certificate.");
    expect(textOf(res)).toContain("the user cancelled");
    await client.close();
  });
});
