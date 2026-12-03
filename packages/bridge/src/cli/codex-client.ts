import { spawn, type ChildProcessWithoutNullStreams } from "node:child_process";
import { createInterface } from "node:readline";

/** A short-lived config-only connection. Never starts a Codex thread or a model turn. */
export class CodexConfigClient {
  private nextId = 0;
  private pending = new Map<number, { resolve: (value: unknown) => void; reject: (error: Error) => void; timer: NodeJS.Timeout }>();
  private failure?: Error;
  private constructor(private child: ChildProcessWithoutNullStreams, private timeoutMs: number) {
    // Config/startup diagnostics may contain private settings. Don't echo them or let stderr fill.
    child.stderr.resume();
    child.on("error", () => this.fail(new Error("No se pudo iniciar Codex. Instala o actualiza Codex CLI y comprueba que codex esté en PATH.")));
    child.on("exit", () => this.fail(new Error("Codex cerró la conexión de configuración. Comprueba tu config.toml y la versión de Codex CLI.")));
    child.stdin.on("error", () => this.fail(new Error("Se perdió la conexión de configuración con Codex.")));
    createInterface({ input: child.stdout }).on("line", (line) => {
      try {
        const message = JSON.parse(line);
        const request = this.pending.get(message.id);
        if (!request) return;
        clearTimeout(request.timer);
        this.pending.delete(message.id);
        if (message.error) request.reject(new Error(`Codex: ${message.error.message ?? "error de configuración"}`));
        else request.resolve(message.result);
      } catch {
        this.fail(new Error("Codex devolvió una respuesta de configuración no válida."));
      }
    });
  }

  static async open(options: {
    command?: string;
    args?: string[];
    env?: NodeJS.ProcessEnv;
    cwd?: string;
    timeoutMs?: number;
  } = {}): Promise<CodexConfigClient> {
    const client = new CodexConfigClient(spawn(options.command ?? "codex", options.args ?? ["app-server"], {
      stdio: ["pipe", "pipe", "pipe"],
      env: options.env ?? process.env,
      cwd: options.cwd ?? process.cwd(),
      // npm installs codex.cmd on Windows. Only the fixed command/arguments above use a shell.
      shell: process.platform === "win32" && options.command === undefined,
      windowsHide: true,
    }), options.timeoutMs ?? 15_000);
    try {
      await client.request("initialize", {
        clientInfo: { name: "office_bridge_settings", version: "1" },
        capabilities: { experimentalApi: true },
      });
      client.child.stdin.write(`${JSON.stringify({ method: "initialized" })}\n`);
      return client;
    } catch (error) {
      client.close();
      throw error;
    }
  }

  request<T>(method: string, params: unknown): Promise<T> {
    if (this.failure) return Promise.reject(this.failure);
    return new Promise((resolve, reject) => {
      const id = ++this.nextId;
      const timer = setTimeout(() => {
        this.fail(new Error("Codex no respondió a tiempo; no se pudo verificar el estado. Vuelve a consultar office-bridge codex-approval status."));
        this.child.kill();
      }, this.timeoutMs);
      this.pending.set(id, { resolve: (value) => resolve(value as T), reject, timer });
      this.child.stdin.write(`${JSON.stringify({ id, method, params })}\n`);
    });
  }

  private fail(error: Error): void {
    this.failure = error;
    for (const request of this.pending.values()) {
      clearTimeout(request.timer);
      request.reject(error);
    }
    this.pending.clear();
  }

  close(): void {
    this.fail(new Error("Conexión de configuración cerrada."));
    this.child.stdin.end();
    this.child.kill();
  }
}
