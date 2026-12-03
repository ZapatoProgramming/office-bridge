import { existsSync } from "node:fs";
import { homedir } from "node:os";
import { join } from "node:path";
import { createInterface } from "node:readline/promises";
import { CodexConfigClient } from "./codex-client.js";

export const PLUGIN_ID = "office-bridge@office-bridge";
// The RPC takes a dotted key path (not a TOML header); @ and - are literal path characters.
export const APPROVAL_KEY = `plugins.${PLUGIN_ID}.mcp_servers.office.default_tools_approval_mode`;
export type ApprovalMode = "approve" | "prompt";
type ObjectValue = Record<string, unknown>;
interface LayerSource { type: string; file?: string; dotCodexFolder?: string; name?: string; profile?: string | null }
interface Layer { name: LayerSource; config: unknown; version: string; disabledReason?: string | null }
export interface ConfigSnapshot {
  config: unknown;
  layers?: Layer[] | null;
  origins: Record<string, { name: LayerSource; version: string }>;
}
export interface ConfigRpc { request<T>(method: string, params: unknown): Promise<T> }
interface WriteResult {
  status: "ok" | "okOverridden";
  filePath: string;
  overriddenMetadata?: { effectiveValue: unknown; overridingLayer: { name: LayerSource } } | null;
}
const object = (value: unknown): ObjectValue => value && typeof value === "object" && !Array.isArray(value) ? value as ObjectValue : {};
const serverConfig = (config: unknown): ObjectValue => object(object(object(object(object(config).plugins)[PLUGIN_ID]).mcp_servers).office);
const modeOf = (config: unknown): unknown => serverConfig(config).default_tools_approval_mode;
const userLayer = (snapshot: ConfigSnapshot): Layer | undefined => snapshot.layers?.find((layer) =>
  layer.name.type === "user" && !layer.name.profile && !layer.disabledReason);
const sourceLabel = (source?: LayerSource): string => source
  ? `${source.type}${source.file || source.dotCodexFolder || source.name ? ` (${source.file ?? source.dotCodexFolder ?? source.name})` : ""}`
  : "una capa de configuración de Codex";
const managed = (source?: LayerSource): boolean => !!source && ["mdm", "enterpriseManaged", "legacyManagedConfigTomlFromFile", "legacyManagedConfigTomlFromMdm"].includes(source.type);

export function modeLabel(value: unknown): string {
  if (value === "approve") return "automático (approve)";
  if (value === "prompt") return "preguntar (prompt)";
  if (value === "writes") return "preguntar al escribir (writes)";
  if (value === "auto" || value == null) return "preguntar según la herramienta (auto de Codex; no es autorización automática)";
  return "desconocido; actualiza Codex CLI para verificarlo";
}

/** Diagnose evidence from the effective CLI config, without treating shell policy as an MCP override. */
export function describeApproval(snapshot: ConfigSnapshot, requirements: unknown, requirementsKnown: boolean): string[] {
  const saved = modeOf(userLayer(snapshot)?.config);
  const effective = modeOf(snapshot.config);
  const source = snapshot.origins[APPROVAL_KEY]?.name;
  const lines = [
    `Office Bridge en Codex — modo guardado: ${saved == null ? "sin preferencia propia" : modeLabel(saved)}.`,
    `Modo actual en el directorio consultado (CLI): ${modeLabel(effective)}.`,
  ];
  if (saved != null && saved !== effective) {
    lines.push(`${managed(source) ? "Una política administrada" : "Otra capa de configuración"} impone ${modeLabel(effective)}: ${sourceLabel(source)}. La preferencia guardada no prevalece aquí.`);
  } else if (managed(source) && effective !== "approve") {
    lines.push(`Una política administrada impone confirmaciones: ${sourceLabel(source)}.`);
  }
  const server = serverConfig(snapshot.config);
  for (const [name, value] of Object.entries(object(server.tools))) {
    const approval = object(value).approval_mode;
    if (approval != null && approval !== effective) {
      const origin = snapshot.origins[`plugins.${PLUGIN_ID}.mcp_servers.office.tools.${name}.approval_mode`]?.name;
      lines.push(`Excepción por herramienta: ${name} usa ${modeLabel(approval)}${origin ? ` — ${sourceLabel(origin)}` : ""}. Prevalece sobre el modo del servidor y se conserva.`);
    }
  }
  const plugin = object(object(object(snapshot.config).plugins)[PLUGIN_ID]);
  if (server.enabled === false || plugin.enabled === false) lines.push("Office Bridge está desactivado en Codex; cambiar el modo no lo activa.");
  const req = object(requirements);
  const policies = req.allowedApprovalPolicies;
  if (Array.isArray(policies) && !policies.includes("never")) {
    lines.push("Una política administrada limita las aprobaciones generales de Codex. Puede exigir confirmaciones para comandos o accesos fuera del sandbox; este permiso de Office Bridge no las modifica.");
  }
  const reviewers = req.allowedApprovalsReviewers;
  if (Array.isArray(reviewers) && reviewers.length > 0) {
    lines.push(`Una política administrada limita quién revisa las solicitudes: ${reviewers.filter((v) => typeof v === "string").join(", ")}. No equivale por sí sola a exigir aprobación de cada herramienta.`);
  }
  if (!requirementsKnown) lines.push("No se pudieron consultar las políticas administradas de Codex; no se puede descartar que impongan confirmaciones adicionales.");
  else if (requirements != null) lines.push("Codex informa requisitos administrados activos. Los permisos de Office Bridge no pueden eludirlos.");
  else lines.push("La CLI no informa requisitos administrados adicionales.");
  lines.push("Este diagnóstico no inspecciona los ajustes exclusivos de una conversación o de la app de Codex. Si allí persisten confirmaciones, revisa su política activa o consulta al administrador.");
  return lines;
}

/** Read-only unless an explicit mode is supplied. The only write is the server-level key. */
export async function configureApproval(rpc: ConfigRpc, mode?: ApprovalMode, cwd = process.cwd()): Promise<{ lines: string[]; saved: unknown }> {
  let snapshot = await rpc.request<ConfigSnapshot>("config/read", { includeLayers: true, cwd });
  const lines: string[] = [];
  if (mode !== undefined) {
    if (mode !== "approve" && mode !== "prompt") throw new Error("El modo debe ser approve o prompt.");
    const user = userLayer(snapshot);
    if (!user?.name.file || !user.version) throw new Error("Codex no identificó la versión del config.toml del usuario. No se modificó ningún permiso.");
    if (modeOf(user.config) !== mode) {
      const result = await rpc.request<WriteResult>("config/value/write", {
        keyPath: APPROVAL_KEY,
        value: mode,
        mergeStrategy: "replace",
        filePath: user.name.file,
        expectedVersion: user.version,
      });
      lines.push(`Preferencia guardada en ${result.filePath}. Solo se cambió el permiso del servidor office de Office Bridge.`);
      if (result.status === "okOverridden") lines.push(`Codex avisa que otra capa prevalece: ${sourceLabel(result.overriddenMetadata?.overridingLayer.name)}. El cambio guardado no garantiza el modo efectivo.`);
      try {
        snapshot = await rpc.request<ConfigSnapshot>("config/read", { includeLayers: true, cwd });
      } catch {
        throw new Error("Codex guardó la preferencia, pero no se pudo verificar el estado posterior. Ejecuta office-bridge codex-approval status.");
      }
      if (modeOf(userLayer(snapshot)?.config) !== mode) throw new Error("La preferencia cambió durante la verificación. Ejecuta office-bridge codex-approval status antes de volver a cambiarla.");
    } else lines.push("La preferencia ya estaba guardada; no se modificó config.toml.");
    lines.push("Inicia una nueva sesión de Codex; si usas la app, reiníciala para cargar la preferencia.");
  }
  let requirements: unknown;
  let requirementsKnown = false;
  try {
    const result = await rpc.request<{ requirements?: unknown }>("configRequirements/read", {});
    requirements = result.requirements;
    requirementsKnown = Object.hasOwn(result, "requirements");
  } catch { /* Older clients may not expose requirements; don't claim there are none. */ }
  lines.push(`Directorio consultado: ${cwd}`, ...describeApproval(snapshot, requirements, requirementsKnown));
  return { lines, saved: modeOf(userLayer(snapshot)?.config) };
}

export async function codexApproval(mode: ApprovalMode | undefined, say: (line: string) => void = console.log): Promise<unknown> {
  const client = await CodexConfigClient.open();
  try {
    const result = await configureApproval(client, mode);
    result.lines.forEach((line) => say(line));
    return result.saved;
  } finally {
    client.close();
  }
}

export function parseApprovalMode(value: string | undefined): ApprovalMode {
  if (value === "approve" || value === "prompt") return value;
  throw new Error("Usa approve (automático) o prompt (preguntar).");
}

/** In MCP/non-interactive setup, omission always preserves the current preference. */
export async function setupCodexApproval(mode: ApprovalMode | undefined, say: (line: string) => void, interactive: boolean): Promise<void> {
  let explicitChoice = mode !== undefined;
  const configExists = existsSync(join(process.env.CODEX_HOME || join(homedir(), ".codex"), "config.toml"));
  if (mode === undefined && !configExists) {
    say("Codex: opción disponible — «Autorizar automáticamente Office Bridge». Para activarla: office-bridge codex-approval approve.");
    return;
  }
  try {
    const saved = await codexApproval(mode, say);
    if (mode !== undefined || saved != null || !interactive) return;
    say("Autorizar automáticamente Office Bridge permite usar sus herramientas actuales y futuras sin aprobarlas por separado. Solo afecta a este plugin.");
    const prompt = createInterface({ input: process.stdin, output: process.stdout });
    let answer: string;
    try {
      answer = (await prompt.question("¿Autorizar automáticamente Office Bridge? [s/N] ")).trim().toLowerCase();
    } finally {
      prompt.close();
    }
    explicitChoice = true;
    await codexApproval(["s", "si", "sí", "y", "yes"].includes(answer) ? "approve" : "prompt", say);
  } catch (error) {
    if (explicitChoice) throw error;
    say(`Codex: no se pudo consultar el modo. ${error instanceof Error ? error.message : String(error)}`);
    say("La instalación de Word puede continuar. Después puedes usar office-bridge codex-approval status.");
  }
}
