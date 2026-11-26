// integrations/AGENTS.md is the same guidance as the Claude Code skill, for agents without skills.
// Generated during `npm run build`; edit the skill, not the output.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";

const root = join(dirname(fileURLToPath(import.meta.url)), "..");
const skill = readFileSync(join(root, "plugins", "claude-code", "skills", "word-live", "SKILL.md"), "utf8");
const body = skill.replace(/^---\n[\s\S]*?\n---\n+/, "");
const header =
  "<!-- Generated from plugins/claude-code/skills/word-live/SKILL.md by scripts/sync-agents-md.mjs. Do not edit. -->\n\n";
writeFileSync(join(root, "integrations", "AGENTS.md"), header + body);
console.log("integrations/AGENTS.md updated");
