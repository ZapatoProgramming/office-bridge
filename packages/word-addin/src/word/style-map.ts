import { BUILT_IN_STYLE_RE, type Align, type Run } from "@office-bridge/core";

export function headingBuiltIn(level: number): string {
  return `Heading${level}`;
}

const ALIGN: Record<Align, Word.Alignment | "Left" | "Centered" | "Right" | "Justified"> = {
  left: "Left",
  center: "Centered",
  right: "Right",
  justify: "Justified",
};

export function alignmentOf(a: Align): "Left" | "Centered" | "Right" | "Justified" {
  return ALIGN[a] as "Left" | "Centered" | "Right" | "Justified";
}

export function alignFromWord(a: string): Align | undefined {
  switch (a) {
    case "Centered":
      return "center";
    case "Right":
      return "right";
    case "Justified":
      return "justify";
    case "Left":
      return "left";
    default:
      return undefined;
  }
}

export interface FontProps {
  bold?: boolean;
  italic?: boolean;
  underline?: "Single" | "None";
  strikeThrough?: boolean;
  superscript?: boolean;
  subscript?: boolean;
  color?: string;
  highlightColor?: string;
  name?: string;
  size?: number;
}

/**
 * Font settings for a run: only what the run states. Anything unstated is left to the paragraph or
 * character style (forcing bold: false would strip the bold a heading style provides). Runs are
 * inserted as plain text first and formatted afterwards, so they don't inherit from each other.
 */
export function fontProps(r: Run): FontProps {
  const props: FontProps = {};
  if (r.bold !== undefined) props.bold = r.bold;
  if (r.italic !== undefined) props.italic = r.italic;
  if (r.underline !== undefined) props.underline = r.underline ? "Single" : "None";
  if (r.strike !== undefined) props.strikeThrough = r.strike;
  if (r.superscript !== undefined) props.superscript = r.superscript;
  if (r.subscript !== undefined) props.subscript = r.subscript;
  if (r.color) props.color = r.color.startsWith("#") ? r.color : `#${r.color}`;
  if (r.highlight) props.highlightColor = r.highlight;
  if (r.font) props.name = r.font;
  if (r.size) props.size = r.size;
  return props;
}

/** Sets a style by built-in id when it is one (locale-independent), else by local name. */
export function applyStyle(target: { style: string; styleBuiltIn: unknown }, name: string): void {
  if (BUILT_IN_STYLE_RE.test(name)) (target as { styleBuiltIn: string }).styleBuiltIn = name;
  else target.style = name;
}
