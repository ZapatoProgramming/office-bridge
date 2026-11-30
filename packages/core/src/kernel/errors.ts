export const ERROR_CODES = [
  "NO_DOCUMENT",
  "AMBIGUOUS_DOCUMENT",
  "DOCUMENT_GONE",
  "BLOCK_NOT_FOUND",
  "STALE_BLOCK",
  "STYLE_NOT_FOUND",
  "UNSUPPORTED",
  "UNDO_UNAVAILABLE",
  "INVALID_OP",
  "HOST_ERROR",
  "TIMEOUT",
] as const;

export type ErrorCode = (typeof ERROR_CODES)[number];

export interface ErrorPayload {
  code: ErrorCode;
  message: string;
  hint?: string;
  details?: unknown;
}

/** What an agent should do next, per error code. Used when no specific hint is given. */
export const DEFAULT_HINTS: Record<ErrorCode, string> = {
  NO_DOCUMENT:
    "If the user named a local .docx, call open_document with its absolute path; otherwise ask the user to open the document in Word and the Office Bridge panel (Home tab). Do not fall back to editing files on disk.",
  AMBIGUOUS_DOCUMENT: "Several documents are connected. Pass `doc` with one of the ids from list_documents.",
  DOCUMENT_GONE: "The document was closed or its panel disconnected. Call list_documents again.",
  BLOCK_NOT_FOUND: "Ids are only valid during this Word session. Re-read the document with read_document.",
  STALE_BLOCK:
    "The user edited these blocks after you last read them. Re-read them, then retry; pass force: true only if the user agrees to overwrite.",
  STYLE_NOT_FOUND: "Use a style that exists in this document. Call list_styles to see them.",
  UNSUPPORTED: "This Word installation does not support the operation. Tell the user; do not work around it with files.",
  UNDO_UNAVAILABLE: "There is no agent batch that can be undone. The user can still use Undo in Word.",
  INVALID_OP: "Fix the request according to the message and the tool's input schema.",
  HOST_ERROR: "Word rejected the operation. Re-read the affected blocks before retrying.",
  TIMEOUT: "Word did not answer in time. Check that the panel is still open, then retry.",
};

export class BridgeError extends Error {
  readonly code: ErrorCode;
  readonly hint: string;
  readonly details: unknown;

  constructor(code: ErrorCode, message: string, opts: { hint?: string; details?: unknown } = {}) {
    super(message);
    this.name = "BridgeError";
    this.code = code;
    this.hint = opts.hint ?? DEFAULT_HINTS[code];
    this.details = opts.details;
  }

  toJSON(): ErrorPayload {
    const out: ErrorPayload = { code: this.code, message: this.message, hint: this.hint };
    if (this.details !== undefined) out.details = this.details;
    return out;
  }
}

export function isBridgeError(e: unknown): e is BridgeError {
  return e instanceof BridgeError;
}

function isErrorCode(v: unknown): v is ErrorCode {
  return typeof v === "string" && (ERROR_CODES as readonly string[]).includes(v);
}

export function toErrorPayload(e: unknown): ErrorPayload {
  if (isBridgeError(e)) return e.toJSON();
  if (e instanceof Error) return { code: "HOST_ERROR", message: e.message, hint: DEFAULT_HINTS.HOST_ERROR };
  return { code: "HOST_ERROR", message: String(e), hint: DEFAULT_HINTS.HOST_ERROR };
}

export function fromErrorPayload(p: unknown): BridgeError {
  if (p && typeof p === "object" && isErrorCode((p as ErrorPayload).code)) {
    const payload = p as ErrorPayload;
    const opts: { hint?: string; details?: unknown } = { details: payload.details };
    if (payload.hint !== undefined) opts.hint = payload.hint;
    return new BridgeError(payload.code, payload.message, opts);
  }
  return new BridgeError("HOST_ERROR", typeof p === "string" ? p : "Unknown error");
}
