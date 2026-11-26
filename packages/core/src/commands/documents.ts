import { z } from "zod";
import { requireCapability } from "../kernel/capabilities.js";
import { BridgeError } from "../kernel/errors.js";
import type { DocEntry } from "../kernel/registry.js";
import { ContentMode, DocId } from "../hosts/word/model.js";
import { defineCommand, isCloudUrl, requireAbsolute } from "./types.js";

function summary(e: DocEntry) {
  return {
    id: e.id,
    title: e.hello.title,
    url: e.hello.url,
    cloud: isCloudUrl(e.hello.url),
    app: e.hello.app,
    platform: e.hello.platform,
    capabilities: e.hello.capabilities,
  };
}

export const listDocuments = defineCommand({
  name: "list_documents",
  description:
    "List the Word documents currently open with the Office Bridge panel connected. Call this first. " +
    "`cloud: true` means the file lives in OneDrive/SharePoint and AutoSave may save every change immediately.",
  input: z.object({}),
  async run(ctx) {
    const documents = ctx.registry.list().map(summary);
    return documents.length
      ? { documents }
      : {
          documents,
          hint: "No document is connected. Ask the user to open Word and the Office Bridge panel (Home tab).",
        };
  },
});

export const documentInfo = defineCommand({
  name: "document_info",
  description:
    "Facts about one document: title, path, unsaved changes, page count (when supported), sections, " +
    "which headers/footers have content, capabilities and agent metadata keys.",
  input: z.object({ doc: DocId.optional() }),
  async run(ctx, input) {
    const entry = ctx.registry.resolve(input.doc);
    const info = await ctx.registry.enqueue(entry, () => entry.host.info());
    return { ...summary(entry), ...info };
  },
});

export const newDocument = defineCommand({
  name: "new_document",
  description:
    "Create a document, blank or based on an existing .docx (styles, theme, header, footer and logo carry over). " +
    "mode new_window (default) opens a new Word window: the user must open the Office Bridge panel there, " +
    "and the result says when it connected. mode into loads the base into an already connected, empty document. " +
    "With `from`, `content` is required: keep (whole body as a starting draft), outline (headings only, as a skeleton) " +
    "or clear (formatting only). Agent metadata of the base is never inherited. Nothing is written to disk.",
  input: z.object({
    from: z.string().optional().describe("Absolute path of the base .docx"),
    content: ContentMode.optional().describe("Required with from: keep | outline | clear"),
    mode: z.enum(["new_window", "into"]).default("new_window"),
    doc: DocId.optional().describe(
      "into: the empty document to load into. new_window: any connected document (Word needs one to open the window).",
    ),
  }),
  async run(ctx, input) {
    if (input.from !== undefined) requireAbsolute(input.from, "from");
    if (input.from !== undefined && input.content === undefined) {
      throw new BridgeError("INVALID_OP", "content is required with from: keep, outline or clear.", {
        hint: "If the user didn't say whether to keep the base's text, ask them.",
      });
    }
    const content = input.content ?? "keep";

    if (input.mode === "into") {
      if (input.from === undefined) throw new BridgeError("INVALID_OP", "mode into needs from.");
      const entry = ctx.registry.resolve(input.doc);
      requireCapability(entry.hello.capabilities, "insertFile", entry.hello.platform);
      const info = await entry.host.info();
      if (!info.empty) {
        throw new BridgeError("INVALID_OP", `${entry.id} is not empty; mode into only loads into an empty document.`, {
          hint: "Use mode new_window, or ask the user to open an empty document.",
        });
      }
      const base64 = await ctx.files.readBase64(input.from);
      await ctx.registry.enqueue(entry, async () => {
        await entry.host.loadBase({ base64, content });
        await entry.host.clearMetadata();
      });
      entry.journal.barrier("new_document (into)");
      return { doc: entry.id, status: "loaded" };
    }

    const source = input.doc !== undefined ? ctx.registry.resolve(input.doc) : ctx.registry.list()[0];
    if (!source) {
      throw new BridgeError("NO_DOCUMENT", "Word needs one connected document to open a new window.", {
        hint: "Ask the user to open any document in Word with the Office Bridge panel, or to create the document themselves.",
      });
    }
    requireCapability(source.hello.capabilities, "hiddenDocument", source.hello.platform);
    const base64 = input.from !== undefined ? await ctx.files.readBase64(input.from) : undefined;
    const known = new Set(ctx.registry.list().map((d) => d.id));
    const waiting = ctx.registry.waitForNew(known, ctx.config.newDocTimeoutMs);
    await ctx.registry.enqueue(source, () =>
      source.host.createDocument(base64 !== undefined ? { base64, content } : { content }),
    );
    const created = await waiting;
    if (!created) {
      return {
        status: "waiting_for_panel",
        hint:
          "A new Word window opened. Ask the user to open the Office Bridge panel in it (Home tab), " +
          "then call list_documents to get its id.",
      };
    }
    if (input.from !== undefined) await ctx.registry.enqueue(created, () => created.host.clearMetadata());
    return { doc: created.id, status: "connected" };
  },
});

export const saveDocument = defineCommand({
  name: "save_document",
  description:
    "Save the document in Word (same as the user pressing Save). Only call this when the user asks. " +
    "A never-saved document shows Word's Save dialog.",
  input: z.object({ doc: DocId.optional() }),
  async run(ctx, input) {
    const entry = ctx.registry.resolve(input.doc);
    await ctx.registry.enqueue(entry, () => entry.host.save());
    return { doc: entry.id, saved: true };
  },
});
