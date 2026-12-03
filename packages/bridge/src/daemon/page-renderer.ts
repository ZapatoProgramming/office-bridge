import { execFile } from "node:child_process";
import { mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { promisify } from "node:util";
import { BridgeError, type PageRenderer } from "@office-bridge/core";

const execFileAsync = promisify(execFile);
const RENDER_TIMEOUT_MS = 60_000;

/**
 * PDF pages → PNG with macOS's own PDFKit, through osascript (JavaScript for Automation): nothing to
 * install. Arguments: pdf path, output folder, width in px, first page, last page (1-based).
 */
const JXA = `ObjC.import('Foundation');
ObjC.import('Quartz');
ObjC.import('AppKit');
function run(argv) {
  const [pdfPath, outDir, widthStr, first, last] = argv;
  const doc = $.PDFDocument.alloc.initWithURL($.NSURL.fileURLWithPath(pdfPath));
  if (!doc || doc.isNil()) throw new Error('cannot open the PDF');
  const n = doc.pageCount;
  const from = Math.max(1, parseInt(first, 10));
  const to = Math.min(n, parseInt(last, 10));
  const width = parseInt(widthStr, 10);
  const files = [];
  for (let i = from; i <= to; i++) {
    const page = doc.pageAtIndex(i - 1);
    const box = page.boundsForBox($.kPDFDisplayBoxMediaBox);
    const size = $.NSMakeSize(width, Math.round(box.size.height * (width / box.size.width)));
    const img = page.thumbnailOfSizeForBox(size, $.kPDFDisplayBoxMediaBox);
    const rep = $.NSBitmapImageRep.imageRepWithData(img.TIFFRepresentation);
    const png = rep.representationUsingTypeProperties($.NSBitmapImageFileTypePNG, $.NSDictionary.dictionary);
    const file = outDir + '/page-' + i + '.png';
    png.writeToFileAtomically(file, true);
    files.push(file);
  }
  return JSON.stringify({ pages: Number(n), files: files });
}`;

export function createPageRenderer(platform: NodeJS.Platform = process.platform): PageRenderer {
  if (platform !== "darwin") {
    return {
      async render() {
        throw new BridgeError("UNSUPPORTED", "render_pages is only available on macOS for now.", {
          hint: "Use read_document with pages: true to see which page each block is on, or export_pdf with a path for the user to look at.",
        });
      },
    };
  }
  return {
    async render(pdfBase64, { first, last, widthPx }) {
      const dir = await mkdtemp(join(tmpdir(), "office-bridge-pages-"));
      try {
        const pdf = join(dir, "document.pdf");
        const script = join(dir, "render.js");
        await writeFile(pdf, Buffer.from(pdfBase64, "base64"));
        await writeFile(script, JXA);
        const { stdout } = await execFileAsync(
          "osascript",
          ["-l", "JavaScript", script, pdf, dir, String(widthPx), String(first), String(last)],
          { timeout: RENDER_TIMEOUT_MS, encoding: "utf8" },
        );
        const out = JSON.parse(stdout.trim()) as { pages: number; files: string[] };
        const images = await Promise.all(out.files.map(async (f) => (await readFile(f)).toString("base64")));
        // PDFKit's counts come through JavaScript for Automation as strings.
        return { pages: Number(out.pages), images };
      } catch (e) {
        if (e instanceof BridgeError) throw e;
        throw new BridgeError("HOST_ERROR", `Couldn't draw the pages: ${(e as Error).message.split("\n")[0]}`);
      } finally {
        await rm(dir, { recursive: true, force: true });
      }
    },
  };
}
