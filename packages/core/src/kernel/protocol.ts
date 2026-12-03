/** Wire protocol between the daemon and an add-in instance (one per open document). */

export const PROTOCOL_VERSION = 1;

export interface Capabilities {
  /** WordApi 1.6: stable paragraph ids, paragraph events. Required. */
  api16: boolean;
  /** WordApiDesktop 1.2: page count. */
  pages: boolean;
  /** getFileAsync(Pdf). */
  pdf: boolean;
  /** WordApiHiddenDocument 1.3: createDocument + edit before open. */
  hiddenDocument: boolean;
  /** WordApi 1.5: document.insertFileFromBase64 with import options. */
  insertFile: boolean;
  /** WordApiDesktop 1.3: font.reset(), so new paragraphs don't inherit the anchor's direct formatting. */
  fontReset?: boolean;
  /** WordApiDesktop 1.4: window.activate(), so a PDF export takes this document and not the front one. */
  activate?: boolean;
}

export interface Hello {
  protocol: number;
  app: "word";
  addinVersion: string;
  /** Office.context.platform, e.g. "Mac", "PC", "OfficeOnline". */
  platform: string;
  /** Office.context.document.url; empty for a document never saved. */
  url: string;
  title: string;
  /** Random per panel instance; survives a panel reload, not a Word restart. */
  sessionKey: string;
  capabilities: Capabilities;
}

export interface Welcome {
  id: string;
}

export const ADDIN_HELLO = "addin.hello";
export const ADDIN_WELCOME = "addin.welcome";

export const HOST_METHODS = {
  info: "host.info",
  read: "host.read",
  listStyles: "host.listStyles",
  apply: "host.apply",
  revert: "host.revert",
  exportPdf: "host.exportPdf",
  getMetadata: "host.getMetadata",
  setMetadata: "host.setMetadata",
  clearMetadata: "host.clearMetadata",
  save: "host.save",
  runScript: "host.runScript",
  createDocument: "host.createDocument",
  loadBase: "host.loadBase",
} as const;
