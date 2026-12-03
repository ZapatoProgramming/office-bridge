import type { DocumentHost } from "./host.js";
import { HOST_METHODS } from "./protocol.js";
import type { RpcPeer } from "./rpc.js";

/** Long-running host calls get more time than the default. */
const TIMEOUTS: Partial<Record<keyof typeof HOST_METHODS, number>> = {
  apply: 120_000,
  revert: 120_000,
  exportPdf: 180_000,
  read: 60_000,
  runScript: 60_000,
  createDocument: 60_000,
  loadBase: 60_000,
};

/** Exposes a DocumentHost over RPC (runs in the add-in). */
export function serveDocumentHost(peer: RpcPeer, host: DocumentHost): void {
  peer.handle(HOST_METHODS.info, () => host.info());
  peer.handle(HOST_METHODS.read, (p) => host.read(p as Parameters<DocumentHost["read"]>[0]));
  peer.handle(HOST_METHODS.listStyles, () => host.listStyles());
  peer.handle(HOST_METHODS.apply, (p) => host.apply(p as Parameters<DocumentHost["apply"]>[0]));
  peer.handle(HOST_METHODS.revert, (p) => host.revert(p as Parameters<DocumentHost["revert"]>[0]));
  peer.handle(HOST_METHODS.exportPdf, () => host.exportPdf());
  peer.handle(HOST_METHODS.getMetadata, () => host.getMetadata());
  peer.handle(HOST_METHODS.setMetadata, (p) => {
    const { key, value } = p as { key: string; value: string | null };
    return host.setMetadata(key, value);
  });
  peer.handle(HOST_METHODS.clearMetadata, () => host.clearMetadata());
  peer.handle(HOST_METHODS.save, (p) => host.save((p as { name?: string } | undefined) ?? {}));
  peer.handle(HOST_METHODS.runScript, (p) => host.runScript((p as { code: string }).code));
  peer.handle(HOST_METHODS.createDocument, (p) =>
    host.createDocument(p as Parameters<DocumentHost["createDocument"]>[0]),
  );
  peer.handle(HOST_METHODS.loadBase, (p) => host.loadBase(p as Parameters<DocumentHost["loadBase"]>[0]));
}

/** A DocumentHost whose calls travel over RPC to an add-in (runs in the daemon). */
export function createRemoteHost(peer: RpcPeer): DocumentHost {
  const call = <T>(name: keyof typeof HOST_METHODS, params?: unknown) =>
    peer.request<T>(HOST_METHODS[name], params, TIMEOUTS[name]);

  return {
    info: () => call("info"),
    read: (req) => call("read", req),
    listStyles: () => call("listStyles"),
    apply: (req) => call("apply", req),
    revert: (req) => call("revert", req),
    exportPdf: () => call("exportPdf"),
    getMetadata: () => call("getMetadata"),
    setMetadata: (key, value) => call("setMetadata", { key, value }),
    clearMetadata: () => call("clearMetadata"),
    save: (req) => call("save", req ?? {}),
    runScript: (code) => call("runScript", { code }),
    createDocument: (req) => call("createDocument", req),
    loadBase: (req) => call("loadBase", req),
  };
}
