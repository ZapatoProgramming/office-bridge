/** The panel's only job is to show the connection and what the agent just did. */
export interface PanelUi {
  status(kind: "connecting" | "connected" | "offline" | "unsupported", text: string): void;
  docId(id: string): void;
  activity(label: string, ok: boolean): void;
}

const MAX_ITEMS = 8;

export function createUi(doc: Document = document): PanelUi {
  const statusEl = doc.getElementById("status")!;
  const docEl = doc.getElementById("doc-id")!;
  const listEl = doc.getElementById("activity")!;
  return {
    status(kind, text) {
      statusEl.dataset.kind = kind;
      statusEl.textContent = text;
    },
    docId(id) {
      docEl.textContent = id;
      docEl.hidden = false;
    },
    activity(label, ok) {
      const li = doc.createElement("li");
      li.dataset.ok = String(ok);
      const time = doc.createElement("time");
      time.textContent = new Date().toLocaleTimeString([], { hour: "2-digit", minute: "2-digit", second: "2-digit" });
      li.append(time, doc.createTextNode(` ${label}`));
      listEl.prepend(li);
      while (listEl.children.length > MAX_ITEMS) listEl.lastElementChild?.remove();
    },
  };
}
