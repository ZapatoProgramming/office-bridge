const GUID_RE = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;

export interface ManifestValues {
  port: number;
  addinId: string;
  /** semver x.y.z; Office wants four parts. */
  version: string;
}

/** Office wants four-part versions: "0.1.0" → "0.1.0.0". */
export function officeVersion(version: string): string {
  const parts = version.split(".").map((n) => String(Number.parseInt(n, 10) || 0));
  while (parts.length < 4) parts.push("0");
  return parts.slice(0, 4).join(".");
}

export function renderManifest(template: string, v: ManifestValues): string {
  if (!GUID_RE.test(v.addinId)) throw new Error(`Add-in id must be a GUID (got "${v.addinId}").`);
  const values: Record<string, string> = {
    ADDIN_ID: v.addinId,
    VERSION: officeVersion(v.version),
    BASE: `https://localhost:${v.port}`,
  };
  return template.replace(/\{\{(\w+)\}\}/g, (m, key: string) => values[key] ?? m);
}
