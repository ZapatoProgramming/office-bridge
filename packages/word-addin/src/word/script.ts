const AsyncFunction = Object.getPrototypeOf(async () => {}).constructor as new (
  ...args: string[]
) => (...a: unknown[]) => Promise<unknown>;

/** Escape hatch: the agent's code runs as the body of an async function(context, Word). */
export async function runScript(code: string): Promise<unknown> {
  return Word.run(async (context) => {
    const fn = new AsyncFunction("context", "Word", code);
    const result = await fn(context, Word);
    try {
      return JSON.parse(JSON.stringify(result ?? null)) as unknown;
    } catch {
      return String(result);
    }
  });
}
