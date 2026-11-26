// core compiles with lib ES2022 and no ambient types, so it cannot use Node or DOM APIs by accident.
// These are the only host globals it relies on; both Node and browsers provide them.
declare function setTimeout(handler: () => void, timeout?: number): unknown;
declare function clearTimeout(id: unknown): void;
declare function queueMicrotask(cb: () => void): void;
