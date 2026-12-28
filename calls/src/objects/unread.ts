// How a value from a caller, who may be in no typed language, is read: what it is, or a code and a sentence that says why it
// is not.
export type Given = Readonly<Record<string, unknown>>;
export type Read<T> = { readonly ok: true; readonly value: T } | { readonly ok: false; readonly code: string; readonly said: string };

export const no = (code: string, said: string): { ok: false; code: string; said: string } => ({ ok: false, code, said });
export const record = (x: unknown): Given | null => (typeof x === "object" && x !== null && !Array.isArray(x) ? (x as Given) : null);
export const only = (e: Given, keys: readonly string[]): boolean => Object.keys(e).every((k) => keys.includes(k));

/** A character that no XML, and so no Word file, can hold. */
export const UNHELD: RegExp = /[^\t\n\r\u{20}-\u{D7FF}\u{E000}-\u{FFFD}\u{10000}-\u{10FFFF}]/u;
