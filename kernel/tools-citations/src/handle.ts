import type { Handle } from "./types.ts";

// Nine digits keep every handle a safe integer. A session with a billion anchors is not a case to serve.
export const HANDLE_SOURCE = "S[1-9][0-9]{0,8}";
const HANDLE = new RegExp(`^${HANDLE_SOURCE}$`);

export function formatHandle(n: number): Handle {
  if (!Number.isInteger(n) || n < 1 || n > 999_999_999) {
    throw new RangeError(`a handle number is a whole number from 1 to 999999999, not ${String(n)}`);
  }
  return `S${n}`;
}

export function handleNumber(text: string): number | null {
  return HANDLE.test(text) ? Number(text.slice(1)) : null;
}

export function isHandle(text: string): text is Handle {
  return HANDLE.test(text);
}
