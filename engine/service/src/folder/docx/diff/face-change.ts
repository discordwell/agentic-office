// What a face change asks of format_runs: each field that differs is set to its new value, or taken off with null,
// so its styles' value shows.
import type { RunLook } from "@agentic-office/contracts";
import { faceKey } from "@agentic-office/contracts/marks";

/** The format_runs fields a face change sets. */
export interface FaceFields {
  readonly color?: string | null;
  readonly highlight?: string | null;
  readonly font?: string | null;
  readonly size?: number | null;
}
const FIELDS = ["font", "size", "color", "highlight"] as const;

/** The fields that take a text from face `was` to face `now`, or null when they show alike. */
export function faceChange(was: RunLook | undefined, now: RunLook | undefined): FaceFields | null {
  if (faceKey(was) === faceKey(now)) return null;
  const out: { -readonly [K in keyof FaceFields]: FaceFields[K] } = {};
  for (const k of FIELDS) {
    const [a, b] = [was?.[k], now?.[k]];
    const same =
      typeof a === "string" && typeof b === "string"
        ? a.toLowerCase() === b.toLowerCase()
        : a === b;
    if (same) continue;
    if (k === "size") out.size = typeof b === "number" ? b : null;
    else out[k] = typeof b === "string" ? b : null;
  }
  return Object.keys(out).length === 0 ? null : out;
}
