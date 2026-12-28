// Which change of a call a refusal is of.
import type { RefusalReason } from "@agentic-office/contracts";
import type { Change } from "./change.ts";

/** Every string a reason holds, at any depth. */
function strings(x: unknown, out: string[] = []): string[] {
  if (typeof x === "string") out.push(x);
  else if (Array.isArray(x)) for (const y of x) strings(y, out);
  else if (typeof x === "object" && x !== null) for (const y of Object.values(x)) strings(y, out);
  return out;
}

/**
 * The op a refusal names: by its index, by the anchor the reason is of, by an issue's path, or by the first change
 * that names an anchor the reason holds (one it found the words in, say).
 */
export function namedOp(r: RefusalReason, changes: readonly Change[]): number | null {
  const n = changes.length;
  const rec = r as unknown as Record<string, unknown>;
  if (r.code === "batch_overlap") return r.second < n ? r.second : null;
  if (typeof rec.index === "number" && rec.index < n) return rec.index;
  const { anchor } = rec;
  const own =
    typeof anchor === "string" ? changes.findIndex((c) => c.anchors.includes(anchor)) : -1;
  if (own >= 0) return own;
  for (const s of strings(rec)) {
    const m = /\b(?:ops|edits|targets|blocks|masters)\.?\[?(\d+)\]?/u.exec(s);
    if (m !== null && Number(m[1]) < n) return Number(m[1]);
    // The ops after the first of a tool whose input is one op.
    const also = /\balso\[(\d+)\]/u.exec(s);
    if (also !== null && Number(also[1]) + 1 < n) return Number(also[1]) + 1;
  }
  const named = new Set(strings(rec));
  const hits = changes.flatMap((c, i) => (c.anchors.some((a) => named.has(a)) ? [i] : []));
  return hits.length >= 1 ? (hits[0] ?? null) : null;
}
