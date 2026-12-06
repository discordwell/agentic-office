// The ids a new comment takes. Its w:id is above every id in the package, which keeps it clear of bookmark and
// revision ids too. w14:paraId stays below 0x80000000 and w16cid:durableId below 0x7FFFFFFF, each
// unique in the package. Both are drawn from a hash of the operation, so a replay writes the same ids.
import type { OpenDocument } from "@agentic-office/contracts";
import { packageParts } from "../opc/index.ts";

export const PARA_LIMIT = 0x80000000;
export const DURABLE_LIMIT = 0x7fffffff;

const PARA = /(?:^|[\s<])(?:[\w.-]+:)?paraId\s*=\s*(["'])([0-9A-Fa-f]{1,8})\1/g;
const DURABLE = /(?:^|[\s<])(?:[\w.-]+:)?durableId\s*=\s*(["'])([0-9A-Fa-f]{1,8})\1/g;

export const hex8 = (n: number): string => n.toString(16).toUpperCase().padStart(8, "0");

/** Every paraId and durableId any XML part holds, as eight upper-case hex digits. */
export function usedIds(doc: OpenDocument): { para: Set<string>; durable: Set<string> } {
  const para = new Set<string>();
  const durable = new Set<string>();
  for (const part of packageParts(doc)) {
    const text = part.xml?.text;
    if (text === undefined) continue;
    for (const m of text.matchAll(PARA)) para.add(hex8(Number.parseInt(m[2] ?? "0", 16)));
    for (const m of text.matchAll(DURABLE)) durable.add(hex8(Number.parseInt(m[2] ?? "0", 16)));
  }
  return { para, durable };
}

/** FNV-1a, 32 bits: a spread of the seed, not a secret. */
function fnv(seed: string): number {
  let h = 0x811c9dc5;
  for (let i = 0; i < seed.length; i++) {
    h ^= seed.charCodeAt(i);
    h = Math.imul(h, 0x01000193) >>> 0;
  }
  return h;
}

/** Hex ids from 1 to below `limit`, each unused, the first free one at or after the seed's hash. */
export class HexIds {
  private readonly used: Set<string>;
  private readonly limit: number;

  constructor(used: Set<string>, limit: number) {
    this.used = used;
    this.limit = limit;
  }

  next(seed: string): string {
    let n = (fnv(seed) % (this.limit - 1)) + 1;
    while (this.used.has(hex8(n))) n = n + 1 >= this.limit ? 1 : n + 1;
    const id = hex8(n);
    this.used.add(id);
    return id;
  }
}
