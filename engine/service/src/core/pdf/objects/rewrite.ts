// A whole new file: the base's header, the kept objects with their numbers, the changes, one cross-reference
// table and a trailer with no /Prev, so no earlier revision travels with it. An encrypted file's plain twin
// (crypt/decrypt.ts) and a document's rewrite (doc.ts) are written by it.
import type { ObjRef } from "@agentic-office/types";
import { carried, concat, indirect, place, tableText, type Placed } from "./append.ts";
import type { ObjectChange } from "./layer.ts";
import { serialize } from "./library.ts";
import { latin1Bytes } from "./syntax.ts";
import { pdfNum, refParts, type PdfValue } from "./value.ts";
import type { XrefChain } from "./xref.ts";

/** The base's "%PDF-x.y" line, then a comment of four bytes above 127 that marks the file as binary. */
function header(base: Uint8Array): Uint8Array {
  const line =
    /^%PDF-\d\.\d/u.exec(String.fromCharCode(...base.subarray(0, 16)))?.[0] ?? "%PDF-1.7";
  return concat([
    latin1Bytes(`${line}\n%`),
    Uint8Array.of(0xe2, 0xe3, 0xcf, 0xd3),
    latin1Bytes("\n"),
  ]);
}

export function rewriteFile(
  base: Uint8Array,
  chain: XrefChain,
  get: (ref: ObjRef) => PdfValue | null,
  keep: ReadonlySet<ObjRef>,
  changes: readonly ObjectChange[],
): Uint8Array {
  const changed = place(chain, changes);
  const replaced = new Set(changed.map((p) => p.num));
  const kept: Placed[] = [...keep].flatMap((ref) => {
    const { num, gen } = refParts(ref);
    const value = get(ref);
    return value === null || replaced.has(num) ? [] : [{ num, gen, value }];
  });
  const objects = [...kept, ...changed].sort((a, b) => a.num - b.num);
  const parts = [header(base)];
  let at = parts[0]?.length ?? 0;
  const size = objects.reduce((m, p) => Math.max(m, p.num + 1), 1);
  const entries = new Map<number, { at: number; gen: number } | "free">();
  for (let n = 0; n < size; n++) entries.set(n, "free");
  for (const p of objects) {
    const bytes = indirect(p);
    entries.set(p.num, { at, gen: p.gen });
    parts.push(bytes);
    at += bytes.length;
  }
  const trailer: PdfValue = {
    t: "dict",
    v: new Map([
      ["Size", pdfNum(size)],
      ...carried(chain).filter(([k, v]) => k !== "Info" || keepsRef(keep, v)),
    ]),
  };
  return concat([
    ...parts,
    latin1Bytes(`${tableText(entries)}trailer\n`),
    serialize(trailer),
    latin1Bytes(`\nstartxref\n${at}\n%%EOF\n`),
  ]);
}

const keepsRef = (keep: ReadonlySet<ObjRef>, v: PdfValue): boolean =>
  v.t !== "ref" || keep.has(v.v);
