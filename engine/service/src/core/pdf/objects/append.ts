// The appended update: the base's bytes unchanged, then only the named objects, then one cross-reference section in
// the form of the base's last one (a table after a table or a hybrid table, a stream after a stream, its objects
// never packed into object streams), whose trailer's /Prev is the base's last startxref. pdf-lib's own incremental
// save is not used: its snapshot marks the catalog changed, and its stream writer packs objects into object streams.
import { zlibSync } from "fflate";
import type { ObjRef } from "@agentic-office/types";
import type { ObjectChange, ObjectDoc } from "./layer.ts";
import { serialize } from "./library.ts";
import { latin1Bytes } from "./syntax.ts";
import { objRef, pdfArray, pdfName, pdfNum, refParts, type PdfValue } from "./value.ts";
import type { XrefChain } from "./xref.ts";

/** One object as it goes into a section. */
export interface Placed {
  readonly num: number;
  readonly gen: number;
  readonly value: PdfValue;
}

/**
 * Numbers for the changes: a changed object keeps its own, the k-th "new" one takes the next free number above the
 * base's size and the `fresh` numbers; a number `fresh` holds, above the base's size, is a new object kept under it
 * (notes/history.ts's folded update).
 */
export function place(
  chain: XrefChain,
  changes: readonly ObjectChange[],
  fresh: ReadonlySet<number> = new Set(),
): Placed[] {
  let next = [...fresh].reduce((m, n) => Math.max(m, n + 1), chain.size);
  const seen = new Set<number>();
  return changes.map((change) => {
    const { num, gen } = change.ref === "new" ? { num: next++, gen: 0 } : refParts(change.ref);
    if (seen.has(num)) throw new Error(`object ${num} is changed twice in one update`);
    seen.add(num);
    const live = chain.live.get(num)?.entry;
    const liveGen = live === undefined ? null : live.kind === "n" ? live.gen : 0;
    const kept = change.ref !== "new" && num >= chain.size && fresh.has(num);
    if (change.ref !== "new" && !chain.repaired && liveGen !== gen && !kept)
      throw new Error(`object ${change.ref} is not in use in the base, so it cannot be changed`);
    return { num, gen, value: change.value };
  });
}

/** `n g obj`, the value and `endobj`. */
export function indirect(p: Placed): Uint8Array {
  return concat([
    latin1Bytes(`${p.num} ${p.gen} obj\n`),
    serialize(p.value),
    latin1Bytes("\nendobj\n"),
  ]);
}

export function concat(parts: readonly Uint8Array[]): Uint8Array {
  const out = new Uint8Array(parts.reduce((n, p) => n + p.length, 0));
  let at = 0;
  for (const p of parts) {
    out.set(p, at);
    at += p.length;
  }
  return out;
}

/** Runs of consecutive numbers, as /Index and a table's subsections list them. */
export function runs(nums: readonly number[]): [number, number][] {
  const out: [number, number][] = [];
  for (const n of [...nums].sort((a, b) => a - b)) {
    const last = out.at(-1);
    if (last !== undefined && last[0] + last[1] === n) last[1]++;
    else out.push([n, 1]);
  }
  return out;
}

/** A table's entry lines: 20 bytes each. */
export function tableText(
  entries: ReadonlyMap<number, { at: number; gen: number } | "free">,
): string {
  let text = "xref\n";
  for (const [first, count] of runs([...entries.keys()])) {
    text += `${first} ${count}\n`;
    for (let n = first; n < first + count; n++) {
      const e = entries.get(n) ?? "free";
      text +=
        e === "free"
          ? `0000000000 ${n === 0 ? "65535" : "00000"} f\r\n`
          : `${String(e.at).padStart(10, "0")} ${String(e.gen).padStart(5, "0")} n\r\n`;
    }
  }
  return text;
}

/**
 * The comment each update these tools write starts with, which no reader acts on: a later save tells its own earlier
 * revisions by it, and folds them into one (notes/history.ts).
 */
export const OUR_UPDATE = "%ao update\n";
const MARK = latin1Bytes(OUR_UPDATE);

/** Whether revision `i` of the file starts with OUR_UPDATE: an update these tools wrote. */
export function ourRevision(doc: ObjectDoc, i: number): boolean {
  const span = doc.revisions[i];
  if (span === undefined) return false;
  let at = span.start;
  while (doc.bytes[at] === 0x0a || doc.bytes[at] === 0x0d) at++;
  return MARK.every((b, k) => doc.bytes[at + k] === b);
}

/** The trailer keys an update carries over from the base: /Root, /Info and /ID, never written themselves. */
export function carried(chain: XrefChain): [string, PdfValue][] {
  return ["Root", "Info", "ID"].flatMap((k) => {
    const v = chain.trailer.get(k);
    return v === undefined ? [] : [[k, v] as [string, PdfValue]];
  });
}

/**
 * `seal` is an encrypted file's: each object's strings and streams under its key, and the trailer keeps /Encrypt.
 * The section itself is never encrypted: a cross-reference stream is plain (ISO 32000-1 7.5.8.2).
 */
export function appendUpdate(
  base: Uint8Array,
  chain: XrefChain,
  changes: readonly ObjectChange[],
  seal: ((p: Placed) => PdfValue) | null,
  fresh?: ReadonlySet<number>,
): { readonly bytes: Uint8Array; readonly added: readonly ObjRef[] } {
  const placed = place(chain, changes, fresh);
  const last = base[base.length - 1];
  const parts: Uint8Array[] = [
    latin1Bytes(`${last === 0x0a || last === 0x0d ? "" : "\n"}${OUR_UPDATE}`),
  ];
  let at = base.length + (parts[0]?.length ?? 0);
  const offsets = new Map<number, { at: number; gen: number }>();
  for (const p of placed) {
    const bytes = indirect(seal === null ? p : { ...p, value: seal(p) });
    offsets.set(p.num, { at, gen: p.gen });
    parts.push(bytes);
    at += bytes.length;
  }
  const size = placed.reduce((m, p) => Math.max(m, p.num + 1), chain.size);
  const encrypt = chain.trailer.get("Encrypt");
  const keys: [string, PdfValue][] = [
    ...carried(chain),
    ...(seal === null || encrypt === undefined ? [] : [["Encrypt", encrypt] as [string, PdfValue]]),
  ];
  const tail =
    chain.sections[0]?.form === "stream"
      ? streamTail(chain, keys, offsets, size, at)
      : tableTail(chain, keys, offsets, size, at);
  const added = placed.filter((_, i) => changes[i]?.ref === "new").map((p) => objRef(p.num, p.gen));
  return { bytes: concat([base, ...parts, tail]), added };
}

function tableTail(
  chain: XrefChain,
  keys: readonly [string, PdfValue][],
  offsets: ReadonlyMap<number, { at: number; gen: number }>,
  size: number,
  at: number,
): Uint8Array {
  const entries = new Map<number, { at: number; gen: number } | "free">([[0, "free"], ...offsets]);
  const trailer: PdfValue = {
    t: "dict",
    v: new Map([["Size", pdfNum(size)], ...keys, ["Prev", pdfNum(chain.startxref)]]),
  };
  return concat([
    latin1Bytes(`${tableText(entries)}trailer\n`),
    serialize(trailer),
    latin1Bytes(`\nstartxref\n${at}\n%%EOF\n`),
  ]);
}

function streamTail(
  chain: XrefChain,
  keys: readonly [string, PdfValue][],
  offsets: ReadonlyMap<number, { at: number; gen: number }>,
  size: number,
  at: number,
): Uint8Array {
  const own = size;
  const rows = new Map(offsets).set(own, { at, gen: 0 });
  const width = Math.max(1, Math.ceil(Math.log2(at + 1) / 8));
  const nums = [...rows.keys()].sort((a, b) => a - b);
  const data = new Uint8Array(nums.length * (1 + width + 2));
  nums.forEach((n, i) => {
    const e = rows.get(n) ?? { at: 0, gen: 0 };
    const row = i * (3 + width);
    data[row] = 1;
    for (let k = 0; k < width; k++)
      data[row + 1 + k] = Math.floor(e.at / 256 ** (width - 1 - k)) % 256;
    data[row + 1 + width] = e.gen >> 8;
    data[row + 2 + width] = e.gen & 0xff;
  });
  const dict: [string, PdfValue][] = [
    ["Type", pdfName("XRef")],
    ["Size", pdfNum(own + 1)],
    ["W", pdfArray([pdfNum(1), pdfNum(width), pdfNum(2)])],
    ["Index", pdfArray(runs(nums).flatMap(([first, count]) => [pdfNum(first), pdfNum(count)]))],
    ...keys,
    ["Prev", pdfNum(chain.startxref)],
    ["Filter", pdfName("FlateDecode")],
  ];
  const object = indirect({
    num: own,
    gen: 0,
    value: { t: "stream", v: { dict: new Map(dict), raw: zlibSync(data) } },
  });
  return concat([object, latin1Bytes(`startxref\n${at}\n%%EOF\n`)]);
}
