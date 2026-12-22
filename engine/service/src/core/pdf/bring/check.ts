// What a bring holds its written file to before anything is kept: the file's own bytes stand before one update that
// holds the notes and the lists of their pages alone, every reference in it resolves, and each note reads there as
// its copy has it, its look and its popup too.
import {
  checkNamedObjects,
  checkPrefix,
  checkXref,
  dictOf,
  openObjects,
  type ObjectChange,
  type ObjectDoc,
  type PdfValue,
} from "../objects/index.ts";
import type { ObjRef } from "@agentic-office/types";
import { resolve } from "../read/index.ts";
import type { BringFile } from "./annots.ts";
import type { Brought } from "./write.ts";

/** What a note names of its own file, which the bring writes as the file's, and what it leaves out (write.ts). */
const PER_FILE: ReadonlySet<string> = new Set(["P", "Parent", "IRT", "NM", "StructParent", "A", "AA"]);

/** Whether a value of one file reads as a value of another, each file's references followed. */
function alike(
  a: { readonly doc: ObjectDoc; readonly v: PdfValue | null | undefined },
  b: { readonly doc: ObjectDoc; readonly v: PdfValue | null | undefined },
  seen: Set<string>,
): boolean {
  if (a.v?.t === "ref" && b.v?.t === "ref") {
    const pair = `${a.v.v} ${b.v.v}`;
    if (seen.has(pair)) return true;
    seen.add(pair);
  }
  const [x, y] = [resolve(a.doc, a.v), resolve(b.doc, b.v)];
  if (x === null || y === null || x.t === "null" || y.t === "null")
    return (x === null || x.t === "null") === (y === null || y.t === "null");
  if (x.t === "array" && y.t === "array")
    return (
      x.v.length === y.v.length &&
      x.v.every((e, i) => alike({ doc: a.doc, v: e }, { doc: b.doc, v: y.v[i] }, seen))
    );
  const [p, q] = [dictOf(x), dictOf(y)];
  if (p === null || q === null) return JSON.stringify(plain(x)) === JSON.stringify(plain(y));
  const keys = [...new Set([...p.keys(), ...q.keys()])].filter((k) => !PER_FILE.has(k) && k !== "Length");
  if (!keys.every((k) => alike({ doc: a.doc, v: p.get(k) }, { doc: b.doc, v: q.get(k) }, seen)))
    return false;
  if (x.t !== "stream" || y.t !== "stream") return x.t === y.t;
  return x.v.raw.length === y.v.raw.length && x.v.raw.every((c, i) => c === y.v.raw[i]);
}

const plain = (v: PdfValue): unknown => (v.t === "str" ? [v.t, ...v.v] : [v.t, v.v]);

/** The first thing the written file has wrong, or null; with the file opened again. */
export async function checkBring(
  file: BringFile,
  copies: readonly BringFile[],
  bytes: Uint8Array,
  update: { readonly changes: readonly ObjectChange[]; readonly added: readonly ObjRef[] },
  brought: readonly Brought[],
): Promise<string | null> {
  const opened = await openObjects(bytes);
  if (!opened.ok) return `the written file does not open (${opened.refusal.reason})`;
  const next = opened.doc;
  for (const c of [
    checkPrefix(file.doc.bytes, bytes),
    checkNamedObjects(file.doc, next, update.changes, update.added),
    checkXref(file.doc, next),
  ])
    if (!c.ok) return c.detail;
  for (const b of brought) {
    const copy = copies[b.copy];
    const [was, now] = [
      { doc: copy?.doc ?? next, v: b.note.entry },
      { doc: next, v: { t: "ref" as const, v: b.ref } },
    ];
    if (!alike(was, now, new Set()))
      return `the note on page ${b.note.page + 1} "${b.note.text.slice(0, 60)}" does not read as its copy has it`;
  }
  return null;
}
