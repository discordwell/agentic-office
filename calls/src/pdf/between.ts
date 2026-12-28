// compare, of two PDFs: what is different between two states of a file. Only the pages that differ are read.
import type { ObjectDoc } from "@agentic-office/service/core/pdf/objects";
import type { Refused } from "../types.ts";
import { changesOf, pairsOf, type Pair } from "./compare.ts";
import { linesOf } from "./lines.ts";
import { objectsOf, opened, refusalOf, type PagesOf, type Read } from "./open.ts";
import { facesOf, pairPages, unlike, withBlack, type PagesPaired } from "./same-pages.ts";
import { withFields } from "./touched.ts";
import type { PdfChange, PdfCompared, PdfLine } from "./types.ts";

/** A state of a file, read as far as it is asked. */
export interface State {
  readonly read: Read;
  readonly lines: readonly PdfLine[];
}
/** What became of one state of a file in another. */
export interface Difference {
  readonly pages: PagesPaired;
  /** Every line of both that was read, with the one it is in the other. */
  readonly pairs: readonly Pair[];
  readonly found: readonly { readonly change: PdfChange; readonly pair: Pair }[];
}

/** The states of a file, each held against the first: read are the pages of all that are not in one of them as they are in the first. */
export async function statesOf(files: readonly Uint8Array[]): Promise<{ readonly ok: true; readonly states: readonly State[] } | (Refused & { readonly file: number })> {
  const docs: ObjectDoc[] = [];
  for (const [file, bytes] of files.entries()) {
    const r = await objectsOf(bytes);
    if (!r.ok) return { ok: false, file, refused: [refusalOf(r.refusal)] };
    docs.push(r.doc);
  }
  const [first, ...others] = docs;
  const paired = others.map((doc) => pairPages(facesOf(first as ObjectDoc, []), facesOf(doc, [])));
  const other = others.map((doc, k) => unlike(first as ObjectDoc, doc, paired[k] as PagesPaired));
  const ofFirst = new Set(other.flatMap(([a]) => [...a]));
  const reads = [ofFirst, ...other.map(([, b], k) => new Set([...b, ...(paired[k]?.was ?? []).flatMap((i, j) => (i !== null && ofFirst.has(i) ? [j] : []))]))];
  const states: State[] = [];
  for (const [file, bytes] of files.entries()) {
    const pagesOf: PagesOf = (doc) => withFields(doc, reads[file] ?? new Set());
    const r = await opened(bytes, pagesOf);
    if (!r.ok) return { ok: false, file, refused: [r.refused] };
    states.push({ read: r.read, lines: linesOf(r.read) });
  }
  return { ok: true, states };
}

export function between(old: State, now: State): Difference {
  const pages = withBlack(pairPages(facesOf(old.read.doc, old.lines), facesOf(now.read.doc, now.lines)), old.read, now.read);
  const pairs = pairsOf(old.lines, now.lines, pages);
  return { pages, pairs, found: changesOf(old.lines, now.lines, pages, pairs) };
}

export async function comparePdf(old: Uint8Array, now: Uint8Array): Promise<PdfCompared | Refused> {
  const r = await statesOf([old, now]);
  if (!r.ok) return { ok: false, refused: r.refused };
  const [a, b] = r.states as [State, State];
  return { ok: true, format: "pdf", notes: [], changes: between(a, b).found.map((f) => f.change) };
}
