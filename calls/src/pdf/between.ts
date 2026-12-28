// compare, of two PDFs: what is different between two states of a file, each read for itself.
import type { Refused } from "../types.ts";
import { changesOf } from "./compare.ts";
import { linesOf } from "./lines.ts";
import { opened } from "./open.ts";
import { facesOf, pairPages } from "./same-pages.ts";
import type { PdfCompared } from "./types.ts";

export async function comparePdf(old: Uint8Array, now: Uint8Array): Promise<PdfCompared | Refused> {
  const [was, is] = [await opened(old), await opened(now)];
  if (!was.ok) return { ok: false, refused: [was.refused] };
  if (!is.ok) return { ok: false, refused: [is.refused] };
  const [a, b] = [linesOf(was.read), linesOf(is.read)];
  return { ok: true, format: "pdf", notes: [], changes: changesOf(a, b, pairPages(facesOf(was.read.doc, a), facesOf(is.read.doc, b))).map((c) => c.change) };
}
