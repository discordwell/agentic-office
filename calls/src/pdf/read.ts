// read, of a PDF.
import type { ReadOptions, Refused } from "../types.ts";
import { factsOf } from "./facts.ts";
import { linesOf } from "./lines.ts";
import { opened } from "./open.ts";
import { refuse } from "./said.ts";
import type { PdfReading } from "./types.ts";

export async function readPdf(file: Uint8Array, { only: alone, part, pages: wanted, find }: ReadOptions): Promise<PdfReading | Refused> {
  const pages = alone === "facts" ? [] : wanted;
  if (pages !== undefined && !(Array.isArray(pages) && pages.every(Number.isInteger))) return { ok: false, refused: [refuse(null, "pages_unread", "`pages` is a list of the numbers of pages, from 1")] };
  const only = pages === undefined ? undefined : new Set(pages.map((p) => p - 1));
  const r = await opened(file, () => only);
  if (!r.ok) return { ok: false, refused: [r.refused] };
  if (alone === "facts") return { ok: true, format: "pdf", lines: [], facts: factsOf(r.read, only) };
  const sought = find?.toLowerCase();
  const lines = linesOf(r.read).filter((l) => (part === undefined || l.part === part) && (sought === undefined || l.text.toLowerCase().includes(sought)));
  return { ok: true, format: "pdf", lines, facts: factsOf(r.read, only) };
}
