// read, of a PDF.
import type { ReadOptions, Refused } from "../types.ts";
import { factsOf } from "./facts.ts";
import { linesOf } from "./lines.ts";
import { opened } from "./open.ts";
import type { PdfReading } from "./types.ts";

export async function readPdfFile(file: Uint8Array, { part, page, find }: ReadOptions): Promise<PdfReading | Refused> {
  const pages = page === undefined ? undefined : new Set([page - 1]);
  const r = await opened(file, () => pages);
  if (!r.ok) return { ok: false, refused: [r.refused] };
  const sought = find?.toLowerCase();
  const lines = linesOf(r.read, pages).filter(
    (l) => (part === undefined || l.part === part) && (sought === undefined || l.text.toLowerCase().includes(sought)),
  );
  return { ok: true, format: "pdf", lines, facts: factsOf(r.read, pages) };
}
