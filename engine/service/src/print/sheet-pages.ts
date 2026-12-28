// Which pages of a workbook's drawing are each sheet's: LibreOffice marks the first page of each with a bookmark titled
// with the sheet's name.
import { openObjects } from "../core/pdf/objects/index.ts";
import { pageTree } from "../core/pdf/read/index.ts";
import { readOutline } from "../core/pdf/read/outline.ts";

/** A sheet's pages in the drawing: the first, from 0, and how many; none for a sheet that gave no page. */
export interface SheetSpan {
  readonly first: number;
  readonly count: number;
}

/** Each named sheet's pages; null when the drawing marks no sheet's first page. */
export async function sheetSpans(pdf: Uint8Array, names: readonly string[]): Promise<SheetSpan[] | null> {
  const opened = await openObjects(pdf);
  if (!opened.ok) return null;
  const pages = pageTree(opened.doc);
  const at = new Map(pages.map((p, i) => [p.key, i]));
  const outline = readOutline(opened.doc, pages);
  const firsts = names.map((n) => {
    const t = outline.find((o) => o.title === n)?.target ?? null;
    return t !== null && "page" in t ? (at.get(t.page) ?? null) : null;
  });
  if (firsts.every((f) => f === null)) return null;
  const starts = firsts.filter((f) => f !== null).sort((a, b) => a - b);
  return firsts.map((f) =>
    f === null ? { first: 0, count: 0 } : { first: f, count: (starts.find((s) => s > f) ?? pages.length) - f },
  );
}
