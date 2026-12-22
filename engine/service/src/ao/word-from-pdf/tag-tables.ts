// The tables a PDF's own tags name (ao/book-from-pdf/tagged.ts) as its pages hold them: each page's rows a table of its
// own, a row the page's end cuts in both, which cell-grid.ts puts together again. Its blank rows and columns stay, as
// someone means to fill them in.
import type { PdfModel, TextLine } from "../../core/pdf/read/index.ts";
import { headsAgain } from "../book-from-pdf/found.ts";
import type { RawCell, RawTable } from "../book-from-pdf/raw.ts";
import type { TaggedTable } from "../book-from-pdf/tagged.ts";
import type { RawUnit } from "./read.ts";

/** The tables a page's units have from the tags, and the lines that leave them as heading rows said again. */
export interface OfTags {
  readonly found: readonly { readonly page: number; readonly lines: readonly TextLine[]; readonly table: RawTable }[];
  readonly used: ReadonlySet<TextLine>;
  readonly repeated: readonly { readonly page: number; readonly text: string }[];
}

/** The first row with words on a page: one that starts there, where one does, rather than a cell of several rows that goes on there. */
function firstOn(cells: readonly RawCell[]): number {
  const single = cells.filter((c) => c.rows === 1);
  return Math.min(...(single.length > 0 ? single : cells).map((c) => c.row));
}

/** A table's rows page by page, a page's blank rows with the rows over them; null where a page's words are of rows another page's stand between. */
function byPage(t: TaggedTable): RawTable[] | null {
  const pages = Array.from({ length: t.last - t.page + 1 }, (_, k) => t.page + k).flatMap((page) => {
    const cells = t.cells.map((c) => ({ ...c, words: c.words.filter((w) => w.page === page) }));
    const own = cells.filter((c) => c.words.length > 0);
    return own.length === 0 ? [] : [{ page, cells, from: firstOn(own), to: Math.max(...own.map((c) => c.row)), least: Math.min(...own.map((c) => c.row)) }];
  });
  const out = pages.map(({ page, cells, from, to }, k): RawTable => {
    const next = pages[k + 1];
    const start = k === 0 ? 0 : from;
    const end = next === undefined ? t.rows - 1 : Math.max(to, next.from - 1);
    return {
      ...t,
      page,
      last: page,
      rows: end - start + 1,
      cells: cells.flatMap((c) => (c.row < start || c.row > end ? [] : [{ ...c, row: c.row - start, rows: Math.min(c.rows, end - c.row + 1) }])),
      head: k === 0 ? t.head : 0,
      lines: new Set([...t.lines].filter((l) => cells.some((c) => c.words.some((w) => w.line === l)))),
      doubts: t.doubts.flatMap((d) => (d.row < start || d.row > end || (k > 0 && d.row === from && pages[k - 1]?.to === from) ? [] : [{ ...d, row: d.row - start }])),
      part: { of: t, from: start },
    };
  });
  const inTurn = pages.every((p, k) => p.least >= (k === 0 ? 0 : p.from) && (k === 0 || p.from >= (pages[k - 1]?.to ?? 0)));
  return inTurn ? out : null;
}

/** Whether a table is a page's layout: a heading of the text stands in it. */
const holdsHeading = (t: RawTable, headings: ReadonlySet<TextLine>): boolean => [...t.lines].some((l) => headings.has(l));

export function ofTags(tables: readonly TaggedTable[], units: readonly RawUnit[], model: PdfModel, running: ReadonlySet<TextLine>): OfTags {
  const standing = new Set(units.flatMap((u) => u.lines));
  const headings = new Set(units.flatMap((u) => (u.k === "heading" && /^H\d?$/u.test(u.tag ?? "") ? u.lines : [])));
  const shared = (t: TaggedTable): boolean => tables.some((o) => o !== t && [...t.lines].some((l) => o.lines.has(l)));
  const own = tables.flatMap((t) => {
    const parts = byPage(t);
    const whole = parts?.every((p) => [...p.lines].every((l) => standing.has(l) && !running.has(l))) === true;
    return parts === null || !whole || shared(t) || holdsHeading(t, headings) ? [] : [{ t, parts }];
  });
  const cells = new Set(own.flatMap(({ parts }) => parts.flatMap((p) => [...p.lines])));
  const again = own.flatMap(({ t }) => [
    ...headsAgain(t, model).map((line) => ({ line, page: model.pages.findIndex((p) => p.lines.includes(line)) + 1 })),
    ...t.again.map((w) => ({ line: w.line, page: w.page })),
  ]);
  const lines = new Map(again.flatMap(({ line, page }) => (standing.has(line) && !cells.has(line) && !running.has(line) ? [[line, page] as const] : [])));
  return {
    found: own.flatMap(({ parts }) => parts.map((table) => ({ page: table.page, lines: [...table.lines], table }))),
    used: new Set(lines.keys()),
    repeated: [...lines].map(([line, page]) => ({ page, text: line.text })),
  };
}
