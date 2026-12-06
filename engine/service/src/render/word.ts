// A Word draft's drawn pages read against its blocks: the legend of each page, the page each anchor starts on, and
// the layout notes (word-notes.ts). The session gives the blocks and the text area (session/docx).
import type { PageLegend } from "@agentic-office/contracts/render";
import type { DrawnLine, DrawnPage, PagesRead } from "./facts.ts";
import { bodyLines, place, type Placement } from "./place.ts";
import { wordNotes, type PageStart } from "./word-notes.ts";
import type { WordLayout } from "./word-types.ts";

/** Top to bottom, then left to right: the order a person reads a page's lines in. */
const visual = (lines: readonly DrawnLine[]): DrawnLine[] =>
  [...lines].sort((a, b) => a.rect.top - b.rect.top || a.rect.x0 - b.rect.x0);

/** The first located paragraph of each table: where the table starts. */
function tableStarts(layout: WordLayout, placed: Placement): Map<string, number> {
  const out = new Map<string, number>();
  for (const b of layout.blocks) {
    if (b.cell === null || out.has(b.cell.table)) continue;
    const at = placed.located.get(b.anchor);
    if (at !== undefined) out.set(b.cell.table, at.from);
  }
  return out;
}

function legendOf(
  pages: readonly DrawnPage[],
  body: readonly (readonly DrawnLine[])[],
  layout: WordLayout,
  placed: Placement,
): PageLegend[] {
  const starts = new Map<number, { anchor: string; from: number }[]>();
  const add = (anchor: string, from: number): void => {
    const page = placed.pageAt(from);
    starts.set(page, [...(starts.get(page) ?? []), { anchor, from }]);
  };
  for (const b of layout.blocks) {
    const at = placed.located.get(b.anchor);
    if (b.cell === null && at !== undefined) add(b.anchor, at.from);
  }
  for (const [table, from] of tableStarts(layout, placed)) add(table, from);
  return pages.map((p, i) => {
    const lines = visual(body[i] ?? []);
    return {
      page: p.page,
      first: lines[0]?.text ?? null,
      last: lines.at(-1)?.text ?? null,
      starts: (starts.get(p.page) ?? []).sort((a, b) => a.from - b.from).map((s) => s.anchor),
      slide: null,
    };
  });
}

export function readWordPages(pages: readonly DrawnPage[], layout: WordLayout): PagesRead {
  const body = bodyLines(pages, layout.margins, layout.running);
  const placed = place(
    body,
    layout.blocks.filter((b) => b.text !== ""),
  );
  const tables = tableStarts(layout, placed);
  const order = layout.blocks.map((b) => b.anchor);
  const pageOf = (anchor: string): number => {
    const at = placed.located.get(anchor) ?? null;
    if (at !== null) return at.page;
    const table = tables.get(anchor);
    if (table !== undefined) return placed.pageAt(table);
    const row = layout.blocks.find((b) => b.cell?.row === anchor && placed.located.has(b.anchor));
    if (row !== undefined) return placed.located.get(row.anchor)?.page ?? 1;
    for (let i = order.indexOf(anchor) - 1; i >= 0; i--) {
      const before = placed.located.get(order[i] ?? "");
      if (before !== undefined) return before.page;
    }
    return 1;
  };
  const legend = legendOf(pages, body, layout, placed);
  const starts = (page: number): PageStart | null => {
    const anchor = legend[page - 1]?.starts[0];
    if (anchor === undefined) return null;
    return { anchor, breaks: layout.blocks.find((b) => b.anchor === anchor)?.breaks === true };
  };
  return {
    legend,
    notes: wordNotes({ pages, body, placed, layout }, starts),
    hidden: null,
    pageOf,
  };
}
