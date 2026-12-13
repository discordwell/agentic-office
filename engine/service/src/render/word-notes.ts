// A Word draft's layout notes, each one line, each a fact with numbers measured on
// the drawn pages. A note needs the text area, so a body whose sections draw different ones gets none but the page
// count. Each rule says nothing where its fact is in doubt: a missed note is quiet, a wrong one is a false
// statement.
import type { LayoutNote } from "@agentic-office/contracts/render";
import type { Rect } from "@agentic-office/types";
import type { DrawnLine, DrawnPage } from "./facts.ts";
import { keyOf } from "./pages.ts";
import type { Margins } from "./place.ts";
import type { WordBlock } from "./word-types.ts";
import {
  EDGE_SLACK,
  length,
  quote,
  tableExtents,
  type NoteContext,
  type TableExtent,
} from "./word-measure.ts";
import {
  cutFromTables,
  emptyLast,
  tableRows,
  tableSplits,
  tightAfterTables,
} from "./word-tables.ts";
import { keptWhole } from "../core/ops/table-keep.ts";

/** Past a margin by less than 3 mm a drawing is not noted: Word itself draws a table's borders a cell margin out. */
const MARGIN_SLACK = 8.5;
/** A last page whose content ends within this share of its text area's height holds little. */
const SHORT_SHARE = 0.25;
/** A page before the last whose content ends above this share of its text area is mostly empty. */
const EMPTY_SHARE = 0.5;
/** A split cell's text on the next page is looked for only when this much of it is left. */
const REST = 8;
/** Baselines closer than this, in points, are one line: cells side by side, a superscript. */
const SAME_LINE = 2;

const percent = (share: number): string => `${Math.round(share * 100)}%`;
const lines = (n: number): string => `${n} ${n === 1 ? "line" : "lines"}`;

const middle = (r: Rect): { x: number; y: number } => ({
  x: (r.x0 + r.x1) / 2,
  y: (r.top + r.bottom) / 2,
});

/** The lowest point of what the text area holds: its body lines and the objects drawn inside it; null when empty. */
function contentBottom(ctx: NoteContext, p: DrawnPage, m: Margins): number | null {
  const inside = (r: Rect): boolean => {
    const c = middle(r);
    return c.y >= m.top && c.y <= p.h - m.bottom && c.x >= 0 && c.x <= p.w;
  };
  const bottoms = [
    ...(ctx.body[p.page - 1] ?? []).map((l) => l.rect.bottom),
    ...p.objects.filter((o) => o.kind !== "text" && inside(o.rect)).map((o) => o.rect.bottom),
  ];
  return bottoms.length === 0 ? null : Math.min(Math.max(...bottoms), p.h - m.bottom);
}

const share = (bottom: number, p: DrawnPage, m: Margins): number =>
  (bottom - m.top) / (p.h - m.top - m.bottom);

/** Distinct baselines. */
function lineCount(body: readonly DrawnLine[]): number {
  const bases = body.map((l) => l.base).sort((a, b) => a - b);
  let n = 0;
  let last = -Infinity;
  for (const b of bases) {
    if (b - last > SAME_LINE) n++;
    last = b;
  }
  return n;
}

function shortLastPage(ctx: NoteContext, m: Margins): LayoutNote[] {
  const last = ctx.pages.at(-1);
  if (last === undefined || ctx.pages.length < 2) return [];
  const bottom = contentBottom(ctx, last, m);
  const page = last.page;
  if (bottom === null)
    return [
      {
        kind: "short_last_page",
        page,
        text: `page ${page}, the last, holds nothing in its text area`,
      },
    ];
  const used = share(bottom, last, m);
  if (used > SHORT_SHARE) return [];
  const n = lineCount(ctx.body[page - 1] ?? []);
  return [
    {
      kind: "short_last_page",
      page,
      text: `page ${page}, the last, holds ${lines(n)}: its content ends ${percent(used)} of the way down its text area`,
    },
  ];
}

/** The next block after `i` in reading order that the pages place. */
function nextPlaced(ctx: NoteContext, i: number): { block: WordBlock; page: number } | null {
  for (const block of ctx.layout.blocks.slice(i + 1)) {
    const at = ctx.placed.located.get(block.anchor);
    if (at !== undefined) return { block, page: at.page };
  }
  return null;
}

/** The table a body paragraph comes just before, as a caption does; null for any other block. */
function tableAfter(ctx: NoteContext, i: number): string | null {
  const b = ctx.layout.blocks[i];
  const next = ctx.layout.blocks[i + 1];
  if (b === undefined || b.cell !== null || b.kind !== "paragraph" || b.text === "") return null;
  // The table's own block comes first, then its cells' paragraphs.
  return next?.kind === "table" ? next.anchor : (next?.cell?.table ?? null);
}

/** A heading, or the paragraph just before a table. */
const leads = (ctx: NoteContext, i: number): boolean =>
  ctx.layout.blocks[i]?.kind === "heading" || tableAfter(ctx, i) !== null;

function leadText(ctx: NoteContext, i: number, b: WordBlock, page: number): string {
  const table = tableAfter(ctx, i);
  return table === null
    ? `page ${page} ends with the heading ${quote(b.text)} {${b.anchor}}; the text under it starts on page ${page + 1}`
    : `page ${page} ends with ${quote(b.text)} {${b.anchor}}, the line before the table {${table}}; the table starts on page ${page + 1}`;
}

function headingsAtPageEnd(ctx: NoteContext): LayoutNote[] {
  const out: LayoutNote[] = [];
  ctx.layout.blocks.forEach((b, i) => {
    const at = ctx.placed.located.get(b.anchor);
    if (!leads(ctx, i) || b.cell !== null || at === undefined || !at.whole) return;
    if (at.page >= ctx.pages.length) return;
    const onPage = ctx.placed.lines.filter((l) => l.page === at.page);
    const own = ctx.placed.linesIn(at.from, at.to);
    // The heading's text ends its last line, and no body line of the page comes after it, in the stream or below it.
    if (own.at(-1)?.to !== at.to || onPage.some((l) => l.from >= at.to)) return;
    const lowest = Math.max(...onPage.map((l) => l.line.rect.bottom));
    if (Math.max(...own.map((l) => l.line.rect.bottom)) < lowest - SAME_LINE) return;
    const next = nextPlaced(ctx, i);
    if (next?.page !== at.page + 1) return;
    out.push({
      kind: b.kind === "heading" ? "heading_at_page_end" : "caption_at_page_end",
      page: at.page,
      text: leadText(ctx, i, b, at.page),
    });
  });
  return out;
}

/** A heading or caption whose last line is this close to the foot of the text area, as a share of its height. */
const NEAR_FOOT = 0.15;

/**
 * A heading or caption near the foot of its page, not kept with what follows it, which starts on the same page: Word
 * sets lines a little apart from the converter, and where what follows moves on, the heading stays alone (whole with
 * its table here, stood alone at a page's foot in Word).
 */
function notKeptNearFoot(ctx: NoteContext, m: Margins): LayoutNote[] {
  const out: LayoutNote[] = [];
  ctx.layout.blocks.forEach((b, i) => {
    const at = ctx.placed.located.get(b.anchor);
    if (!leads(ctx, i) || b.keep || b.cell !== null || at === undefined || !at.whole) return;
    const p = ctx.pages[at.page - 1];
    const own = ctx.placed.linesIn(at.from, at.to);
    if (p === undefined || own.length === 0 || nextPlaced(ctx, i)?.page !== at.page) return;
    const foot = p.h - m.bottom;
    const below = foot - Math.max(...own.map((l) => l.line.rect.bottom));
    if (below < 0 || below > NEAR_FOOT * (foot - m.top)) return;
    const table = tableAfter(ctx, i);
    const what =
      table === null
        ? `the heading ${quote(b.text)} {${b.anchor}}`
        : `${quote(b.text)} {${b.anchor}}, the line before the table {${table}},`;
    const next = table === null ? "the text after it" : "the table";
    out.push({
      kind: "lead_not_kept",
      page: at.page,
      text: `page ${at.page}: ${what} ends ${length(below)} above the foot of the text area and is not kept with ${next}: where Word sets ${next} on the next page, it stays there alone`,
    });
  });
  return out;
}

interface Over {
  readonly margin: number;
  readonly edge: number;
  readonly side: "left" | "right";
}

function over(r: Rect, p: DrawnPage, m: Margins): Over | null {
  const right = r.x1 - (p.w - m.right);
  const left = m.left - r.x0;
  const side = right >= left ? "right" : "left";
  const margin = Math.max(right, left);
  if (margin < MARGIN_SLACK) return null;
  const edge = side === "right" ? r.x1 - p.w : -r.x0;
  return { margin, edge: edge > EDGE_SLACK ? edge : 0, side };
}

const overText = (o: Over): string =>
  `runs ${length(o.margin)} past the ${o.side} margin${o.edge > 0 ? `, ${length(o.edge)} of it past the page's edge, where it is cut off` : ""}`;

function tableNote(e: TableExtent, p: DrawnPage, m: Margins): string | null {
  const what = `page ${e.page}: the table {${e.table}}`;
  if (e.cut !== null)
    return `${what} runs past the ${e.cut} margin and off the page's edge, where it is cut off`;
  const o = over(e.rect, p, m);
  return o === null ? null : `${what} ${overText(o)}`;
}

function overflows(ctx: NoteContext, m: Margins): LayoutNote[] {
  const out: LayoutNote[] = [];
  const edged = new Set<number>();
  for (const e of tableExtents(ctx)) {
    const p = ctx.pages[e.page - 1];
    const text = p === undefined ? null : tableNote(e, p, m);
    if (text === null) continue;
    if (e.cut !== null) edged.add(e.page);
    out.push({ kind: "past_text_area", page: e.page, text });
  }
  for (const p of ctx.pages)
    for (const image of p.objects.filter((x) => x.kind === "image")) {
      const y = middle(image.rect).y;
      if (y < m.top || y > p.h - m.bottom) continue;
      const o = over(image.rect, p, m);
      if (o === null) continue;
      if (o.edge > 0) edged.add(p.page);
      out.push({
        kind: "past_text_area",
        page: p.page,
        text: `page ${p.page}: a picture ${overText(o)}`,
      });
    }
  for (const p of ctx.pages) {
    if (p.cut.length === 0 || edged.has(p.page)) continue;
    const side = p.cut.some((r) => r.x1 > p.w) ? "right" : "left";
    out.push({
      kind: "past_page_edge",
      page: p.page,
      text: `page ${p.page}: text runs off the ${side} edge of the page, where it is cut off`,
    });
  }
  return out;
}

/** The page a cell paragraph's text runs on to, when it starts on one page and the stream holds the rest of it on
 * the next, before the next row; else null. */
function continuedOn(ctx: NoteContext, i: number): number | null {
  const b = ctx.layout.blocks[i];
  const at = b === undefined ? undefined : ctx.placed.located.get(b.anchor);
  if (b?.cell === null || b === undefined || at === undefined || at.whole) return null;
  const rest = keyOf(b.text).slice(at.to - at.from);
  if (rest.length < REST) return null;
  const nextRow = ctx.layout.blocks
    .slice(i + 1)
    .find((x) => x.cell !== null && x.cell.row !== b.cell?.row && ctx.placed.located.has(x.anchor));
  const limit =
    nextRow === undefined ? Infinity : (ctx.placed.located.get(nextRow.anchor)?.from ?? Infinity);
  const found = ctx.placed.stream.indexOf(rest, at.to);
  if (found < 0 || found >= limit || ctx.placed.pageAt(found) !== at.page + 1) return null;
  return at.page + 1;
}

/**
 * A row whose paragraphs start on two pages, or one of whose paragraphs runs on to the next page, is split. A header
 * row that repeats is left out, since its text is drawn again on the next page; the rows under it are not.
 */
function rowSplits(ctx: NoteContext): LayoutNote[] {
  const rows = new Map<string, { table: string; pages: number[] }>();
  ctx.layout.blocks.forEach((b, i) => {
    const at = ctx.placed.located.get(b.anchor);
    if (b.cell === null || b.cell.header || at === undefined) return;
    const row = rows.get(b.cell.row) ?? { table: b.cell.table, pages: [] };
    const more = continuedOn(ctx, i);
    row.pages.push(at.page);
    if (more !== null) row.pages.push(more);
    rows.set(b.cell.row, row);
  });
  const out: LayoutNote[] = [];
  for (const [row, r] of rows) {
    const first = Math.min(...r.pages);
    const last = Math.max(...r.pages);
    if (last === first) continue;
    out.push({
      kind: "row_split",
      page: first,
      text: `page ${first}: the row {${row}} of the table {${r.table}} is split, running on to page ${last}`,
    });
  }
  return out;
}

/** The first block that starts on a page, and whether the file starts a new page before it. */
export interface PageStart {
  readonly anchor: string;
  readonly breaks: boolean;
}

function emptyBeforeBreak(
  ctx: NoteContext,
  m: Margins,
  starts: (page: number) => PageStart | null,
): LayoutNote[] {
  const out: LayoutNote[] = [];
  for (const p of ctx.pages.slice(0, -1)) {
    const bottom = contentBottom(ctx, p, m);
    const used = bottom === null ? 0 : share(bottom, p, m);
    if (used >= EMPTY_SHARE) continue;
    const next = starts(p.page + 1);
    const why = next?.breaks === true ? ", where the file starts a new page" : "";
    const then = next === null ? "" : `; page ${p.page + 1} starts with {${next.anchor}}`;
    const what =
      bottom === null
        ? `page ${p.page} holds nothing in its text area`
        : `page ${p.page}'s content ends ${percent(used)} of the way down its text area`;
    out.push({ kind: "empty_before_break", page: p.page, text: `${what}${why}${then}` });
  }
  return out;
}

/** A page whose content ends above this share of its text area, the next page starting with a kept block, left a
 * large blank: the block moved there whole with what it is kept with. */
const MOVED_SHARE = 0.85;

/**
 * A page that ends well short of its foot because the heading, kept block or table that starts the next page moved
 * there whole. Below EMPTY_SHARE, emptyBeforeBreak says it.
 */
function movedWhole(
  ctx: NoteContext,
  m: Margins,
  starts: (page: number) => PageStart | null,
): LayoutNote[] {
  const out: LayoutNote[] = [];
  for (const p of ctx.pages.slice(0, -1)) {
    const bottom = contentBottom(ctx, p, m);
    const used = bottom === null ? 0 : share(bottom, p, m);
    const next = starts(p.page + 1);
    const b = ctx.layout.blocks.find((x) => x.anchor === next?.anchor);
    if (used < EMPTY_SHARE || used >= MOVED_SHARE || next === null || next.breaks) continue;
    // A table moves whole when its rows are kept with the next (the folder's [kept on one page]); one the save's rule
    // keeps whole (keptWhole) is not asked to split.
    const table =
      b?.kind === "table" && ctx.layout.blocks.some((x) => x.cell?.table === b.anchor && x.keep);
    if (b === undefined || (b.kind !== "heading" && !table && !b.keep)) continue;
    if (b.kind === "table" && keptWhole(tableRows(ctx, b.anchor).size)) continue;
    const what = b.kind === "table" ? `the table {${b.anchor}}` : `{${b.anchor}}`;
    const kept = b.kind === "table" ? "kept on one page" : "kept with the text after it";
    // The note names a way out of the blank, not only the blank.
    const choice =
      b.kind === "table"
        ? "let it split with its header row repeated, shorten the text above, or move it"
        : "let what it is kept with split, shorten the text above, or move it";
    out.push({
      kind: "moved_whole",
      page: p.page,
      text: `page ${p.page}'s content ends ${percent(used)} of the way down its text area: ${what}, which starts page ${p.page + 1}, is ${kept}, and moved there whole; ${choice}`,
    });
  }
  return out;
}

/** Every note but the page count, in page order. `starts` gives the first block that starts on a page. */
export function wordNotes(
  ctx: NoteContext,
  starts: (page: number) => PageStart | null,
): LayoutNote[] {
  const m = ctx.layout.margins;
  if (m === null) return [];
  return [
    ...headingsAtPageEnd(ctx),
    ...notKeptNearFoot(ctx, m),
    ...overflows(ctx, m),
    ...rowSplits(ctx),
    ...tableSplits(ctx, m),
    ...tightAfterTables(ctx),
    ...cutFromTables(ctx),
    ...emptyBeforeBreak(ctx, m, starts),
    ...movedWhole(ctx, m, starts),
    ...shortLastPage(ctx, m),
    ...emptyLast(ctx, m),
  ].sort((a, b) => (a.page ?? 0) - (b.page ?? 0));
}
