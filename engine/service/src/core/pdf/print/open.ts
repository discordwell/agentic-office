// Room made between two printed lines: what stands under the place goes down as it stands, as far as the page has room
// for it, up to what must stay: a footer, a picture, a field, or lines far enough under it to stay where they are.
import type { Rect } from "@agentic-office/types";
import type { PdfModel, TextLine } from "../read/index.ts";
import type { Page, PathAt } from "../words/page.ts";
import { lineChars } from "../words/printed.ts";
import { down, within, type Opening } from "./shift.ts";

/** Rules and boxes that go with a row of a table or a point of a list. */
export interface RowPaths {
  readonly stay: ReadonlySet<PathAt>;
  readonly move: ReadonlySet<PathAt>;
  readonly copies: Opening["copies"];
}
export const NO_PATHS: RowPaths = { stay: new Set(), move: new Set(), copies: [] };

export interface OpenAsk {
  /** What stands under this goes down. */
  readonly level: number;
  readonly by: number;
  /** The new line's letters, by which gaps are judged. */
  readonly size: number;
  /** How far down the page its text may go. */
  readonly foot: number;
  readonly paths: RowPaths;
  /** Where new and changed lines stand already. */
  readonly added: readonly Rect[];
  /** The gap under the new line is wide enough as it is: only rules and boxes go down, if any. */
  readonly still: boolean;
}

const RUNNING: ReadonlySet<string> = new Set(["header", "footer", "page_number", "form_area"]);
/** In sizes: the least room to what stays, and to lines that stay; and how far under a line its own rule may be. */
const [CLEAR, APART, RULE] = [0.12, 0.6, 0.9];
/** The width of a rule, in points. */
const THIN = 2;

const over = (a: Rect, b: Rect): boolean => a.x0 < b.x1 && b.x0 < a.x1 && a.top < b.bottom && b.top < a.bottom;
const holds = (a: Rect, b: Rect): boolean => a.x0 <= b.x0 && a.x1 >= b.x1 && a.top <= b.top && a.bottom >= b.bottom;
const beside = (a: Rect, b: Rect): boolean => a.x0 < b.x1 && b.x0 < a.x1;
const wide = (r: Rect, by: number): Rect => ({ x0: r.x0 - by, x1: r.x1 + by, top: r.top - by, bottom: r.bottom + by });

/** The lines that run on every page, or that no one reads along the paper: they stay. */
function stayingLines(p: Page): Set<number> {
  const running = p.page.blocks.filter((b) => RUNNING.has(b.kind)).flatMap((b) => b.lines);
  return new Set([...running, ...p.page.lines.flatMap((l, k) => (l.dir !== 0 || l.invisible ? [k] : []))]);
}

/** What stays where it is: pictures, fields, places for answers, and lines printed on every page. */
function staysOf(p: Page, model: PdfModel, lines: ReadonlySet<number>): Rect[] {
  const fields = (model.form?.fields ?? []).flatMap((f) => f.widgets.filter((w) => w.page === p.page.key).map((w) => w.rect));
  return [
    ...p.objects.filter((o) => o.kind === "image" || o.kind === "shading").map((o) => o.rect),
    ...fields,
    ...p.page.places.map((x) => x.rect),
    ...p.page.answers.map((a) => a.ink),
    ...p.page.stamps.map((s) => s.rect),
    ...[...lines].flatMap((k) => p.page.lines[k]?.rect ?? []),
  ];
}

interface Row {
  readonly lines: readonly number[];
  readonly top: number;
  readonly bottom: number;
}
/** The lines under a height, those beside each other as one, from the top down. */
function rowsUnder(lines: readonly TextLine[], level: number, stay: ReadonlySet<number>): Row[] {
  const under = lines.flatMap((l, k) => (l.base > level && !stay.has(k) ? [{ k, l }] : [])).sort((a, b) => a.l.rect.top - b.l.rect.top);
  const rows: { lines: number[]; top: number; bottom: number }[] = [];
  for (const { k, l } of under) {
    const last = rows.at(-1);
    if (last !== undefined && l.rect.top < last.bottom - 0.3 * (l.rect.bottom - l.rect.top)) {
      last.lines.push(k);
      last.bottom = Math.max(last.bottom, l.rect.bottom);
    } else rows.push({ lines: [k], top: l.rect.top, bottom: l.rect.bottom });
  }
  return rows;
}

/** Whether each show operator that draws a moved letter draws moved ones alone. */
function wholeShows(p: Page, lines: ReadonlySet<number>): boolean {
  const moved = new Set([...lines].flatMap((k) => (p.page.lines[k] === undefined ? [] : (lineChars(p.page.lines[k], p.chars) ?? []))));
  const shows = new Set([...moved].flatMap((i) => (p.glyphs[i] ?? []).map((g) => g.show)));
  return [...moved].every((i) => (p.glyphs[i] ?? []).length > 0) && p.glyphs.every((gs, i) => moved.has(i) || !gs.some((g) => shows.has(g.show)));
}

/** The rules and boxes that go down with the rows to `bottom`, and those that grow. */
function pathsWith(p: Page, a: OpenAsk, bottom: number, next: number | null): Pick<Opening, "moved" | "grown"> {
  const limit = Math.min(next ?? Number.POSITIVE_INFINITY, bottom + RULE * a.size);
  const free = p.paths.filter((x) => !a.paths.stay.has(x));
  const under = free.filter((x) => a.paths.move.has(x) || x.rect.top >= a.level - 0.5);
  const moved = new Set(under.filter((x) => a.paths.move.has(x) || x.rect.bottom <= limit));
  // What touches a rule or box that goes down goes with it, as a table's last rule and its sides.
  for (let more = true; more;) {
    more = false;
    for (const x of under)
      if (!moved.has(x) && x.drawn.painted && (next === null || x.rect.bottom <= next) && [...moved].some((m) => m.drawn.painted && over(wide(m.rect, 1), x.rect))) {
        moved.add(x);
        more = true;
      }
  }
  const foot = Math.max(bottom, ...[...moved].filter((x) => x.drawn.painted).map((x) => x.rect.bottom));
  const spans = free.filter((x) => !moved.has(x) && x.rect.top < a.level && x.rect.bottom > a.level);
  // One with room left at its foot for what goes down stays as it is.
  const grown = spans.filter((x) => x.rect.bottom <= (next ?? foot + 3 * a.size) && x.rect.bottom < foot + a.by + (x.rect.x1 - x.rect.x0 > THIN ? 0.4 * a.size : 0));
  return { moved, grown: new Set(grown) };
}

function openedTo(p: Page, a: OpenAsk, rows: readonly Row[], stays: readonly Rect[], n: number): Opening | null {
  const next = rows[n + 1];
  const last = rows[n] ?? { bottom: a.level };
  const lines = new Set(rows.slice(0, n + 1).flatMap((r) => r.lines));
  if (last.bottom + a.by > a.foot + 0.5 || (next !== undefined && next.top - last.bottom - a.by < APART * a.size)) return null;
  const rects = [...lines].flatMap((k) => p.page.lines[k]?.rect ?? []);
  if (stays.some((s) => s.top >= a.level && s.bottom <= last.bottom && rects.some((r) => beside(r, s)))) return null;
  const { moved, grown } = pathsWith(p, a, last.bottom, next?.top ?? null);
  const grounds = [...stays, ...a.added.filter((r) => r.top >= last.bottom), ...p.paths.filter((x) => x.drawn.painted && !moved.has(x) && !grown.has(x)).map((x) => x.rect)];
  const all = [...rects, ...[...moved].filter((x) => x.drawn.painted).map((x) => x.rect)];
  const free = all.every((r) => {
    const now = wide(down(r, a.by), CLEAR * a.size);
    return grounds.every((g) => !over(now, g) || holds(g, down(r, a.by)));
  });
  if (!free || !wholeShows(p, lines)) return null;
  const foot = Math.max(last.bottom, ...[...moved, ...grown].filter((x) => x.drawn.painted).map((x) => x.rect.bottom));
  const marks = p.annots.filter((r) => within({ level: a.level, end: foot }, r)).map((r) => r.bottom);
  const end = Math.max(foot, ...marks) + 0.5;
  return { level: a.level, end, by: a.by, lines, moved, grown, copies: a.paths.copies };
}

/** What stands under `a.level` moved down, as much of it as goes together; null where the page has no room for that. */
export function opened(p: Page, model: PdfModel, a: OpenAsk): Opening | null {
  const stay = stayingLines(p);
  const across = p.page.lines.some((l, k) => !stay.has(k) && l.rect.top < a.level - 0.3 * a.size && l.rect.bottom > a.level + 0.3 * a.size);
  if (across) return null;
  const rows = rowsUnder(p.page.lines, a.level, stay);
  const stays = staysOf(p, model, stay);
  for (let n = a.still ? -1 : rows.length - 1; n >= -1; n--) {
    const o = openedTo(p, a, rows, stays, n);
    if (o !== null) return o;
  }
  return null;
}
