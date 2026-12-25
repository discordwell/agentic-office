// Which side of a line holds when its words take more or less room, as the lines round it show: the right side of a
// figure in a column set to the right, the middle of a centred title, both sides of justified text, else the left. And
// the room it has: to the next words, a rule, the side of the box it stands in, or the page's margin.
import type { EngineDoc } from "@agentic-office/contracts";
import type { Rect } from "@agentic-office/types";
import { displaySize, type PageModel, type TextLine } from "../read/index.ts";

export type Side = "left" | "right" | "centre" | "both";
export type PageObject = Awaited<ReturnType<EngineDoc["objects"]>>[number];

/** A box along and across a line's direction. */
export interface Along {
  readonly from: number;
  readonly to: number;
  readonly top: number;
  readonly bottom: number;
}
/** The page a line runs over: its size in display space. */
export interface Paper {
  readonly w: number;
  readonly h: number;
}
export function along(r: Rect, dir: TextLine["dir"], p: Paper): Along {
  if (dir === 0) return { from: r.x0, to: r.x1, top: r.top, bottom: r.bottom };
  if (dir === 180) return { from: p.w - r.x1, to: p.w - r.x0, top: p.h - r.bottom, bottom: p.h - r.top };
  if (dir === 90) return { from: r.top, to: r.bottom, top: p.w - r.x1, bottom: p.w - r.x0 };
  return { from: p.h - r.bottom, to: p.h - r.top, top: r.x0, bottom: r.x1 };
}
/** How long the paper is along a line's direction. */
const length = (dir: TextLine["dir"], p: Paper): number => (dir % 180 === 0 ? p.w : p.h);

const emOf = (l: TextLine): number => Math.max(1, ...l.spans.map((s) => s.size));
const middle = (a: Along): number => (a.from + a.to) / 2;
/** Lines this many of their heights apart are of one column. */
const COLUMN = 8;

/** A page's lines as side and room read them. */
export interface PageLines {
  readonly page: PageModel;
  /**
   * Each line's box along its direction, from where its first letter starts to where the letter after its last would,
   * as a figure 1 ends short of the column's side by the space its font sets round it.
   */
  readonly at: readonly Along[];
}

interface Peer extends Along {
  readonly k: number;
}
/** The other visible lines of the page in the line's direction. */
function peersOf(p: PageLines, k: number): Peer[] {
  const l = p.page.lines[k];
  if (l === undefined) return [];
  return p.page.lines.flatMap((q, i) => {
    const at = p.at[i];
    return i === k || at === undefined || q.dir !== l.dir || q.invisible !== l.invisible ? [] : [{ k: i, ...at }];
  });
}

/** Whether the lines of a paragraph, `cell`, all but its last run from one edge to the other, and `k` is one of them. */
function stretched(p: PageLines, cell: readonly number[], k: number, tol: number): boolean {
  const lines = cell.flatMap((i) => {
    const a = p.at[i];
    return a === undefined ? [] : [{ i, a }];
  });
  const full = lines.slice(0, -1);
  const [to, from] = [Math.max(...full.map((x) => x.a.to)), Math.min(...full.map((x) => x.a.from))];
  const own = lines.find((x) => x.i === k)?.a;
  return (
    full.length >= 2 &&
    own !== undefined &&
    Math.abs(own.to - to) <= tol &&
    full.every((x, n) => Math.abs(x.a.to - to) <= tol && (n === 0 || Math.abs(x.a.from - from) <= tol))
  );
}

/** The side that holds for the line `k` of a page, one of the lines `cell` of its paragraph or cell. */
export function sideOf(p: PageLines, k: number, cell: readonly number[]): Side {
  const [l, a] = [p.page.lines[k], p.at[k]];
  if (l === undefined || a === undefined) return "left";
  const wide = length(l.dir, displaySize(p.page));
  const tol = 0.6 + 0.03 * emOf(l);
  if (stretched(p, cell, k, tol)) return "both";
  const near = (x: number, y: number): boolean => Math.abs(x - y) <= tol;
  const height = a.bottom - a.top;
  const all = peersOf(p, k);
  const peers = all.filter(
    (q) => q.from < a.to && q.to > a.from && Math.abs(q.top - a.top) <= COLUMN * height,
  );
  const count = (of: (q: Peer) => boolean): number => peers.filter(of).length;
  const left = count((q) => near(q.from, a.from) && !near(q.to, a.to));
  const right = count((q) => near(q.to, a.to) && !near(q.from, a.from));
  const centre = count((q) => near(middle(q), middle(a)) && !near(q.from, a.from));
  if (right > left && right >= centre) return "right";
  if (centre > left) return "centre";
  if (left > 0) return "left";
  // No line beside it tells: a line centred on the paper, or one that ends where the page's text does.
  const [min, max] = [Math.min(...all.map((q) => q.from)), Math.max(...all.map((q) => q.to))];
  if (a.from > min + tol && near(middle(a), wide / 2)) return "centre";
  return a.from > wide / 2 && near(a.to, max) ? "right" : "left";
}

/** The least room left before the next words, a rule or an edge, in ems. */
const WORD = 0.3;
const EDGE = 0.15;
/** Left before words that stand alone beside a line, as a page's number does, in ems. */
const ALONE = 1;

/** Where the line `k` may start and end along its direction. `inTable`: a cell, whose column its neighbours end. */
export function roomOf(
  lines: PageLines,
  k: number,
  o: { readonly objects: readonly PageObject[]; readonly inTable: boolean },
): { readonly from: number; readonly to: number } {
  const [l, a] = [lines.page.lines[k], lines.at[k]];
  if (l === undefined || a === undefined) return { from: 0, to: 0 };
  const paper = displaySize(lines.page);
  const em = emOf(l);
  const peers = peersOf(lines, k);
  const over = (p: Along): boolean => p.top < a.bottom - 0.1 * em && p.bottom > a.top + 0.1 * em;
  const beside = peers.filter(over);
  const next = Math.min(...beside.filter((p) => p.from >= a.to - 0.1 * em).map((p) => p.from));
  const last = Math.max(...beside.filter((p) => p.to <= a.from + 0.1 * em).map((p) => p.to));
  // The page's text is as wide as its longest line, and as far from the paper's one side as from the other.
  const own = [a, ...peers];
  const min = Math.min(...own.map((p) => p.from));
  const max = Math.max(...own.map((p) => p.to), length(l.dir, paper) - min);
  // Beside another column, a line runs as far as the lines of its own do; beside words that stand alone, up to them.
  const column = own.filter((p) => p.from < a.to && p.to > a.from);
  const nigh = peers.filter((p) => !over(p) && Math.abs(p.top - a.top) <= COLUMN * (a.bottom - a.top));
  const starting = nigh.some((p) => Math.abs(p.from - next) <= em);
  const ending = nigh.some((p) => Math.abs(p.to - last) <= em);
  const [ends, starts] = [
    column.filter((p) => p.to <= next).map((p) => p.to),
    column.filter((p) => p.from >= last).map((p) => p.from),
  ];
  let to = Number.isFinite(next) ? (o.inTable ? next - WORD * em : Math.max(...ends, starting ? a.to : next - ALONE * em)) : max;
  let from = Number.isFinite(last) ? (o.inTable ? last + WORD * em : Math.min(...starts, ending ? a.from : last + ALONE * em)) : min;
  for (const x of o.objects) {
    if (x.kind === "text" || x.kind === "form") continue;
    const p = along(x.rect, l.dir, paper);
    if (!over(p)) continue;
    const holds = p.from <= a.from && p.to >= a.to;
    if (p.from >= a.to - 0.1 * em) to = Math.min(to, p.from - EDGE * em);
    else if (p.to <= a.from + 0.1 * em) from = Math.max(from, p.to + EDGE * em);
    else if (holds && p.top <= a.top && p.bottom >= a.bottom) {
      to = Math.min(to, p.to - Math.min(0.5 * em, Math.max(EDGE * em, a.from - p.from)));
      from = Math.max(from, p.from + Math.min(0.5 * em, Math.max(EDGE * em, p.to - a.to)));
    }
  }
  return { from: Math.min(from, a.from), to: Math.max(to, a.to) };
}
