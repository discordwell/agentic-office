// A formula of one version of a workbook as it is written in the file made of three: each reference led to where the
// cells it reads stand there. An area that one side made longer, as a sum over a list that got a row, is longer in the
// formula of the other side too.
import { quoteSheet, type SheetKey } from "@agentic-office/types";
import { isWithin, type Span } from "../book-pairs/index.ts";
import { printWith, refText, tokenizeFormula, type SheetNames, type Target, type Token, type Tokens } from "../formula/index.ts";

/** Where the lines of one axis of a version stand in the file made: null for one that is not in it. */
export interface Lines {
  readonly at: (n: number) => number | null;
  /** Where the lines `first` to `last` stand, as an area reads them; null where none is there. */
  readonly span: (first: number, last: number) => readonly [number, number] | null;
  /** The place that a line has among those that are there, whichever of a sorted list stands in it now. */
  readonly place: (n: number) => number | null;
}
/** Lines that stand where they stood. */
export const STILL: Lines = { at: (n) => n, span: (a, b) => [a, b], place: (n) => n };
/** Where a sheet of one version stands in the file made. */
export interface Route {
  readonly to: { readonly key: SheetKey; readonly name: string } | null;
  readonly rows: Lines;
  readonly cols: Lines;
  /** Columns of the version whose rows went by themselves. */
  readonly blocks?: readonly (Span & { readonly rows: Lines })[];
}
/** Where the rows of some columns of a version stand. */
export const rowsOn = (r: Route, left: number, right: number = left): Lines => r.blocks?.find((x) => isWithin(x, Math.min(left, right), Math.max(left, right)))?.rows ?? r.rows;

/** `end`: the last line of the version that `at` tells one by one; those past it go together. */
export function linesBy(at: (n: number) => number | null, end: number): Lines {
  const known = new Map<string, readonly [number, number] | null>();
  let all: { readonly own: readonly number[]; readonly places: readonly number[]; readonly isRising: boolean } | null = null;
  const told = (): NonNullable<typeof all> => {
    if (all !== null) return all;
    const own: number[] = [];
    const places: number[] = [];
    for (let n = 1; n <= end; n++) {
      const to = at(n);
      if (to === null) continue;
      own.push(n);
      places.push(to);
    }
    const isRising = places.every((p, k) => k === 0 || p > (places[k - 1] ?? 0));
    return (all = { own, places: isRising ? places : places.toSorted((a, b) => a - b), isRising });
  };
  const span = (first: number, last: number): readonly [number, number] | null => {
    let [p, q] = [first, last];
    while (p <= q && at(p) === null) p++;
    while (q > p && at(q) === null) q--;
    const [x, y] = [at(p), at(q)];
    if (p > q || x === null || y === null) return null;
    const { own, places, isRising } = told();
    // Lines past the last one that is told by itself stand in their order.
    if (isRising || p === q || p > end) return [x, y];
    // Among lines in another order: where they hold only one another's places still, all those places; else, as Excel
    // leaves an area that reads some rows of a list that was sorted, the places themselves.
    let [min, max, count] = [Infinity, 0, 0];
    for (let n = p; n <= Math.min(q, end); n++) {
      const to = at(n);
      if (to !== null) [min, max, count] = [Math.min(min, to), Math.max(max, to), count + 1];
    }
    const within = places.filter((n) => n >= min && n <= max).length;
    if (within !== count) [min, max] = [places[own.indexOf(p)] ?? x, places[own.indexOf(Math.min(q, own.at(-1) ?? q))] ?? y];
    return [min, q > end ? Math.max(max, y) : max];
  };
  return {
    at,
    place: (n) => {
      if (n > end) return at(n);
      const { own, places } = told();
      const k = own.findIndex((x) => x >= n);
      return k < 0 ? null : (places[k] ?? null);
    },
    span: (first, last) => {
      const key = `${first} ${last}`;
      const had = known.get(key);
      if (had !== undefined || known.has(key)) return had ?? null;
      const made = span(first, last);
      known.set(key, made);
      return made;
    },
  };
}
/** One version's sheets, by their keys and by the names its formulas give them. */
export interface Routes {
  readonly names: SheetNames;
  /** What each of its tables, by its name in lower case, is called in the file made, where that is another name. */
  readonly tables?: ReadonlyMap<string, string>;
  readonly sheets: ReadonlyMap<SheetKey, Route>;
}

export interface Rect {
  readonly sheet: SheetKey;
  readonly top: number;
  readonly left: number;
  readonly bottom: number;
  readonly right: number;
}
/** A formula led through, with the cells that each of its references to cells reads there, by the token's place. */
export interface Led {
  readonly text: string;
  readonly tokens: Tokens;
  readonly targets: ReadonlyMap<number, { readonly rect: Rect; readonly target: Target; readonly prefix: Extract<Token, { kind: "ref" }>["prefix"] }>;
  /** What each reference that is written otherwise there is written as, by the token's place. */
  readonly said: ReadonlyMap<number, string>;
  /** A reference of it leads to a line or a sheet that is not in the file made. */
  readonly lost: boolean;
}

const WHOLE_ROWS = 1_048_576;
const WHOLE_COLS = 16_384;

const spanOf = (line: Lines, a: number, b: number, whole: number): readonly [number, number] | null => {
  const [lo, hi] = [Math.min(a, b), Math.max(a, b)];
  return lo === 1 && hi === whole ? [lo, hi] : line.span(lo, hi);
};

function led(t: Target, r: Route): { readonly target: Target; readonly rect: Omit<Rect, "sheet"> } | null {
  switch (t.kind) {
    case "cell":
    case "area": {
      const [a, b] = t.kind === "cell" ? [t.a, t.a] : [t.a, t.b];
      const [rows, cols] = [spanOf(rowsOn(r, a.col.n, b.col.n), a.row.n, b.row.n, WHOLE_ROWS), spanOf(r.cols, a.col.n, b.col.n, WHOLE_COLS)];
      if (rows === null || cols === null) return null;
      const rect = { top: rows[0], bottom: rows[1], left: cols[0], right: cols[1] };
      return { rect, target: within(t, rect) };
    }
    case "rows":
    case "cols": {
      const at = t.kind === "rows" ? spanOf(r.rows, t.a.n, t.b.n, WHOLE_ROWS) : spanOf(r.cols, t.a.n, t.b.n, WHOLE_COLS);
      if (at === null) return null;
      const rect = t.kind === "rows" ? { top: at[0], bottom: at[1], left: 1, right: WHOLE_COLS } : { top: 1, bottom: WHOLE_ROWS, left: at[0], right: at[1] };
      return { rect, target: within(t, rect) };
    }
    default:
      return null;
  }
}

/** The target over these cells, each corner with the "$" it has. */
function within(t: Target, r: Omit<Rect, "sheet">): Target {
  if (t.kind === "cell") return { kind: "cell", a: { row: { ...t.a.row, n: r.top }, col: { ...t.a.col, n: r.left } } };
  if (t.kind === "area")
    return { kind: "area", a: { row: { ...t.a.row, n: r.top }, col: { ...t.a.col, n: r.left } }, b: { row: { ...t.b.row, n: r.bottom }, col: { ...t.b.col, n: r.right } } };
  if (t.kind === "rows") return { kind: "rows", a: { ...t.a, n: r.top }, b: { ...t.b, n: r.bottom } };
  if (t.kind === "cols") return { kind: "cols", a: { ...t.a, n: r.left }, b: { ...t.b, n: r.right } };
  return t;
}

/** A table by the name it has in the file made; null for one that keeps its own, and for a name of something else. */
function calledThere({ prefix, target }: Extract<Token, { kind: "ref" }>, { tables }: Routes): string | null {
  const own = target.kind === "structured" ? target.table : target.kind === "name" ? target.name : "";
  const to = tables?.get(own.toLowerCase());
  if (to === undefined || to === own) return null;
  return target.kind === "structured" ? refText(prefix, { ...target, table: to }) : target.kind === "name" ? refText(prefix, { ...target, name: to }) : null;
}

/** `stored`, on the sheet `on` of a version, as the file made has it; null for one that does not read. */
export function ledFormula(stored: string, on: SheetKey, routes: Routes): Led | null {
  const read = tokenizeFormula(stored);
  if (!read.ok) return null;
  const targets = new Map<number, { rect: Rect; target: Target; prefix: Extract<Token, { kind: "ref" }>["prefix"] }>();
  let lost = false;
  const words = new Map<number, string>();
  const print = (t: Extract<Token, { kind: "ref" }>, k: number): string | null => {
    const p = t.prefix;
    if (t.target.kind === "structured" || (t.target.kind === "name" && p === null)) return calledThere(t, routes);
    if ((p !== null && p.book !== null) || t.target.kind === "error") return null;
    const key = p?.first == null ? on : routes.names.key(p.first);
    const route = key === null ? undefined : routes.sheets.get(key);
    if (route === undefined) return null;
    if (route.to === null) {
      lost = true;
      return "#REF!";
    }
    const prefix = p === null || p.first === null || p.first === route.to.name ? p : { ...p, first: route.to.name, quoted: quoteSheet(route.to.name) !== route.to.name || p.quoted };
    if (p?.last != null || t.target.kind === "name") return prefix === p ? null : refText(prefix, t.target);
    const at = led(t.target, route);
    if (at === null) {
      lost = true;
      return "#REF!";
    }
    targets.set(k, { rect: { sheet: route.to.key, ...at.rect }, target: at.target, prefix });
    const said = refText(prefix, at.target);
    return said === read.tokens.text.slice(t.start, t.end) ? null : said;
  };
  const text = printWith(read.tokens, (t, k) => {
    const said = print(t, k);
    if (said !== null) words.set(k, said);
    return said;
  });
  return { text, tokens: read.tokens, targets, said: words, lost };
}

/**
 * A formula that a column repeats down its rows, as a running balance does, written for the row `to`: it reads as far from
 * that row as it did from its own, `from`, and what it reads by "$" where that stands.
 */
export function filledFormula(stored: string, on: SheetKey, from: number, to: number, routes: Routes): string | null {
  const read = tokenizeFormula(stored);
  const route = routes.sheets.get(on);
  if (!read.ok || route === undefined) return null;
  const last = (n: number): number => Math.min(WHOLE_ROWS, Math.max(1, n));
  return printWith(read.tokens, (t) => {
    const isOwn = t.prefix === null || (t.prefix.book === null && t.prefix.last === null && t.prefix.first !== null && routes.names.key(t.prefix.first) === on);
    if (!isOwn || (t.target.kind !== "cell" && t.target.kind !== "area")) return ledFormula(refText(t.prefix, t.target), on, routes)?.text ?? null;
    const [a, b] = t.target.kind === "cell" ? [t.target.a, t.target.a] : [t.target.a, t.target.b];
    const cols = spanOf(route.cols, a.col.n, b.col.n, WHOLE_COLS);
    const [lo, hi] = [Math.min(a.row.n, b.row.n), Math.max(a.row.n, b.row.n)];
    const rows = rowsOn(route, a.col.n, b.col.n);
    const fixed = a.row.abs || b.row.abs ? rows.span(lo, hi) : null;
    // A running sum begins where its list does, however that is sorted.
    const isRunning = t.target.kind === "area" && a.row.abs !== b.row.abs;
    const row = (c: { readonly n: number; readonly abs: boolean }, end: 0 | 1): number | undefined => (c.abs ? (isRunning ? (rows.place(c.n) ?? undefined) : lo === hi ? (rows.at(c.n) ?? undefined) : fixed?.[end]) : last(to + c.n - from));
    const [top, bottom] = [row(a.row, 0), row(b.row, 1)];
    if (cols === null || top === undefined || bottom === undefined) return "#REF!";
    return refText(t.prefix, within(t.target, { left: cols[0], right: cols[1], top, bottom }));
  });
}

const same = (a: Rect, b: Rect): boolean => a.sheet === b.sheet && a.top === b.top && a.bottom === b.bottom && a.left === b.left && a.right === b.right;
const holds = (a: Rect, b: Rect): boolean => a.sheet === b.sheet && a.top <= b.top && a.bottom >= b.bottom && a.left <= b.left && a.right >= b.right;

export interface Growth {
  readonly from: Rect;
  readonly to: Rect;
}

/** The areas one side made longer, where that is all it did to the formula; null where it did something else. */
export function growthsOf(base: Led, side: Led): readonly Growth[] | null {
  const solid = (l: Led): number[] => l.tokens.list.flatMap((t, k) => (t.kind === "space" ? [] : [k]));
  const [a, b] = [solid(base), solid(side)];
  if (a.length !== b.length) return null;
  const out: Growth[] = [];
  for (const [k, i] of a.entries()) {
    const j = b[k] ?? 0;
    const [x, y] = [base.tokens.list[i], side.tokens.list[j]];
    if (x === undefined || y === undefined || x.kind !== y.kind) return null;
    const [from, to] = [base.targets.get(i)?.rect, side.targets.get(j)?.rect];
    if (from === undefined || to === undefined) {
      if ((base.said.get(i) ?? base.tokens.text.slice(x.start, x.end)).toUpperCase() !== (side.said.get(j) ?? side.tokens.text.slice(y.start, y.end)).toUpperCase()) return null;
    } else if (same(from, to)) continue;
    else if (holds(to, from) && (from.top < from.bottom || from.left < from.right)) out.push({ from, to });
    else return null;
  }
  return out;
}

/** The formula with the cells that `over` gives a reference in place of its own; null keeps those. */
function printed(f: Led, over: (rect: Rect, target: Target, k: number) => Omit<Rect, "sheet"> | null): string {
  let out = "";
  let from = 0;
  for (const [k, t] of f.tokens.list.entries()) {
    const at = f.targets.get(k);
    const rect = at === undefined ? null : over(at.rect, at.target, k);
    const said = at === undefined || rect === null ? f.said.get(k) : refText(at.prefix, within(at.target, rect));
    if (said === undefined) continue;
    out += f.tokens.text.slice(from, t.start) + said;
    from = t.end;
  }
  return out + f.tokens.text.slice(from);
}

const union = (a: Omit<Rect, "sheet">, b: Omit<Rect, "sheet">): Omit<Rect, "sheet"> => ({
  top: Math.min(a.top, b.top),
  bottom: Math.max(a.bottom, b.bottom),
  left: Math.min(a.left, b.left),
  right: Math.max(a.right, b.right),
});
/** Whether both rows of an area are held by "$", as those of a whole are that each row takes its share of. */
const isHeld = (t: Target): boolean => t.kind === "area" && t.a.row.abs && t.b.row.abs;

/** The formula with each area that `growths` made longer over the longer one too; `heldOnly`: only those held by "$". */
export function grown(f: Led, growths: readonly Growth[], heldOnly = false): string {
  if (growths.length === 0) return f.text;
  return printed(f, (rect, target) => {
    if (heldOnly && !isHeld(target)) return null;
    const more = growths.filter((g) => holds(rect, g.from));
    return more.length === 0 ? null : more.reduce<Omit<Rect, "sheet">>((r, g) => union(r, g.to), rect);
  });
}

/** Whether two formulas read the same but for rows at the ends of their areas that are blank, as `isBlank` says of some cells. */
export function readsAlike(a: Led, b: Led, isBlank: (cells: Rect) => boolean): boolean {
  const solid = (l: Led): number[] => l.tokens.list.flatMap((t, k) => (t.kind === "space" ? [] : [k]));
  const [x, y] = [solid(a), solid(b)];
  return x.length === y.length && x.every((i, k) => {
    const j = y[k] ?? 0;
    const [p, q] = [a.targets.get(i)?.rect, b.targets.get(j)?.rect];
    if (p === undefined || q === undefined) return p === q && wordAt(a, i) === wordAt(b, j);
    if (p.sheet !== q.sheet || p.left !== q.left || p.right !== q.right) return false;
    const between = (top: number, bottom: number): boolean => top === bottom || isBlank({ ...p, top: Math.min(top, bottom), bottom: Math.max(top, bottom) - 1 });
    return between(p.top, q.top) && between(p.bottom + 1, q.bottom + 1);
  });
}
const wordAt = (l: Led, k: number): string => { const t = l.tokens.list[k]; return (l.said.get(k) ?? (t === undefined ? "" : l.tokens.text.slice(t.start, t.end))).toUpperCase(); };

/** The formula with each area less the lines at its end that `isGone`, as far as its first one. */
export const trimmed = (f: Led, isGone: (area: Rect, axis: "rows" | "cols", line: number) => boolean): string =>
  printed(f, (rect, target) => {
    if (target.kind !== "area") return null;
    let { bottom, right } = rect;
    while (bottom > rect.top && isGone(rect, "rows", bottom)) bottom--;
    while (right > rect.left && isGone(rect, "cols", right)) right--;
    return bottom === rect.bottom && right === rect.right ? null : { ...rect, bottom, right };
  });

/** A cell of the file made, and where its formula stood in the version it is from. */
export interface Placed {
  readonly sheet: SheetKey;
  readonly row: number;
  readonly col: number;
  readonly was: { readonly row: number; readonly col: number };
}

/** The areas of a formula on its own sheet that end right before its cell, or a line short of it, over more lines than one. */
export function areasBefore(stored: string, { row, col }: { readonly row: number; readonly col: number }): { readonly rows: boolean; readonly cols: boolean } {
  const read = tokenizeFormula(stored);
  const areas = read.ok ? read.tokens.list.flatMap((t) => (t.kind === "ref" && t.prefix === null && t.target.kind === "area" ? [t.target] : [])) : [];
  const ends = (a: number, b: number, own: number): boolean => a !== b && Math.max(a, b) < own && Math.max(a, b) >= own - 2;
  return { rows: areas.some((t) => ends(t.a.row.n, t.b.row.n, row)), cols: areas.some((t) => ends(t.a.col.n, t.b.col.n, col)) };
}

/**
 * The formula of a line that a side put in, over the areas that `growths` made longer: one that ended right before its own
 * line still does, whatever the other side put in between, and none reads the line itself. `isTotal`: whether a line of
 * the file made adds up others as this one does, and is not counted with them.
 */
export function grownBefore(f: Led, growths: readonly Growth[], own: Placed, isTotal: (axis: "rows" | "cols", line: number, over: Omit<Rect, "sheet">) => boolean): string {
  return printed(f, (rect, _, k) => {
    const token = f.tokens.list[k];
    const t = token?.kind === "ref" && token.target.kind === "area" ? token.target : null;
    if (t === null) return null;
    const more = growths.filter((g) => holds(rect, g.from)).reduce<Omit<Rect, "sheet">>((r, g) => union(r, g.to), rect);
    if (rect.sheet !== own.sheet) return more;
    let { bottom, right } = more;
    const inCols = rect.left <= own.col && own.col <= rect.right;
    if (Math.max(t.a.row.n, t.b.row.n) === own.was.row - 1 || (inCols && rect.bottom < own.row && bottom >= own.row)) bottom = own.row - 1;
    else if (Math.max(t.a.col.n, t.b.col.n) === own.was.col - 1 || (!inCols && rect.right < own.col && right >= own.col)) right = own.col - 1;
    while (bottom > rect.bottom && isTotal("rows", bottom, rect)) bottom--;
    while (right > rect.right && isTotal("cols", right, rect)) right--;
    return { ...more, bottom, right };
  });
}

/** One formula that neither side wrote anew, over what each side's reads; null where the two are not the same formula. */
export function united(a: Led, b: Led): string | null {
  const solid = (l: Led): number[] => l.tokens.list.flatMap((t, k) => (t.kind === "space" ? [] : [k]));
  const [x, y] = [solid(a), solid(b)];
  if (x.length !== y.length) return null;
  const rects = new Map<number, Omit<Rect, "sheet">>();
  for (const [k, i] of x.entries()) {
    const j = y[k] ?? 0;
    const [s, t] = [a.tokens.list[i], b.tokens.list[j]];
    if (s === undefined || t === undefined || s.kind !== t.kind) return null;
    const [p, q] = [a.targets.get(i), b.targets.get(j)];
    if (p === undefined || q === undefined) {
      const text = (l: Led, n: number, token: Token): string => (l.said.get(n) ?? l.tokens.text.slice(token.start, token.end)).toUpperCase();
      if (text(a, i, s) !== text(b, j, t)) return null;
    } else if (!same(p.rect, q.rect)) {
      if (p.rect.sheet !== q.rect.sheet || p.target.kind === "cell" || q.target.kind === "cell") return null;
      rects.set(i, union(p.rect, q.rect));
    }
  }
  return printed(a, (_, __, k) => rects.get(k) ?? null);
}
