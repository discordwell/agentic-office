// A formula of one version of a workbook as it is written in the file made of three: each reference led to where the
// cells it reads stand there. An area that one side made longer, as a sum over a list that got a row, is longer in the
// formula of the other side too.
import { quoteSheet, type SheetKey } from "@agentic-office/types";
import { printWith, refText, tokenizeFormula, type SheetNames, type Target, type Token, type Tokens } from "../formula/index.ts";

/** Where the lines of one axis of a version stand in the file made: null for one that is not in it. */
export interface Lines {
  readonly at: (n: number) => number | null;
  /** Where the lines `first` to `last` stand, as an area reads them; null where none is there. */
  readonly span: (first: number, last: number) => readonly [number, number] | null;
}
/** Where a sheet of one version stands in the file made. */
export interface Route {
  readonly to: { readonly key: SheetKey; readonly name: string } | null;
  readonly rows: Lines;
  readonly cols: Lines;
}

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
    if (isRising || p === q) return [x, y];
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
  readonly sheets: ReadonlyMap<SheetKey, Route>;
}

interface Rect {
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
      const [rows, cols] = [spanOf(r.rows, a.row.n, b.row.n, WHOLE_ROWS), spanOf(r.cols, a.col.n, b.col.n, WHOLE_COLS)];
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

/** `stored`, on the sheet `on` of a version, as the file made has it; null for one that does not read. */
export function ledFormula(stored: string, on: SheetKey, routes: Routes): Led | null {
  const read = tokenizeFormula(stored);
  if (!read.ok) return null;
  const targets = new Map<number, { rect: Rect; target: Target; prefix: Extract<Token, { kind: "ref" }>["prefix"] }>();
  let lost = false;
  const text = printWith(read.tokens, (t, k) => {
    const p = t.prefix;
    if ((p !== null && p.book !== null) || t.target.kind === "error" || t.target.kind === "structured") return null;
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
  });
  return { text, tokens: read.tokens, targets, lost };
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
      if (base.tokens.text.slice(x.start, x.end).toUpperCase() !== side.tokens.text.slice(y.start, y.end).toUpperCase()) return null;
    } else if (same(from, to)) continue;
    else if (holds(to, from) && (from.top < from.bottom || from.left < from.right)) out.push({ from, to });
    else return null;
  }
  return out;
}

/** The formula with each area that `growths` made longer over the longer one too. */
export function grown(f: Led, growths: readonly Growth[]): string {
  if (growths.length === 0) return f.text;
  let out = "";
  let from = 0;
  for (const [k, t] of f.tokens.list.entries()) {
    const at = f.targets.get(k);
    if (at === undefined || t.kind !== "ref") continue;
    const more = growths.filter((g) => holds(at.rect, g.from));
    out += f.tokens.text.slice(from, t.start);
    from = t.end;
    const rect = more.reduce<Omit<Rect, "sheet">>(
      (r, g) => ({ top: Math.min(r.top, g.to.top), bottom: Math.max(r.bottom, g.to.bottom), left: Math.min(r.left, g.to.left), right: Math.max(r.right, g.to.right) }),
      at.rect,
    );
    out += refText(at.prefix, within(at.target, rect));
  }
  // A name or a sheet that `text` leads elsewhere stands in the parts between, which hold it as it was written.
  return out + f.tokens.text.slice(from);
}
